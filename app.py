from flask import Flask, render_template, request, send_file, redirect, url_for, jsonify, send_from_directory, session, make_response
try:
    from flask_session import Session
    _HAS_FLASK_SESSION = True
except Exception:
    Session = None
    _HAS_FLASK_SESSION = False
from werkzeug.utils import secure_filename
from datetime import datetime
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, ListFlowable, ListItem, Image, PageBreak, Flowable, KeepTogether
)
from reportlab.lib.units import inch
from reportlab.lib import colors
import html as _html
import re as _re
import os
import hashlib
import subprocess
import shutil
import zipfile
import time
try:
    from dotenv import load_dotenv  # type: ignore
    # Ensure we load the .env that sits next to this app.py
    # This avoids relying on the current working directory.
    load_dotenv(os.path.join(os.path.abspath(os.path.dirname(__file__)), '.env'))
except Exception:
    pass
import fitz  # PyMuPDF for PDF extraction
import requests
from bs4 import BeautifulSoup
from io import BytesIO
import json
import glob
import math
import logging
from concurrent.futures import ThreadPoolExecutor, as_completed
from threading import Thread, Lock
from pptx import Presentation
from pptx.util import Inches
from docx import Document
from PIL import Image as PILImage
try:
    import pytesseract  # type: ignore
    _has_pytesseract = True
except Exception:
    pytesseract = None  # type: ignore
    _has_pytesseract = False
import os


# Optional AI SDK (Google only)
GOOGLE_API_KEY = os.environ.get('GOOGLE_API_KEY')
GOOGLE_API_MODEL = os.environ.get('GOOGLE_API_MODEL')
try:
    import google.generativeai as genai  # type: ignore
except Exception:
    genai = None

# Optional additional AI SDKs (OpenAI, Anthropic) for fallback
OPENAI_API_KEY = os.environ.get('OPENAI_API_KEY')
try:
    from openai import OpenAI  # type: ignore
    _openai_available = True
except Exception:
    OpenAI = None  # type: ignore
    _openai_available = False

ANTHROPIC_API_KEY = os.environ.get('ANTHROPIC_API_KEY')
try:
    import anthropic  # type: ignore
    _anthropic_available = True
except Exception:
    anthropic = None  # type: ignore
    _anthropic_available = False

# Get the absolute path of the directory where the script is located
basedir = os.path.abspath(os.path.dirname(__file__))

# Configure logging early so logger is available during startup
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Preload chatbot widget markup so it can be injected into any HTML response
# without requiring Jinja rendering in after_request.
try:
    _AI_BOT_WIDGET_HTML = open(
        os.path.join(basedir, 'templates', 'ai_bot_widget.html'),
        'r',
        encoding='utf-8'
    ).read()
except Exception:
    _AI_BOT_WIDGET_HTML = ''

# In-memory async processing state for "redirect first, process in parallel" UX.
ASYNC_PENDING_INPUTS = {}
ASYNC_STATUS = {}
ASYNC_CONTENT_RESULTS = {}
ASYNC_DIAGRAM_RESULTS = {}
ASYNC_TABLE_RESULTS = {}
ASYNC_LOCK = Lock()
# Remote image fetch cooldown to avoid hammering failing hosts (e.g. 429 loops).
IMAGE_FETCH_FAILURES = {}
IMAGE_FETCH_LOCK = Lock()
IMAGE_FETCH_FAIL_TTL_SECONDS = int(os.environ.get('IMAGE_FETCH_FAIL_TTL_SECONDS', '90'))
IMAGE_PROXY_CACHE = {}
IMAGE_PROXY_CACHE_LOCK = Lock()
IMAGE_PROXY_CACHE_TTL_SECONDS = int(os.environ.get('IMAGE_PROXY_CACHE_TTL_SECONDS', '300'))
IMAGE_PROXY_CACHE_MAX_ENTRIES = int(os.environ.get('IMAGE_PROXY_CACHE_MAX_ENTRIES', '256'))
IMAGE_PROXY_CACHE_MAX_BYTES = int(os.environ.get('IMAGE_PROXY_CACHE_MAX_BYTES', str(2 * 1024 * 1024)))
# Domain-specific header overrides for stubborn hosts
DOMAIN_HEADER_OVERRIDES = {
    # Common domains that prefer a specific Referer
    'gstatic.com': {'Referer': 'https://www.google.com/'},
    'googleusercontent.com': {'Referer': 'https://www.google.com/'},
    'ggpht.com': {'Referer': 'https://www.google.com/'},
    'ytimg.com': {'Referer': 'https://www.youtube.com/'},
    'pinimg.com': {'Referer': 'https://www.pinterest.com/'},
    'facebook.com': {'Referer': 'https://www.facebook.com/'},
    'fbcdn.net': {'Referer': 'https://www.facebook.com/'},
    'medium.com': {'Referer': 'https://medium.com/'},
}

def _build_image_headers(url: str) -> dict:
    from urllib.parse import urlparse
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36',
        'Accept': 'image/avif,image/webp,image/apng,image/svg+xml,image/*;q=0.8,*/*;q=0.5',
        'Accept-Language': 'en-US,en;q=0.9',
    }
    try:
        parsed = urlparse(url)
        if parsed.scheme and parsed.netloc:
            headers['Referer'] = f"{parsed.scheme}://{parsed.netloc}/"
            # apply overrides by suffix match
            host = parsed.netloc.lower()
            for suffix, extra in DOMAIN_HEADER_OVERRIDES.items():
                if host.endswith(suffix):
                    headers.update(extra)
                    break
    except Exception:
        pass
    return headers


def _normalize_image_url(url: str) -> str:
    s = str(url or '').strip()
    if s.startswith('//'):
        s = 'https:' + s
    return s


def _is_recent_image_fetch_failure(url: str) -> bool:
    key = _normalize_image_url(url)
    if not key:
        return False
    now = time.time()
    with IMAGE_FETCH_LOCK:
        ts = IMAGE_FETCH_FAILURES.get(key)
        if ts and (now - ts) < IMAGE_FETCH_FAIL_TTL_SECONDS:
            return True
        if ts:
            IMAGE_FETCH_FAILURES.pop(key, None)
    return False


def _mark_image_fetch_failure(url: str):
    key = _normalize_image_url(url)
    if not key:
        return
    with IMAGE_FETCH_LOCK:
        IMAGE_FETCH_FAILURES[key] = time.time()
        # Keep map bounded.
        if len(IMAGE_FETCH_FAILURES) > 1024:
            oldest = sorted(IMAGE_FETCH_FAILURES.items(), key=lambda kv: kv[1])[:256]
            for k, _ in oldest:
                IMAGE_FETCH_FAILURES.pop(k, None)


def _clear_image_fetch_failure(url: str):
    key = _normalize_image_url(url)
    if not key:
        return
    with IMAGE_FETCH_LOCK:
        IMAGE_FETCH_FAILURES.pop(key, None)


def _get_cached_proxy_image(url: str):
    key = _normalize_image_url(url)
    if not key:
        return None
    now = time.time()
    with IMAGE_PROXY_CACHE_LOCK:
        item = IMAGE_PROXY_CACHE.get(key)
        if not item:
            return None
        if (now - item['ts']) >= IMAGE_PROXY_CACHE_TTL_SECONDS:
            IMAGE_PROXY_CACHE.pop(key, None)
            return None
        return (item['content'], item['content_type'])


def _store_cached_proxy_image(url: str, content: bytes, content_type: str):
    key = _normalize_image_url(url)
    if not key or not content or len(content) > IMAGE_PROXY_CACHE_MAX_BYTES:
        return
    with IMAGE_PROXY_CACHE_LOCK:
        IMAGE_PROXY_CACHE[key] = {
            'ts': time.time(),
            'content': content,
            'content_type': content_type,
        }
        if len(IMAGE_PROXY_CACHE) > IMAGE_PROXY_CACHE_MAX_ENTRIES:
            oldest = sorted(IMAGE_PROXY_CACHE.items(), key=lambda kv: kv[1]['ts'])[: max(1, IMAGE_PROXY_CACHE_MAX_ENTRIES // 4)]
            for k, _ in oldest:
                IMAGE_PROXY_CACHE.pop(k, None)


app = Flask(__name__)
app.secret_key = 'a_secure_random_string'  # Replace with a real secret key
# Configure session
app.config["SESSION_PERMANENT"] = False
app.config["SESSION_TYPE"] = "filesystem"
if _HAS_FLASK_SESSION:
    Session(app)
else:
    logger.warning('Flask-Session package not available; using default Flask sessions (client-side).')

@app.context_processor
def inject_profile_name():
    """Expose current profile name to templates for navbar greetings."""
    profile = session.get('profile', {}) or {}
    full_name = (profile.get('full_name') or '').strip()
    return {'current_user_name': full_name}


@app.after_request
def inject_global_landing_theme(response):
    """Inject a shared light landing-style theme into HTML pages.

    This keeps the UI language consistent across templates without editing
    every template file individually.
    """
    try:
        content_type = (response.headers.get('Content-Type') or '').lower()
        if 'text/html' not in content_type:
            return response
        if request.path.startswith('/static/'):
            return response
        if response.direct_passthrough:
            return response

        html = response.get_data(as_text=True)
        if not html:
            return response
        is_landing_page = (request.path == '/')
        theme_link = f'<link rel="stylesheet" href="{url_for("static", filename="css/landing-global.css")}">'  # noqa: E501
        theme_script = f'<script defer src="{url_for("static", filename="js/landing-global.js")}"></script>'
        updated_html = html
        # Mark non-landing pages for strict global visual normalization.
        if 'class="nx-unified-shell"' not in updated_html:
            updated_html = _re.sub(
                r'(<body[^>]*class=")([^"]*)(")',
                lambda m: f'{m.group(1)}{m.group(2)} nx-unified-shell{m.group(3)}',
                updated_html,
                count=1,
                flags=_re.IGNORECASE,
            )
            if 'nx-unified-shell' not in updated_html:
                updated_html = _re.sub(r'(<body)([^>]*>)', r'\1 class="nx-unified-shell"\2', updated_html, count=1, flags=_re.IGNORECASE)
        if 'landing-global.css' not in updated_html:
            updated_html = _re.sub(r'</head>', theme_link + '\n</head>', updated_html, count=1, flags=_re.IGNORECASE)
        if 'landing-global.js' not in updated_html:
            updated_html = _re.sub(r'</head>', theme_script + '\n</head>', updated_html, count=1, flags=_re.IGNORECASE)

        # Inject AI chatbot early so it is available on all HTML pages.
        if 'id="ai-bot-widget"' not in updated_html:
            try:
                if _AI_BOT_WIDGET_HTML:
                    updated_html = _re.sub(
                        r'</body>',
                        lambda m: _AI_BOT_WIDGET_HTML + '\n' + m.group(0),
                        updated_html,
                        count=1,
                        flags=_re.IGNORECASE,
                    )
            except Exception:
                logger.exception('Failed to inject AI bot widget')

        try:
            if 'id="global-shell-header"' not in updated_html:
                shell_header = (
                    '<div id="global-shell-header" class="global-shell-header">'
                    '<div class="top-nav-inner">'
                    f'<a class="brand" href="{url_for("landing")}" aria-label="Notexia home">'
                    f'<span class="brand-logo" aria-hidden="true"><img src="{url_for("static", filename="images/notexia-logo.svg")}" alt=""></span>'
                    '<span class="brand-name">Notexia</span>'
                    '</a>'
                    '<div class="nav-cta">'
                    '<a class="btn-outline-purple" href="/">🏠 Home</a>'
                    '<a class="btn-outline-purple" href="/tools">Tools</a>'
                    '<a class="btn-outline-purple" href="/dashboard">Dashboard</a>'
                    '<a class="btn-outline-purple" href="/profile">Profile</a>'
                    '</div>'
                    '</div>'
                    '</div>'
                )
                updated_html = _re.sub(r'(<body[^>]*>)', r'\1\n' + shell_header, updated_html, count=1, flags=_re.IGNORECASE)
        except Exception:
            logger.exception('Failed to inject global shell header')

        # Only mark shell as ready when a global header is present.
        header_present = ('id="global-shell-header"' in updated_html) or ("id='global-shell-header'" in updated_html)
        if header_present:
            if 'class="nx-shell-ready"' not in updated_html and ' nx-shell-ready' not in updated_html:
                updated_html = _re.sub(
                    r'(<body[^>]*class=")([^"]*)(")',
                    lambda m: f'{m.group(1)}{m.group(2)} nx-shell-ready{m.group(3)}',
                    updated_html,
                    count=1,
                    flags=_re.IGNORECASE,
                )
                if 'nx-shell-ready' not in updated_html:
                    updated_html = _re.sub(r'(<body)([^>]*>)', r'\1 class="nx-shell-ready"\2', updated_html, count=1, flags=_re.IGNORECASE)

            # Force the unified navbar by removing legacy page-level navbars.
            updated_html = _re.sub(
                r'<nav[^>]*class="[^"]*\b(?:app-nav|top-nav|landing-nav|pro-nav)\b[^"]*"[^>]*>.*?</nav>',
                '',
                updated_html,
                flags=_re.IGNORECASE | _re.DOTALL,
            )

        try:
            if (not is_landing_page) and 'id="global-shell-footer"' not in updated_html:
                shell_footer = (
                    '<div id="global-shell-footer" class="global-shell-footer">'
                    '<div class="global-shell-wrap">'
                    '<span>Notexia</span>'
                    '<span class="global-shell-sep">•</span>'
                    '<span>Unified UI</span>'
                    '</div>'
                    '</div>'
                )
                updated_html = _re.sub(r'</body>', shell_footer + '\n</body>', updated_html, count=1, flags=_re.IGNORECASE)
        except Exception:
            logger.exception('Failed to inject global shell footer')

        if updated_html != html:
            response.set_data(updated_html)
            response.headers.pop('Content-Length', None)
    except Exception:
        # Never block response delivery for styling injection issues.
        pass
    return response

# ---- AI helpers / diagnostics ----
def _google_api_key() -> str:
    key = (os.environ.get('GOOGLE_API_KEY') or GOOGLE_API_KEY or '').strip()
    return key

def _google_model_name(default: str = 'gemini-2.0-flash') -> str:
    """Return normalized Google model name from env, avoiding '-latest' alias."""
    name = (os.environ.get('GOOGLE_API_MODEL') or GOOGLE_API_MODEL or '').strip()
    if name.endswith('-latest'):
        name = name.replace('-latest', '')
    return name or default

def _get_available_gemini_models():
    """Get list of available Gemini models that work with the current API"""
    # Updated with actual available models (Gemini 2.0 and 2.5)
    return [
        'models/gemini-2.5-flash',
        'models/gemini-2.0-flash',
        'models/gemini-2.5-pro',
        'models/gemini-2.0-flash-exp',
        'gemini-2.5-flash',
        'gemini-2.0-flash',
        'gemini-2.5-pro'
    ]

if genai:
    try:
        logger.info(f"Google GenAI SDK version: {getattr(genai, '__version__', 'unknown')} | model: {_google_model_name()}")
    except Exception:
        pass

# -------- Robust AI JSON parsing helpers -------- #

def _clean_notes_content(text: str) -> str:
    """Clean notes content by removing reference markers and embedded HTML.
    
    - Removes reference markers like [1], [2], [4], [5], etc.
    - Removes embedded HTML tags
    - Preserves sentence structure and meaning
    """
    if not isinstance(text, str):
        return str(text) if text else ''
    
    import re
    t = text
    
    # Remove reference markers like [1], [2], [4], [5], [12], etc.
    # Also handles patterns like [1][2] or [1, 2] or [1-5]
    t = re.sub(r'\[\d+(?:\s*[,\-]\s*\d+)*\]', '', t)
    
    # Remove superscript-style references (common in some formats)
    t = re.sub(r'<sup>\s*\[\d+\]\s*</sup>', '', t)
    t = re.sub(r'<sup>\s*\d+\s*</sup>', '', t)
    
    # Remove common HTML tags but keep their content
    # Tags like <span>, <div>, <p>, <a>, <em>, <strong>, <b>, <i>, <u>, etc.
    t = re.sub(r'</?(?:span|div|p|a|em|strong|b|i|u|font|small|big|sub|sup|mark|del|ins|s|cite|q|abbr|dfn|code|var|samp|kbd|pre|blockquote|br|hr|wbr)[^>]*>', '', t, flags=re.IGNORECASE)
    
    # Remove style and script tags entirely (including content)
    t = re.sub(r'<style[^>]*>[\s\S]*?</style>', '', t, flags=re.IGNORECASE)
    t = re.sub(r'<script[^>]*>[\s\S]*?</script>', '', t, flags=re.IGNORECASE)
    
    # Remove any remaining HTML tags
    t = re.sub(r'<[^>]+>', '', t)
    
    # Clean up HTML entities
    t = t.replace('&nbsp;', ' ')
    t = t.replace('&amp;', '&')
    t = t.replace('&lt;', '<')
    t = t.replace('&gt;', '>')
    t = t.replace('&quot;', '"')
    t = t.replace('&#39;', "'")
    t = t.replace('&apos;', "'")
    
    # Remove multiple consecutive spaces (but preserve newlines)
    t = re.sub(r'[ \t]+', ' ', t)
    
    # Remove spaces before punctuation
    t = re.sub(r'\s+([.,;:!?])', r'\1', t)
    
    # Clean up multiple newlines
    t = re.sub(r'\n{3,}', '\n\n', t)
    
    return t.strip()


def _clean_content_hierarchy(content_hierarchy: list) -> list:
    """Clean all text content in the content hierarchy."""
    if not content_hierarchy:
        return content_hierarchy
    
    cleaned = []
    for topic in content_hierarchy:
        if not isinstance(topic, dict):
            cleaned.append(topic)
            continue
        
        clean_topic = dict(topic)
        
        # Clean title
        if 'title' in clean_topic and clean_topic['title']:
            clean_topic['title'] = _clean_notes_content(str(clean_topic['title']))
        
        # Clean content items
        if 'content' in clean_topic:
            content = clean_topic['content']
            if isinstance(content, list):
                clean_topic['content'] = [_clean_notes_content(str(item)) for item in content if item]
            elif isinstance(content, str):
                clean_topic['content'] = [_clean_notes_content(content)]
        
        # Clean subtopics recursively
        if 'subtopics' in clean_topic and clean_topic['subtopics']:
            clean_subtopics = []
            for sub in clean_topic['subtopics']:
                if isinstance(sub, dict):
                    clean_sub = dict(sub)
                    if 'title' in clean_sub:
                        clean_sub['title'] = _clean_notes_content(str(clean_sub.get('title', '')))
                    if 'content' in clean_sub:
                        sub_content = clean_sub['content']
                        if isinstance(sub_content, list):
                            clean_sub['content'] = [_clean_notes_content(str(item)) for item in sub_content if item]
                        elif isinstance(sub_content, str):
                            clean_sub['content'] = [_clean_notes_content(sub_content)]
                    clean_subtopics.append(clean_sub)
                else:
                    clean_subtopics.append(sub)
            clean_topic['subtopics'] = clean_subtopics
        
        cleaned.append(clean_topic)
    
    return cleaned


def _extract_word_limit_from_instruction(instruction: str) -> int | None:
    """Extract requested max words from free-form instruction, if present."""
    if not isinstance(instruction, str) or not instruction.strip():
        return None
    # Handles prompts like: "in 500 words", "only 500 words", "500-word notes"
    m = _re.search(r'\b(?:only\s+|just\s+|sirf\s+)?(\d{2,5})\s*(?:-|\s*)words?\b', instruction, flags=_re.IGNORECASE)
    if not m:
        return None
    try:
        n = int(m.group(1))
        if 10 <= n <= 10000:
            return n
    except Exception:
        return None
    return None


def _truncate_text_to_words(text: str, max_words: int) -> str:
    """Return text truncated to at most max_words words."""
    if not isinstance(text, str):
        text = str(text) if text is not None else ''
    if max_words <= 0:
        return ''
    words = text.split()
    if len(words) <= max_words:
        return text
    return ' '.join(words[:max_words]).strip()


def _topics_total_word_count(topics: list) -> int:
    total = 0
    for t in topics or []:
        if not isinstance(t, dict):
            continue
        for p in (t.get('content') or []):
            total += len(str(p).split())
        for s in (t.get('subtopics') or []):
            if not isinstance(s, dict):
                continue
            for p in (s.get('content') or []):
                total += len(str(p).split())
    return total


def _padding_words(count: int) -> str:
    """Generate neutral filler text for exact word-count padding."""
    if count <= 0:
        return ''
    pool = (
        'Overall these notes reinforce the core ideas clearly and support quick revision and practical understanding'.split()
    )
    words = []
    while len(words) < count:
        words.extend(pool)
    return ' '.join(words[:count]).strip()


def _collect_content_slots(topics: list):
    """Return mutable text slots in reading order for content and subtopic content."""
    slots = []
    for t in topics or []:
        if not isinstance(t, dict):
            continue
        content = t.get('content') or []
        if not isinstance(content, list):
            content = [content] if content else []
            t['content'] = content
        for idx in range(len(content)):
            slots.append((content, idx))

        subtopics = t.get('subtopics') or []
        if not isinstance(subtopics, list):
            subtopics = []
            t['subtopics'] = subtopics
        for s in subtopics:
            if not isinstance(s, dict):
                continue
            scontent = s.get('content') or []
            if not isinstance(scontent, list):
                scontent = [scontent] if scontent else []
                s['content'] = scontent
            for idx in range(len(scontent)):
                slots.append((scontent, idx))
    return slots


def _find_last_text_slot(topics: list):
    """Find the last non-empty mutable text slot in reading order."""
    last_slot = None
    for t in topics or []:
        if not isinstance(t, dict):
            continue
        content_list = t.get('content') or []
        for idx, content in enumerate(content_list):
            if str(content).strip():
                last_slot = (content_list, idx)
        for s in (t.get('subtopics') or []):
            if not isinstance(s, dict):
                continue
            sub_content_list = s.get('content') or []
            for idx, content in enumerate(sub_content_list):
                if str(content).strip():
                    last_slot = (sub_content_list, idx)
    return last_slot


def _enforce_topics_word_limit(topics: list, max_words: int) -> list:
    """Adjust topic/subtopic content so total words equal max_words."""
    if not isinstance(topics, list) or max_words <= 0:
        return topics

    # Work on a normalized copy to preserve titles/images while editing content.
    out = []
    for t in topics:
        if not isinstance(t, dict):
            continue
        nt = dict(t)
        nt['content'] = list(nt.get('content') or []) if isinstance(nt.get('content'), list) else ([nt.get('content')] if nt.get('content') else [])
        nt['images'] = nt.get('images', []) if isinstance(nt.get('images', []), list) else []
        subtopics = nt.get('subtopics') or []
        nt['subtopics'] = []
        if isinstance(subtopics, list):
            for s in subtopics:
                if not isinstance(s, dict):
                    continue
                ns = dict(s)
                ns['content'] = list(ns.get('content') or []) if isinstance(ns.get('content'), list) else ([ns.get('content')] if ns.get('content') else [])
                nt['subtopics'].append(ns)
        out.append(nt)

    slots = _collect_content_slots(out)
    current_words = _topics_total_word_count(out)

    # Trim down if we are over target.
    remaining = max_words
    for container, idx in slots:
        text = str(container[idx] if idx < len(container) else '')
        words = [w for w in text.split() if w]
        wc = len(words)
        if remaining <= 0:
            container[idx] = ''
            continue
        if wc <= remaining:
            container[idx] = ' '.join(words).strip()
            remaining -= wc
        else:
            container[idx] = ' '.join(words[:remaining]).strip()
            remaining = 0

    current_words = _topics_total_word_count(out)
    if current_words >= max_words:
        return out

    # Pad with neutral filler so the final count matches exactly.
    missing = max_words - current_words
    filler = _padding_words(missing)
    if not filler:
        return out

    # Prefer the last existing non-empty text slot; if none exists, create a new content item.
    last_slot = _find_last_text_slot(out)
    if last_slot:
        last_container, last_idx = last_slot
        last_container[last_idx] = (str(last_container[last_idx]).strip() + ' ' + filler).strip()
    elif out:
        out[-1].setdefault('content', [])
        out[-1]['content'].append(filler)

    # Remove any empty slots created by trimming after padding has been applied.
    for t in out:
        t['content'] = [p for p in (t.get('content') or []) if str(p).strip()]
        cleaned_subtopics = []
        for s in (t.get('subtopics') or []):
            if not isinstance(s, dict):
                continue
            s['content'] = [p for p in (s.get('content') or []) if str(p).strip()]
            cleaned_subtopics.append(s)
        t['subtopics'] = cleaned_subtopics
    return out


def _clean_ai_text(text: str) -> str:
    """Normalize common LLM artifacts before JSON parsing.

    - Strip code fences
    - Replace smart quotes
    - Remove zero-width/BOM
    - Strip JS-style comments
    - Remove trailing commas
    """
    if not isinstance(text, str):
        text = str(text)
    t = text.strip()
    # Remove fenced code blocks (keep inner)
    import re
    m = re.search(r"```(?:json|json5)?\s*([\s\S]*?)```", t, re.IGNORECASE)
    if m:
        t = m.group(1).strip()

    # Replace smart quotes with straight quotes
    trans = {
        ord('\u201c'): '"', ord('\u201d'): '"', ord('\u201e'): '"', ord('\u201f'): '"',
        ord('\u2018'): "'", ord('\u2019'): "'", ord('\u201a'): "'", ord('\u201b'): "'",
    }
    t = t.translate(trans)
    # Remove zero-width and BOM characters
    t = t.replace('\ufeff', '').replace('\u200b', '').replace('\u200c', '').replace('\u200d', '')

    # Remove JS/TS comments (// and /* */) outside of strings (best-effort with regex)
    # First remove block comments
    t = re.sub(r"/\*.*?\*/", "", t, flags=re.DOTALL)
    # Then line comments
    t = re.sub(r"(^|\s)//.*$", r"\1", t, flags=re.MULTILINE)

    # Remove trailing commas before closing braces/brackets (apply twice in case of nesting)
    def _rm_trailing_commas(s: str) -> str:
        s = re.sub(r",\s*(\})", r"\1", s)
        s = re.sub(r",\s*(\])", r"\1", s)
        return s
    t = _rm_trailing_commas(_rm_trailing_commas(t))
    return t.strip()

def _extract_balanced_json(text: str) -> str | None:
    """Extract the largest balanced JSON substring starting at the first { or [.
    Ignores braces within string literals.
    """
    if not text:
        return None
    start = None
    for i, ch in enumerate(text):
        if ch in '{[':
            start = i
            break
    if start is None:
        return None
    s = text[start:]
    stack = []
    in_str = False
    esc = False
    for i, ch in enumerate(s):
        if in_str:
            if esc:
                esc = False
            elif ch == '\\':
                esc = True
            elif ch == '"':
                in_str = False
        else:
            if ch == '"':
                in_str = True
            elif ch in '{[':
                stack.append(ch)
            elif ch in '}]':
                if not stack:
                    break
                open_ch = stack.pop()
                if (open_ch, ch) not in (('{', '}'), ('[', ']')):
                    # Mismatch; give up
                    return None
                if not stack:
                    # end index inclusive
                    end = i + 1
                    return s[:end]
    return None

def _try_single_quote_fix(s: str) -> str:
    """Best-effort convert JSON-like strings with single quotes to valid JSON.
    Converts 'key': 'value' to "key": "value" while avoiding apostrophes inside words.
    """
    import re
    # keys: {'key': ...} -> {"key": ...}
    def _repl_key(m):
        return f"{m.group(1)}{m.group(2)}\"{m.group(3)}\"{m.group(4)}"
    s = re.sub(r"(\{|\[|,)(\s*)'([^'\n\r]+?)'(\s*:)", _repl_key, s)
    # string values: : 'value' (,]})-> : "value" (,]})
    def _repl_val(m):
        return f": \"{m.group(1)}\"{m.group(2)}"
    s = re.sub(r":\s*'([^'\n\r]*?)'(\s*[,}\]])", _repl_val, s)
    return s

def _parse_ai_json(raw_text: str):
    """Parse LLM output into a Python object with multiple fallbacks."""
    import json as _json
    import re as _re
    
    if not raw_text or not raw_text.strip():
        return None
    
    txt = _clean_ai_text(raw_text)
    
    # First attempt direct parse
    try:
        return _json.loads(txt)
    except Exception:
        pass
    
    # Try to extract JSON from markdown code blocks (handles ```json\n...\n```)
    code_block_match = _re.search(r'```(?:json|JSON)?\s*\n?([\s\S]*?)\n?```', raw_text, _re.IGNORECASE)
    if code_block_match:
        try:
            extracted = code_block_match.group(1).strip()
            return _json.loads(extracted)
        except Exception:
            pass
    
    # Try balanced snippet extraction
    snippet = _extract_balanced_json(txt)
    if snippet:
        try:
            return _json.loads(snippet)
        except Exception:
            # Try with trailing comma cleanup once more
            cleaned = _clean_ai_text(snippet)
            try:
                return _json.loads(cleaned)
            except Exception:
                # Try single-quote fix
                try:
                    return _json.loads(_try_single_quote_fix(cleaned))
                except Exception:
                    pass
    
    # Try to find any JSON array or object in the text
    for pattern in [r'\[\s*\{[\s\S]*\}\s*\]', r'\{[\s\S]*"topics"[\s\S]*\}']:
        match = _re.search(pattern, txt)
        if match:
            try:
                return _json.loads(match.group(0))
            except Exception:
                pass
    
    # As a last resort, attempt single-quote fix on full text
    try:
        return _json.loads(_try_single_quote_fix(txt))
    except Exception:
        return None

# -------- Content normalization helpers (paragraphs, dedup) -------- #
def _collapse_repeated_words(text: str) -> str:
    # Collapse immediate repeated words like "very very" -> "very"
    try:
        return _re.sub(r"\b(\w+)(\s+\1\b)+", r"\1", text, flags=_re.IGNORECASE)
    except Exception:
        return text

def _sent_tokenize(lines):
    buf = []
    for ln in lines or []:
        if not isinstance(ln, str):
            continue
        s = ln.strip()
        if not s:
            continue
        # Remove common bullet markers
        s = _re.sub(r"^\s*([\-\u2022\u2023\u25E6\*]+)\s+", "", s)
        # Collapse repeated words
        s = _collapse_repeated_words(s)
        # Split into sentences
        parts = _re.split(r"(?<=[\.!?])\s+", s)
        for p in parts:
            p = p.strip()
            if len(p) >= 3:
                buf.append(p)
    return buf

def _dedup_sentences(sents):
    seen = set()
    out = []
    for s in sents:
        key = _re.sub(r"\W+", "", s).casefold()
        if key and key not in seen:
            seen.add(key)
            out.append(s)
    return out

def _group_into_paragraphs(sents, max_chars: int = 450, max_sents: int = 4):
    paras = []
    cur = []
    cur_len = 0
    for s in sents:
        if not s:
            continue
        if cur and (cur_len + 1 + len(s) > max_chars or len(cur) >= max_sents):
            paras.append(" ".join(cur))
            cur = []
            cur_len = 0
        cur.append(s)
        cur_len += len(s) + 1
    if cur:
        paras.append(" ".join(cur))
    return paras

def _normalize_topics_to_paragraphs(topics):
    try:
        norm = []
        for t in topics or []:
            if not isinstance(t, dict):
                continue
            content = t.get('content', []) or []
            sents = _sent_tokenize(content)
            sents = _dedup_sentences(sents)
            paras = _group_into_paragraphs(sents)
            new_t = dict(t)
            new_t['content'] = paras
            norm.append(new_t)
        return norm or topics
    except Exception:
        return topics
# Directories
UPLOAD_FOLDER = os.path.join(basedir, 'uploads')
IMAGE_FOLDER = os.path.join(basedir, 'static/images')
OUTPUT_FOLDER = os.path.join(basedir, 'output')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(IMAGE_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['IMAGE_FOLDER'] = IMAGE_FOLDER
app.config['OUTPUT_FOLDER'] = OUTPUT_FOLDER

# Lightweight disk backup for content across session restarts
SESSIONS_FOLDER = os.path.join(basedir, 'temp', 'sessions')
os.makedirs(SESSIONS_FOLDER, exist_ok=True)

def _session_backup_path(content_id: str) -> str:
    safe = secure_filename(content_id)
    return os.path.join(SESSIONS_FOLDER, f'{safe}.json')

def _save_content_backup(content_id: str, content_hierarchy):
    try:
        p = _session_backup_path(content_id)
        with open(p, 'w', encoding='utf-8') as f:
            json.dump(content_hierarchy, f, ensure_ascii=False)
        logger.info(f"Saved content backup {p}")
    except Exception as e:
        logger.warning(f"Failed to save content backup for {content_id}: {e}")

def _load_content_backup(content_id: str):
    try:
        p = _session_backup_path(content_id)
        if os.path.exists(p):
            with open(p, 'r', encoding='utf-8') as f:
                data = json.load(f)
            logger.info(f"Loaded content backup {p}")
            return data
    except Exception as e:
        logger.warning(f"Failed to load content backup for {content_id}: {e}")
    return None

def _load_latest_content_backup():
    """Return the most recently modified valid backup as (content_id, content)."""
    try:
        candidates = sorted(
            glob.glob(os.path.join(SESSIONS_FOLDER, '*.json')),
            key=os.path.getmtime,
            reverse=True,
        )
        for path in candidates:
            content_id = os.path.splitext(os.path.basename(path))[0]
            data = _load_content_backup(content_id)
            if isinstance(data, list) and data:
                return content_id, _ensure_topic_dicts(data)
    except Exception as e:
        logger.warning(f"Failed loading latest content backup: {e}")
    return None, None

def _process_code_blocks(text: str) -> str:
    """Process code blocks in text and wrap them with proper HTML tags for syntax highlighting.
    
    Supports both fenced code blocks (```language code ```) and inline code (`code`).
    """
    import re
    
    if not isinstance(text, str):
        return text
    
    # Process fenced code blocks (```language...```)
    def replace_fenced_code(match):
        lang = match.group(1) or 'plaintext'
        code = match.group(2)
        # Escape HTML entities in code
        code = _html.escape(code)
        return f'<pre><code class="language-{lang}">{code}</code></pre>'
    
    # Match fenced code blocks: ```language\ncode\n```
    text = re.sub(r'```(\w+)?\s*\n(.*?)```', replace_fenced_code, text, flags=re.DOTALL)
    
    # Process inline code (`code`)
    def replace_inline_code(match):
        code = match.group(1)
        # Escape HTML entities
        code = _html.escape(code)
        return f'<code>{code}</code>'
    
    # Match inline code: `code` (but not inside <pre> or <code> tags)
    text = re.sub(r'`([^`]+)`', replace_inline_code, text)
    
    return text

def _process_latex_math(text: str) -> str:
    """Process LaTeX math expressions in text for KaTeX rendering.
    
    Supports:
    - Display math: $$...$$, \\[...\\]
    - Inline math: $...$, \\(...\\)
    """
    import re
    
    if not isinstance(text, str):
        return text
    
    # Protect code blocks from LaTeX processing
    code_blocks = []
    def save_code_block(match):
        code_blocks.append(match.group(0))
        return f'__CODE_BLOCK_{len(code_blocks)-1}__'
    
    text = re.sub(r'<pre><code[^>]*>.*?</code></pre>', save_code_block, text, flags=re.DOTALL)
    text = re.sub(r'<code>.*?</code>', save_code_block, text, flags=re.DOTALL)
    
    # Process display math: $$...$$ or \[...\]
    def replace_display_math(match):
        math = match.group(1).strip()
        # Escape HTML but keep LaTeX commands
        return f'<span class="math-display">\\[{math}\\]</span>'
    
    text = re.sub(r'\$\$(.*?)\$\$', replace_display_math, text, flags=re.DOTALL)
    text = re.sub(r'\\\[(.*?)\\\]', replace_display_math, text, flags=re.DOTALL)
    
    # Process inline math: $...$ or \(...\)
    def replace_inline_math(match):
        math = match.group(1).strip()
        return f'<span class="math-inline">\\({math}\\)</span>'
    
    # Match $...$ but not $$...$$
    text = re.sub(r'(?<!\$)\$(?!\$)([^\$]+?)\$(?!\$)', replace_inline_math, text)
    text = re.sub(r'\\\((.*?)\\\)', replace_inline_math, text, flags=re.DOTALL)
    
    # Restore code blocks
    for i, code_block in enumerate(code_blocks):
        text = text.replace(f'__CODE_BLOCK_{i}__', code_block)
    
    return text

def _format_content_with_code_highlighting(content_hierarchy):
    """Process all content in hierarchy to add code block formatting and LaTeX math rendering."""
    if not content_hierarchy:
        return content_hierarchy
    
    try:
        for topic in content_hierarchy:
            # Process main content
            if 'content' in topic and isinstance(topic['content'], list):
                processed_content = []
                for item in topic['content']:
                    item = _process_code_blocks(item)
                    item = _process_latex_math(item)
                    processed_content.append(item)
                topic['content'] = processed_content
            
            # Process subtopics
            if 'subtopics' in topic and isinstance(topic['subtopics'], list):
                for subtopic in topic['subtopics']:
                    if 'content' in subtopic and isinstance(subtopic['content'], list):
                        processed_content = []
                        for item in subtopic['content']:
                            item = _process_code_blocks(item)
                            item = _process_latex_math(item)
                            processed_content.append(item)
                        subtopic['content'] = processed_content
    except Exception as e:
        logger.warning(f"Failed to process code blocks and LaTeX: {e}")
    
    return content_hierarchy

def _format_inline_markers_for_review(text: str) -> str:
    """Render lightweight inline markers used by Edit page into safe HTML for Review."""
    if text is None:
        return ''

    s = str(text)

    # If content already contains rendered HTML blocks, keep as-is.
    lowered = s.lower()
    if ('<pre' in lowered or '<code' in lowered or 'class="math-' in lowered or "class='math-" in lowered):
        return s

    # Escape first, then apply marker replacements.
    t = _html.escape(s)

    # Font size marker: [size=14]text[/size]
    t = _re.sub(r"\[size=(\d{1,2})\]([\s\S]+?)\[/size\]", lambda m: f'<span style="font-size:{m.group(1)}px">{m.group(2)}</span>', t)
    # Bold: **text**
    t = _re.sub(r"\*\*([\s\S]+?)\*\*", r"<b>\1</b>", t)
    # Italic: *text* (not **)
    t = _re.sub(r"(?<!\*)\*(?!\*)([\s\S]+?)(?<!\*)\*(?!\*)", r"<i>\1</i>", t)
    # Underline: __text__
    t = _re.sub(r"__([\s\S]+?)__", r"<u>\1</u>", t)
    # Default highlight: ==text==
    t = _re.sub(r"==([\s\S]+?)==", r"<span style=\"background-color:yellow\">\1</span>", t)
    # Color highlight: [hl=color]text[/hl]
    def _hl_color(m):
        color = (m.group(1) or '').lower()
        inner = m.group(2)
        palette = {
            'yellow': 'yellow',
            'green': 'lightgreen',
            'blue': '#b3d4fc',
            'pink': '#ffd1dc',
            'cyan': '#c8f7ff',
            'orange': '#ffe0b2',
        }
        back = palette.get(color, 'yellow')
        return f'<span style="background-color:{back}">{inner}</span>'
    t = _re.sub(r"\[hl=([a-zA-Z]+)\]([\s\S]+?)\[/hl\]", _hl_color, t)

    return t

def _apply_review_inline_formatting(content_hierarchy: list) -> list:
    """Apply inline marker rendering to topic and subtopic content for review output."""
    if not content_hierarchy:
        return content_hierarchy
    try:
        for topic in content_hierarchy:
            if not isinstance(topic, dict):
                continue
            topic['content'] = [_format_inline_markers_for_review(x) for x in (topic.get('content') or [])]
            for sub in (topic.get('subtopics') or []):
                if isinstance(sub, dict):
                    sub['content'] = [_format_inline_markers_for_review(x) for x in (sub.get('content') or [])]
    except Exception as e:
        logger.warning(f"Failed to apply review marker formatting: {e}")
    return content_hierarchy

# ===== Citation Management System =====

def _format_author_name(author: str, style: str, is_first: bool = True) -> str:
    """Format author name according to citation style."""
    parts = author.strip().split()
    if not parts:
        return ""
    
    if len(parts) == 1:
        return parts[0]
    
    last_name = parts[-1]
    first_names = parts[:-1]
    
    if style == 'apa':
        # APA: Last, F. M.
        initials = ''.join([f"{n[0]}." for n in first_names if n])
        return f"{last_name}, {initials}"
    elif style == 'mla':
        # MLA: Last, First Middle
        return f"{last_name}, {' '.join(first_names)}"
    elif style == 'chicago':
        # Chicago: Last, First Middle (first author) or First Last (subsequent)
        if is_first:
            return f"{last_name}, {' '.join(first_names)}"
        else:
            return f"{' '.join(first_names)} {last_name}"
    elif style == 'ieee':
        # IEEE: F. M. Last
        initials = ' '.join([f"{n[0]}." for n in first_names if n])
        return f"{initials} {last_name}"
    elif style == 'harvard':
        # Harvard: Last, F.M.
        initials = '.'.join([n[0] for n in first_names if n]) + '.'
        return f"{last_name}, {initials}"
    else:
        return author

def _format_authors(authors: list, style: str, max_authors: int = None) -> str:
    """Format multiple authors according to citation style."""
    if not authors:
        return ""
    
    if style == 'apa':
        # APA: Last1, F. M., Last2, F. M., & Last3, F. M.
        if len(authors) > 20:
            formatted = [_format_author_name(a, style) for a in authors[:19]]
            return ', '.join(formatted) + ', ... ' + _format_author_name(authors[-1], style)
        formatted = [_format_author_name(a, style) for a in authors]
        if len(formatted) == 1:
            return formatted[0]
        elif len(formatted) == 2:
            return f"{formatted[0]}, & {formatted[1]}"
        else:
            return ', '.join(formatted[:-1]) + f", & {formatted[-1]}"
    
    elif style == 'mla':
        # MLA: Last1, First1, First2 Last2, and First3 Last3
        if len(authors) > 3:
            return _format_author_name(authors[0], style) + ", et al."
        formatted = [_format_author_name(authors[0], style)]
        for i, author in enumerate(authors[1:], 1):
            parts = author.strip().split()
            if parts:
                formatted.append(f"{' '.join(parts[:-1])} {parts[-1]}")
        if len(formatted) == 2:
            return f"{formatted[0]}, and {formatted[1]}"
        elif len(formatted) > 2:
            return ', '.join(formatted[:-1]) + f", and {formatted[-1]}"
        return formatted[0]
    
    elif style == 'chicago':
        # Chicago: Last1, First1, First2 Last2, and First3 Last3
        if len(authors) > 10:
            return _format_author_name(authors[0], style, True) + ", et al."
        formatted = [_format_author_name(authors[0], style, True)]
        for author in authors[1:]:
            formatted.append(_format_author_name(author, style, False))
        if len(formatted) == 2:
            return f"{formatted[0]}, and {formatted[1]}"
        elif len(formatted) > 2:
            return ', '.join(formatted[:-1]) + f", and {formatted[-1]}"
        return formatted[0]
    
    elif style == 'ieee':
        # IEEE: F. M. Last1, F. M. Last2, and F. M. Last3
        if len(authors) > 6:
            formatted = [_format_author_name(a, style) for a in authors[:1]]
            return formatted[0] + ", et al."
        formatted = [_format_author_name(a, style) for a in authors]
        if len(formatted) <= 2:
            return ' and '.join(formatted)
        return ', '.join(formatted[:-1]) + f", and {formatted[-1]}"
    
    elif style == 'harvard':
        # Harvard: Last1, F.M., Last2, F.M. & Last3, F.M.
        formatted = [_format_author_name(a, style) for a in authors]
        if len(formatted) == 1:
            return formatted[0]
        elif len(formatted) == 2:
            return f"{formatted[0]} & {formatted[1]}"
        else:
            return ', '.join(formatted[:-1]) + f" & {formatted[-1]}"
    
    return ', '.join(authors)

def _format_citation(citation_data: dict, style: str = 'apa') -> str:
    """Format citation according to specified style.
    
    citation_data keys:
    - type: book, journal, website, conference, etc.
    - authors: list of author names
    - year: publication year
    - title: title of work
    - journal: journal name (for articles)
    - volume, issue, pages: journal info
    - publisher, city: book info
    - url, access_date: web info
    - doi: digital object identifier
    """
    ctype = citation_data.get('type', 'book').lower()
    authors = citation_data.get('authors', [])
    year = citation_data.get('year', 'n.d.')
    title = citation_data.get('title', 'Untitled')
    
    if style == 'apa':
        return _format_citation_apa(citation_data, ctype, authors, year, title)
    elif style == 'mla':
        return _format_citation_mla(citation_data, ctype, authors, year, title)
    elif style == 'chicago':
        return _format_citation_chicago(citation_data, ctype, authors, year, title)
    elif style == 'ieee':
        return _format_citation_ieee(citation_data, ctype, authors, year, title)
    elif style == 'harvard':
        return _format_citation_harvard(citation_data, ctype, authors, year, title)
    else:
        return _format_citation_apa(citation_data, ctype, authors, year, title)

def _format_citation_apa(data: dict, ctype: str, authors: list, year: str, title: str) -> str:
    """Format citation in APA style (7th edition)."""
    author_str = _format_authors(authors, 'apa')
    
    if ctype == 'book':
        publisher = data.get('publisher', '')
        city = data.get('city', '')
        edition = data.get('edition', '')
        
        citation = f"{author_str} ({year}). <i>{title}</i>"
        if edition:
            citation += f" ({edition})"
        if publisher:
            citation += f". {publisher}"
        citation += "."
        return citation
    
    elif ctype == 'journal':
        journal = data.get('journal', '')
        volume = data.get('volume', '')
        issue = data.get('issue', '')
        pages = data.get('pages', '')
        doi = data.get('doi', '')
        
        citation = f"{author_str} ({year}). {title}. <i>{journal}</i>"
        if volume:
            citation += f", <i>{volume}</i>"
        if issue:
            citation += f"({issue})"
        if pages:
            citation += f", {pages}"
        if doi:
            citation += f". https://doi.org/{doi}"
        citation += "."
        return citation
    
    elif ctype == 'website':
        url = data.get('url', '')
        site_name = data.get('site_name', '')
        access_date = data.get('access_date', '')
        
        citation = f"{author_str} ({year}). {title}"
        if site_name:
            citation += f". <i>{site_name}</i>"
        if url:
            citation += f". {url}"
        citation += "."
        return citation
    
    elif ctype == 'conference':
        conference = data.get('conference', '')
        location = data.get('location', '')
        pages = data.get('pages', '')
        
        citation = f"{author_str} ({year}). {title}"
        if conference:
            citation += f". In <i>{conference}</i>"
        if pages:
            citation += f" (pp. {pages})"
        if location:
            citation += f". {location}"
        citation += "."
        return citation
    
    else:
        return f"{author_str} ({year}). {title}."

def _format_citation_mla(data: dict, ctype: str, authors: list, year: str, title: str) -> str:
    """Format citation in MLA style (9th edition)."""
    author_str = _format_authors(authors, 'mla')
    
    if ctype == 'book':
        publisher = data.get('publisher', '')
        
        citation = f"{author_str}. <i>{title}</i>"
        if publisher:
            citation += f". {publisher}"
        citation += f", {year}."
        return citation
    
    elif ctype == 'journal':
        journal = data.get('journal', '')
        volume = data.get('volume', '')
        issue = data.get('issue', '')
        pages = data.get('pages', '')
        
        citation = f"{author_str}. \"{title}.\" <i>{journal}</i>"
        if volume:
            citation += f", vol. {volume}"
        if issue:
            citation += f", no. {issue}"
        citation += f", {year}"
        if pages:
            citation += f", pp. {pages}"
        citation += "."
        return citation
    
    elif ctype == 'website':
        url = data.get('url', '')
        site_name = data.get('site_name', '')
        access_date = data.get('access_date', '')
        
        citation = f"{author_str}. \"{title}.\""
        if site_name:
            citation += f" <i>{site_name}</i>"
        citation += f", {year}"
        if url:
            citation += f", {url}"
        if access_date:
            citation += f". Accessed {access_date}"
        citation += "."
        return citation
    
    else:
        return f"{author_str}. <i>{title}</i>. {year}."

def _format_citation_chicago(data: dict, ctype: str, authors: list, year: str, title: str) -> str:
    """Format citation in Chicago style (17th edition)."""
    author_str = _format_authors(authors, 'chicago')
    
    if ctype == 'book':
        publisher = data.get('publisher', '')
        city = data.get('city', '')
        
        citation = f"{author_str}. <i>{title}</i>."
        if city and publisher:
            citation += f" {city}: {publisher}"
        elif publisher:
            citation += f" {publisher}"
        citation += f", {year}."
        return citation
    
    elif ctype == 'journal':
        journal = data.get('journal', '')
        volume = data.get('volume', '')
        issue = data.get('issue', '')
        pages = data.get('pages', '')
        
        citation = f"{author_str}. \"{title}.\" <i>{journal}</i> {volume}"
        if issue:
            citation += f", no. {issue}"
        citation += f" ({year})"
        if pages:
            citation += f": {pages}"
        citation += "."
        return citation
    
    elif ctype == 'website':
        url = data.get('url', '')
        access_date = data.get('access_date', '')
        
        citation = f"{author_str}. \"{title}.\""
        if url:
            citation += f" Accessed {access_date if access_date else year}. {url}"
        citation += "."
        return citation
    
    else:
        return f"{author_str}. {title}. {year}."

def _format_citation_ieee(data: dict, ctype: str, authors: list, year: str, title: str) -> str:
    """Format citation in IEEE style."""
    author_str = _format_authors(authors, 'ieee')
    
    if ctype == 'book':
        publisher = data.get('publisher', '')
        city = data.get('city', '')
        
        citation = f"{author_str}, <i>{title}</i>"
        if city and publisher:
            citation += f". {city}: {publisher}"
        elif publisher:
            citation += f". {publisher}"
        citation += f", {year}."
        return citation
    
    elif ctype == 'journal':
        journal = data.get('journal', '')
        volume = data.get('volume', '')
        issue = data.get('issue', '')
        pages = data.get('pages', '')
        
        citation = f"{author_str}, \"{title},\" <i>{journal}</i>"
        if volume:
            citation += f", vol. {volume}"
        if issue:
            citation += f", no. {issue}"
        if pages:
            citation += f", pp. {pages}"
        citation += f", {year}."
        return citation
    
    elif ctype == 'website':
        url = data.get('url', '')
        access_date = data.get('access_date', '')
        
        citation = f"{author_str}, \"{title}\""
        if url:
            citation += f", {url}"
        if access_date:
            citation += f" (accessed {access_date})"
        citation += "."
        return citation
    
    elif ctype == 'conference':
        conference = data.get('conference', '')
        pages = data.get('pages', '')
        
        citation = f"{author_str}, \"{title},\" in <i>{conference}</i>, {year}"
        if pages:
            citation += f", pp. {pages}"
        citation += "."
        return citation
    
    else:
        return f"{author_str}, {title}, {year}."

def _format_citation_harvard(data: dict, ctype: str, authors: list, year: str, title: str) -> str:
    """Format citation in Harvard style."""
    author_str = _format_authors(authors, 'harvard')
    
    if ctype == 'book':
        publisher = data.get('publisher', '')
        city = data.get('city', '')
        
        citation = f"{author_str} {year}, <i>{title}</i>"
        if city and publisher:
            citation += f", {city}: {publisher}"
        elif publisher:
            citation += f", {publisher}"
        citation += "."
        return citation
    
    elif ctype == 'journal':
        journal = data.get('journal', '')
        volume = data.get('volume', '')
        issue = data.get('issue', '')
        pages = data.get('pages', '')
        
        citation = f"{author_str} {year}, '{title}', <i>{journal}</i>"
        if volume:
            citation += f", vol. {volume}"
        if issue:
            citation += f", no. {issue}"
        if pages:
            citation += f", pp. {pages}"
        citation += "."
        return citation
    
    elif ctype == 'website':
        url = data.get('url', '')
        access_date = data.get('access_date', '')
        
        citation = f"{author_str} {year}, <i>{title}</i>"
        if url:
            citation += f", viewed {access_date if access_date else year}, <{url}>"
        citation += "."
        return citation
    
    else:
        return f"{author_str} {year}, {title}."

# Optional: Configure Tesseract path from environment and auto-detect common locations (Windows support)
try:
    _tess_path = os.environ.get('TESSERACT_CMD') or os.environ.get('TESSERACT_PATH') or ''
    if _has_pytesseract:
        import pytesseract as _pt
        configured = False
        if _tess_path:
            # Only set if the provided executable exists; otherwise skip to PATH/common
            if os.path.isabs(_tess_path) and not os.path.exists(_tess_path):
                logger.warning(f"TESSERACT_CMD points to a non-existent file: {_tess_path}")
            else:
                _pt.pytesseract.tesseract_cmd = _tess_path
                configured = True
                logger.info(f"Using Tesseract from .env: {_tess_path}")
        else:
            # Try PATH first
            try:
                import shutil as _sh
                which = _sh.which('tesseract')
            except Exception:
                which = None
            if which:
                _pt.pytesseract.tesseract_cmd = which
                configured = True
                logger.info(f"Using Tesseract from PATH: {which}")
            else:
                # Probe common Windows install locations
                candidates = [
                    r"C:\\Program Files\\Tesseract-OCR\\tesseract.exe",
                    r"C:\\Program Files (x86)\\Tesseract-OCR\\tesseract.exe",
                    r"C:\\ProgramData\\chocolatey\\bin\\tesseract.exe",
                ]
                for c in candidates:
                    try:
                        if os.path.exists(c):
                            _pt.pytesseract.tesseract_cmd = c
                            configured = True
                            logger.info(f"Using Tesseract from common location: {c}")
                            break
                    except Exception:
                        pass
        # Log version if configured
        # if configured:
        #     try:
        #         v = _pt.get_tesseract_version()
        #         logger.info(f"Tesseract version detected: {v}")
        #     except Exception:
        #         pass
except Exception as _e:
    logger.warning(f"Failed to set or auto-detect Tesseract: {_e}")

@app.route('/health/ocr')
def health_ocr():
    """Report OCR availability and configuration."""
    easyocr_available = False
    try:
        import importlib.util as _importlib_util
        easyocr_available = bool(_importlib_util.find_spec('easyocr'))
    except Exception:
        easyocr_available = False

    preferred_engine = (os.environ.get('OCR_ENGINE') or 'auto').strip().lower() or 'auto'
    vision_available = bool(genai and _google_api_key())

    info = {
        'pytesseract_installed': _has_pytesseract,
        'tesseract_cmd': None,
        'tesseract_in_path': None,
        'tesseract_version': None,
        'easyocr_available': easyocr_available,
        'preferred_engine': preferred_engine,
        'ocr_ready': False,
        'warnings': [],
        'error': None,
        'vision_fallback_available': vision_available,
    }
    try:
        import shutil as _sh
        info['tesseract_in_path'] = bool(_sh.which('tesseract'))
    except Exception:
        info['tesseract_in_path'] = False
    try:
        if _has_pytesseract and pytesseract is not None:
            info['tesseract_cmd'] = getattr(pytesseract.pytesseract, 'tesseract_cmd', None)
            try:
                ver = pytesseract.get_tesseract_version()
                info['tesseract_version'] = str(ver)
            except Exception as e:
                # Tesseract binary may be missing while other OCR backends are available.
                if info['tesseract_in_path']:
                    info['error'] = f"version_check_failed: {e}"
                else:
                    info['warnings'].append(f"tesseract_unavailable: {e}")
    except Exception as e:
        info['error'] = str(e)

    info['ocr_ready'] = bool(
        info.get('tesseract_version') or
        info.get('easyocr_available') or
        info.get('vision_fallback_available')
    )

    if not info['ocr_ready'] and not info['error']:
        info['error'] = 'No OCR backend available (tesseract/easyocr/google-vision).'
    return jsonify(info)

# (logging already configured above)

# Ensure content is a list of topic dicts
def _ensure_topic_dicts(content):
    try:
        if not isinstance(content, list):
            return []
        # Case: list of strings -> single Transcript topic
        if content and all(isinstance(x, str) for x in content):
            return [{
                'title': 'Transcript',
                'content': [str(x) for x in content if str(x).strip()],
                'images': [],
                'subtopics': []
            }]
        def _norm_image_item(img):
            try:
                if isinstance(img, dict):
                    url = img.get('url') or img.get('src') or img.get('href') or img.get('image_url') or img.get('link') or ''
                    label = img.get('label') or img.get('alt') or img.get('title') or ''
                    url = str(url).strip()
                    if not url:
                        return None
                    return {'url': url, 'label': label}
                elif isinstance(img, str):
                    s = img.strip()
                    if not s:
                        return None
                    return {'url': s, 'label': ''}
            except Exception:
                return None
            return None
        norm = []
        for item in content:
            if isinstance(item, dict):
                title = (item.get('title') or 'Untitled')
                paras = item.get('content', []) or []
                if isinstance(paras, str):
                    paras = [paras]
                # Normalize images into list of {url,label}
                images_raw = item.get('images', []) or []
                images = []
                if isinstance(images_raw, list):
                    for it in images_raw:
                        ni = _norm_image_item(it)
                        if ni:
                            images.append(ni)
                elif isinstance(images_raw, (str, dict)):
                    ni = _norm_image_item(images_raw)
                    if ni:
                        images = [ni]
                subs = item.get('subtopics', []) or []
                norm.append({'title': str(title), 'content': [str(p) for p in paras], 'images': images, 'subtopics': subs})
            elif isinstance(item, str):
                norm.append({'title': 'Untitled', 'content': [item], 'images': [], 'subtopics': []})
        return norm
    except Exception:
        return content

# ----------------- AI Edit Notes Endpoint ----------------- #
def _build_ai_prompt(instruction, topics, options: dict | None = None):
    """Build a strict JSON-only prompt with style/tone/length/language hints.

    options keys (all optional):
    - style: concise|detailed|bulleted|paragraphs
    - tone: academic|casual|neutral
    - max_length: int (approx max chars per paragraph)
    - language: target language code (e.g., en, hi)
    """
    opts = options or {}
    style = (opts.get('style') or '').lower()
    tone = (opts.get('tone') or '').lower()
    max_len = opts.get('max_length')
    lang = (opts.get('language') or '').strip()
    requested_words = _extract_word_limit_from_instruction(instruction)

    style_guidance = []
    if style in ('concise', 'detailed', 'bulleted', 'paragraphs'):
        if style == 'concise':
            style_guidance.append('- Write concise, information-dense paragraphs; avoid redundancy.')
        elif style == 'detailed':
            style_guidance.append('- Write detailed, well-explained paragraphs with examples where relevant.')
        elif style == 'bulleted':
            style_guidance.append('- Prefer bullet points; each bullet should be a clear, full sentence.')
        elif style == 'paragraphs':
            style_guidance.append('- Prefer paragraphs instead of bullets; merge related points.')
    if tone in ('academic', 'casual'):
        if tone == 'academic':
            style_guidance.append('- Use an academic tone: precise, formal, and objective.')
        elif tone == 'casual':
            style_guidance.append('- Use a casual, approachable tone without slang.')
    if isinstance(max_len, int) and max_len > 50:
        style_guidance.append(f'- Keep each paragraph under ~{max_len} characters when possible.')
    if isinstance(requested_words, int) and requested_words > 0:
        style_guidance.append(f'- Total combined words across all content and subtopics must not exceed {requested_words} words.')
    if lang:
        style_guidance.append(f'- Write all output in language: {lang}.')

    style_text = ("\n" + "\n".join(style_guidance) + "\n") if style_guidance else "\n"

    return (
        "You are an assistant editing structured lecture notes.\n"
        "- You may add/remove/rewrite/reorder topics entirely.\n"
        "- You may also add/remove/replace IMAGES for any topic.\n"
        "  For new images, prefer full http(s) URLs. You may also reference existing local filenames (do not invent paths).\n"
        "  To remove an image, simply omit it from the images list.\n"
        "- Keep output strictly as JSON only. Do not include prose.\n"
        "- Output must be either an array of topics or {\"topics\": [...]} with the following shape:\n"
        "  [ {\n"
        "      \"title\": string,\n"
        "      \"content\": array of strings,\n"
        "      \"images\": array of {url:string,label?:string},\n"
        "      \"subtopics\": array of {title:string, content: array of strings}\n"
        "    } ]\n"
        f"{style_text}"
        f"User instruction:\n{instruction}\n\n"
        f"Current topics JSON:\n{json.dumps(topics, indent=2)}\n\n"
        "Now return ONLY JSON with the edited topics."
    )

def _ai_try_google(prompt, preferred_model: str | None = None):
    import time
    if not (genai and _google_api_key()):
        raise RuntimeError('Google AI not configured')
    genai.configure(api_key=_google_api_key())
    # Choose model from env, with safe fallbacks
    preferred = preferred_model or _google_model_name()
    # Add models/ prefix if not present and use current valid model names
    def ensure_models_prefix(name):
        if name and not name.startswith('models/'):
            return f'models/{name}'
        return name

    # Prefer the configured model first, then the supported Gemini models we already know about.
    model_names = [m for m in [
        ensure_models_prefix(preferred),
        *_get_available_gemini_models(),
    ] if m]
    
    # Remove duplicates while preserving order
    seen = set()
    unique_models = []
    for m in model_names:
        if m not in seen:
            seen.add(m)
            unique_models.append(m)
    model_names = unique_models
    
    last_err = None
    for name in model_names:
        try:
            model = genai.GenerativeModel(name)
            # Ask for strict JSON with optimized settings
            gen_cfg = None
            try:
                gen_cfg = genai.GenerationConfig(
                    response_mime_type='application/json',
                    temperature=0.3,  # Lower temperature for more consistent JSON
                    max_output_tokens=4096,
                )
            except Exception:
                # Fallback without response_mime_type for older SDK versions
                try:
                    gen_cfg = genai.GenerationConfig(
                        temperature=0.3,
                        max_output_tokens=4096,
                    )
                except Exception:
                    gen_cfg = None
            
            # Enhance prompt to ensure JSON output
            enhanced_prompt = f"""IMPORTANT: You must respond with ONLY valid JSON. No markdown, no explanation, no code fences.

{prompt}

Remember: Output ONLY the JSON array or object. Do not wrap in markdown code blocks."""

            # Generate content with retry for rate limits
            max_retries = 2
            for attempt in range(max_retries + 1):
                try:
                    if gen_cfg:
                        resp = model.generate_content(enhanced_prompt, generation_config=gen_cfg)
                    else:
                        resp = model.generate_content(enhanced_prompt)
                    text = getattr(resp, 'text', None)
                    if text:
                        return text, name
                    # Fallback: try to reconstruct from candidates
                    try:
                        cands = getattr(resp, 'candidates', []) or []
                        for c in cands:
                            parts = c.get('content', {}).get('parts', []) if isinstance(c, dict) else getattr(c, 'content', {}).parts  # type: ignore
                            if parts:
                                first = parts[0]
                                t = first.get('text') if isinstance(first, dict) else getattr(first, 'text', '')
                                if t:
                                    return t, name
                    except Exception:
                        pass
                    break  # Got response but no text, try next model
                except Exception as e:
                    err_str = str(e).lower()
                    # Check for rate limit (429) or quota errors
                    if '429' in err_str or 'quota' in err_str or 'rate' in err_str:
                        if attempt < max_retries:
                            wait_time = (attempt + 1) * 3  # 3s, 6s
                            time.sleep(wait_time)
                            continue
                    last_err = e
                    break  # Non-rate-limit error, try next model
        except Exception as e:
            last_err = e
            continue
    # As a final fallback, list available models and pick one that supports generateContent
    try:
        models = list(getattr(genai, 'list_models')())
        # Filter models that support generateContent
        def supports_generate(m):
            methods = getattr(m, 'supported_generation_methods', None)
            if methods is None:
                methods = getattr(m, 'generation_methods', None)
            return methods and ('generateContent' in methods or 'generateText' in methods)
        candidates = [m for m in models if supports_generate(m)]
        # Prefer a current flash model, then any current Gemini model, then first available
        pick = None
        for m in candidates:
            if ('2.5' in m.name or '2.0' in m.name) and 'flash' in m.name:
                pick = m
                break
        if not pick:
            for m in candidates:
                if '2.5' in m.name or '2.0' in m.name:
                    pick = m
                    break
        if not pick and candidates:
            pick = candidates[0]
        if pick:
            try:
                model = genai.GenerativeModel(pick.name)
                gen_cfg = None
                try:
                    gen_cfg = genai.GenerationConfig(response_mime_type='application/json')
                except Exception:
                    gen_cfg = None
                if gen_cfg:
                    resp = model.generate_content(prompt, generation_config=gen_cfg)
                else:
                    resp = model.generate_content(prompt)
                text = getattr(resp, 'text', None)
                if text:
                    return text, pick.name
            except Exception as e:
                last_err = f"{last_err} | list_models retry: {e}"
    except Exception as e:
        last_err = f"{last_err} | list_models failed: {e}"
    raise RuntimeError(f"google provider failed: {last_err}")

def _ai_try_openai(prompt, model_override: str | None = None) -> str:
    if not (_openai_available and OPENAI_API_KEY):
        raise RuntimeError('OpenAI not configured')
    client = OpenAI(api_key=OPENAI_API_KEY)  # type: ignore
    # Use chat.completions for simple JSON return
    model_name = model_override or 'gpt-4o-mini'
    try:
        resp = client.chat.completions.create(
            model=model_name,
            response_format={'type': 'json_object'},
            messages=[
                {'role': 'system', 'content': 'Respond ONLY with JSON per the user prompt.'},
                {'role': 'user', 'content': prompt},
            ],
            temperature=0.2,
        )
        return resp.choices[0].message.content or ''
    except Exception:
        # Fallback retry with default model
        resp = client.chat.completions.create(
            model='gpt-4o-mini',
            response_format={'type': 'json_object'},
            messages=[
                {'role': 'system', 'content': 'Respond ONLY with JSON per the user prompt.'},
                {'role': 'user', 'content': prompt},
            ],
            temperature=0.2,
        )
        return resp.choices[0].message.content or ''

def _ai_try_anthropic(prompt, model_override: str | None = None) -> str:
    if not (_anthropic_available and ANTHROPIC_API_KEY):
        raise RuntimeError('Anthropic not configured')
    client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)  # type: ignore
    model_name = model_override or 'claude-3-5-haiku-20241022'
    msg = client.messages.create(
        model=model_name,
        system='Respond ONLY with JSON. No prose.',
        max_tokens=4000,
        temperature=0.2,
        format='json',
        messages=[{'role': 'user', 'content': prompt}],
    )
    try:
        # message.content is a list of blocks; take first text block
        for blk in msg.content:
            if getattr(blk, 'type', '') == 'text':
                return blk.text
    except Exception:
        pass
    # Best effort stringification
    return str(getattr(msg, 'content', ''))

@app.route('/ai_edit_notes', methods=['POST'])
def ai_edit_notes():
    """Receives current topics and an instruction; returns fully-edited topics.

    Contract: The AI may add, remove, modify, or reorder topics. Expected JSON shape:
    [
      {
        "title": "...",
        "content": ["bullet 1", "bullet 2", ...],
        "images": [{"url": "...", "label": "..."}],
        "subtopics": [{"title": "...", "content": [..]}]
      }, ...
    ]
    The AI may also return {"topics": [...]} wrapper; we normalize it.
    """
    data = request.get_json()
    topics = data.get('topics', [])
    instruction = data.get('instruction', '')
    provider = (data.get('provider') or 'auto').lower()
    # Optional AI controls
    ai_opts = {
        'style': data.get('style'),
        'tone': data.get('tone'),
        'max_length': data.get('max_length'),
        'language': data.get('language'),
    }
    model_override = (data.get('model') or '').strip() or None
    # If topics not provided but content_id present, load current topics from session/backup
    content_id_for_load = (data.get('content_id') or '').strip()
    if (not topics) and content_id_for_load:
        try:
            cs = session.get('content_storage', {})
            loaded = cs.get(content_id_for_load)
            if not loaded:
                loaded = _load_content_backup(content_id_for_load)
            if isinstance(loaded, list) and loaded:
                topics = loaded
        except Exception:
            logger.warning('ai_edit_notes: failed to load topics from session/backup for content_id=%s', content_id_for_load)
    if not topics or not instruction:
        return jsonify({'error': 'Missing topics or instruction.'}), 400
    # Prepare prompt for AI with explicit schema and permission for full edits
    prompt = _build_ai_prompt(instruction, topics, ai_opts)
    try:
        # Provider selection
        raw_text = ''
        provider_used = None
        used_model = None
        errors = []
        if provider == 'google':
            try:
                raw_text, used_model = _ai_try_google(prompt, preferred_model=model_override)
                provider_used = 'google'
            except Exception as e:
                errors.append(f'google: {e}')
        elif provider == 'openai':
            try:
                raw_text = _ai_try_openai(prompt, model_override=model_override)
                provider_used = 'openai'
                used_model = model_override or 'gpt-4o-mini'
            except Exception as e:
                errors.append(f'openai: {e}')
        elif provider == 'anthropic':
            try:
                raw_text = _ai_try_anthropic(prompt, model_override=model_override)
                provider_used = 'anthropic'
                used_model = model_override or 'claude-3-5-haiku-20241022'
            except Exception as e:
                errors.append(f'anthropic: {e}')
        else:
            # auto fallback order: Google -> OpenAI -> Anthropic
            try:
                raw_text, used_model = _ai_try_google(prompt, preferred_model=model_override)
                provider_used = 'google'
            except Exception as e:
                errors.append(f'google: {e}')
            if not raw_text:
                try:
                    raw_text = _ai_try_openai(prompt, model_override=model_override)
                    provider_used = 'openai'
                    used_model = model_override or 'gpt-4o-mini'
                except Exception as e:
                    errors.append(f'openai: {e}')
            if not raw_text:
                try:
                    raw_text = _ai_try_anthropic(prompt, model_override=model_override)
                    provider_used = 'anthropic'
                    used_model = model_override or 'claude-3-5-haiku-20241022'
                except Exception as e:
                    errors.append(f'anthropic: {e}')
        if not raw_text:
            hints = []
            if provider in ('auto','google') and not (genai and _google_api_key()):
                hints.append('Google: missing SDK or GOOGLE_API_KEY')
            if provider in ('auto','openai') and not (_openai_available and OPENAI_API_KEY):
                hints.append('OpenAI: SDK missing or OPENAI_API_KEY not set')
            if provider in ('auto','anthropic') and not (_anthropic_available and ANTHROPIC_API_KEY):
                hints.append('Anthropic: SDK missing or ANTHROPIC_API_KEY not set')
            # Log detailed provider errors for debugging
            try:
                logger.warning('ai_edit_notes: All AI providers failed; details=%s hints=%s', errors, hints)
            except Exception:
                pass
            return jsonify({
                'error': 'All AI providers failed',
                'details': errors,
                'hints': hints,
                'note': 'Create a .env next to app.py with GOOGLE_API_KEY=..., and optionally OPENAI_API_KEY/ANTHROPIC_API_KEY.'
            }), 502

        # Try to extract JSON from response
        ai_result = _parse_ai_json(raw_text)
        if ai_result is None:
            sample = (raw_text or '')[:4000]
            return jsonify({'error': 'AI did not return valid JSON.', 'sample': sample}), 502

        # Normalize to list of topics
        if isinstance(ai_result, dict) and 'topics' in ai_result:
            ai_topics = ai_result.get('topics', [])
        else:
            ai_topics = ai_result

        if not isinstance(ai_topics, list):
            return jsonify({'error': 'AI result is not a list of topics.'}), 502

        # Normalize topic fields to expected shapes
        normalized = []
        for t in ai_topics:
            if not isinstance(t, dict):
                continue
            title = t.get('title') or ''
            content = t.get('content', [])
            if isinstance(content, str):
                content = [line for line in content.split('\n') if line.strip()]
            elif isinstance(content, list):
                content = [str(x) for x in content]
            else:
                content = []
            # Normalize images to list of {url,label}
            images_in = t.get('images', [])
            images = []
            def _norm_img(img):
                if isinstance(img, dict):
                    url = img.get('url') or img.get('src') or img.get('href') or img.get('image_url') or img.get('link') or ''
                    label = img.get('label') or img.get('alt') or img.get('title') or ''
                    url = str(url).strip()
                    if url:
                        return {'url': url, 'label': label}
                elif isinstance(img, str):
                    s = img.strip()
                    if s:
                        return {'url': s, 'label': ''}
                return None
            if isinstance(images_in, list):
                for it in images_in:
                    ni = _norm_img(it)
                    if ni:
                        images.append(ni)
            else:
                ni = _norm_img(images_in) if images_in else None
                if ni:
                    images = [ni]
            subtopics = t.get('subtopics', [])
            if isinstance(subtopics, list):
                norm_sub = []
                for s in subtopics:
                    if isinstance(s, dict):
                        stitle = s.get('title') or ''
                        scontent = s.get('content', [])
                        if isinstance(scontent, str):
                            scontent = [line for line in scontent.split('\n') if line.strip()]
                        elif isinstance(scontent, list):
                            scontent = [str(x) for x in scontent]
                        else:
                            scontent = []
                        norm_sub.append({'title': stitle, 'content': scontent})
                subtopics = norm_sub
            else:
                subtopics = []
            normalized.append({'title': title, 'content': content, 'images': images, 'subtopics': subtopics})

        # Post-normalize to paragraphs and deduplicate sentences
        try:
            normalized = _normalize_topics_to_paragraphs(normalized)
        except Exception:
            pass

        # Hard enforce instruction-based word cap (e.g., "500 words") on final output.
        requested_words = _extract_word_limit_from_instruction(instruction)
        if isinstance(requested_words, int) and requested_words > 0:
            normalized = _enforce_topics_word_limit(normalized, requested_words)
            try:
                final_words = _topics_total_word_count(normalized)
                logger.info('AI word cap applied: requested=%s final=%s', requested_words, final_words)
            except Exception:
                pass

        # If a content_id is provided, also persist the AI-edited content
        content_id = (data.get('content_id') or '').strip()
        persisted = False
        if content_id:
            try:
                content_storage = session.get('content_storage', {})
                content_storage[content_id] = normalized
                session['content_storage'] = content_storage
                persisted = True
                logger.info(f"AI Assistant updated content for {content_id} ({len(normalized)} topics)")
                _save_content_backup(content_id, normalized)
            except Exception:
                logger.exception('Failed to persist AI edits to session')
        return jsonify({'success': True, 'ai_result': normalized, 'persisted': persisted, 'content_id': content_id or None, 'provider_used': provider_used, 'used_model': used_model})
    except Exception as e:
        logger.error(f"AI error: {e}")
        return jsonify({'error': str(e)}), 500

@app.route('/ai_edit_titles', methods=['POST'])
def ai_edit_titles():
    """Receives current titles and an instruction; returns edited/reordered titles only.

    Contract: expects JSON { "titles": ["...", "..."], "instruction": "...", "provider": "auto|google|openai|anthropic" }
    Returns: { success, titles: ["..."], provider_used, used_model }
    """
    data = request.get_json() or {}
    titles = data.get('titles') or []
    instruction = (data.get('instruction') or '').strip()
    provider = (data.get('provider') or 'auto').lower()
    if not isinstance(titles, list) or not instruction:
        return jsonify({'error': 'Missing titles or instruction.'}), 400

    # Build a concise prompt focused on titles only
    def _build_titles_prompt(instr, title_list):
        sample = '\n'.join(f"- {t}" for t in title_list[:25])
        return (
            "You are an assistant that edits only the list of section titles. "
            "You may reword, add, remove, and reorder titles to improve clarity and flow.\n"
            f"User instruction: {instr}\n\n"
            "Current titles (first 25 shown):\n" + sample + "\n\n"
            "Return ONLY JSON. Preferred format is a JSON array of strings.\n"
            "Examples: [\"Intro\", \"Key Concepts\", \"Summary\"]\n"
            "If you must return an object, use {\"titles\": [..]} with the same strings.\n"
        )

    prompt = _build_titles_prompt(instruction, titles)
    try:
        raw_text = ''
        provider_used = None
        used_model = None
        errors = []
        if provider == 'google':
            try:
                raw_text, used_model = _ai_try_google(prompt)
                provider_used = 'google'
            except Exception as e:
                errors.append(f'google: {e}')
        elif provider == 'openai':
            try:
                raw_text = _ai_try_openai(prompt)
                provider_used = 'openai'
                used_model = 'gpt-4o-mini'
            except Exception as e:
                errors.append(f'openai: {e}')
        elif provider == 'anthropic':
            try:
                raw_text = _ai_try_anthropic(prompt)
                provider_used = 'anthropic'
                used_model = 'claude-3-5-haiku-20241022'
            except Exception as e:
                errors.append(f'anthropic: {e}')
        else:
            try:
                raw_text, used_model = _ai_try_google(prompt)
                provider_used = 'google'
            except Exception as e:
                errors.append(f'google: {e}')
            if not raw_text:
                try:
                    raw_text = _ai_try_openai(prompt)
                    provider_used = 'openai'
                    used_model = 'gpt-4o-mini'
                except Exception as e:
                    errors.append(f'openai: {e}')
            if not raw_text:
                try:
                    raw_text = _ai_try_anthropic(prompt)
                    provider_used = 'anthropic'
                    used_model = 'claude-3-5-haiku-20241022'
                except Exception as e:
                    errors.append(f'anthropic: {e}')
        if not raw_text:
            hints = []
            if provider in ('auto','google') and not (genai and _google_api_key()):
                hints.append('Google: missing SDK or GOOGLE_API_KEY')
            if provider in ('auto','openai') and not (_openai_available and OPENAI_API_KEY):
                hints.append('OpenAI: SDK missing or OPENAI_API_KEY not set')
            if provider in ('auto','anthropic') and not (_anthropic_available and ANTHROPIC_API_KEY):
                hints.append('Anthropic: SDK missing or ANTHROPIC_API_KEY not set')
            return jsonify({
                'error': 'All AI providers failed',
                'details': errors,
                'hints': hints,
                'note': 'Create a .env next to app.py with GOOGLE_API_KEY=..., and optionally OPENAI_API_KEY/ANTHROPIC_API_KEY.'
            }), 502

        parsed = _parse_ai_json(raw_text)
        if parsed is None:
            sample = (raw_text or '')[:2000]
            return jsonify({'error': 'AI did not return valid JSON.', 'sample': sample}), 502

        # Normalize to list of strings
        result_titles = []
        if isinstance(parsed, dict) and 'titles' in parsed:
            arr = parsed.get('titles')
            if isinstance(arr, list):
                result_titles = [str(x).strip() for x in arr if str(x).strip()]
        elif isinstance(parsed, list):
            # Could be list of strings or list of topic-like dicts
            if all(isinstance(x, str) for x in parsed):
                result_titles = [x.strip() for x in parsed if x and x.strip()]
            else:
                # extract title fields from objects
                for x in parsed:
                    if isinstance(x, dict):
                        t = (x.get('title') or '').strip()
                        if t:
                            result_titles.append(t)
        else:
            return jsonify({'error': 'AI result is not a titles list.'}), 502

        # If a content_id is provided, persist filtered/reordered content so Review reflects changes
        content_id = (data.get('content_id') or '').strip()
        persisted = False
        if content_id:
            try:
                content_storage = session.get('content_storage', {})
                full_content = content_storage.get(content_id) or []
                # Normalize titles and fuzzy-match AI titles to existing topics to preserve intended order
                import re, difflib
                def norm_title(s: str) -> str:
                    s = (s or '').lower().strip()
                    # remove our inline formatting markers and punctuation
                    s = re.sub(r"\[size=\d{1,2}\](.*?)\[/size\]", r"\1", s)
                    s = re.sub(r"\*\*(.*?)\*\*", r"\1", s)
                    s = re.sub(r"(?<!\*)\*(?!\*)(.*?)(?<!\*)\*(?!\*)", r"\1", s)
                    s = re.sub(r"__(.*?)__", r"\1", s)
                    s = re.sub(r"==(.+?)==", r"\1", s)
                    s = re.sub(r"\[hl=[^\]]+\](.*?)\[/hl\]", r"\1", s)
                    s = re.sub(r"[^a-z0-9\s]", " ", s)
                    s = re.sub(r"\s+", " ", s)
                    return s.strip()

                # Build candidate list with normalized titles
                candidates = []  # list of (index, original_title, norm)
                for idx, topic in enumerate(full_content):
                    ot = (topic.get('title') or '').strip()
                    if not ot:
                        continue
                    candidates.append((idx, ot, norm_title(ot)))

                used = set()
                filtered = []
                for t in result_titles:
                    nt = norm_title(t)
                    # 1) exact norm match among unused
                    exact = next((idx for idx, ot, no in candidates if no == nt and idx not in used), None)
                    pick = exact
                    # 2) fallback: difflib best ratio
                    if pick is None:
                        best = (-1.0, None)
                        for idx, ot, no in candidates:
                            if idx in used:
                                continue
                            ratio = difflib.SequenceMatcher(None, nt, no).ratio()
                            if ratio > best[0]:
                                best = (ratio, idx)
                        if best[0] >= 0.55:  # reasonable similarity threshold
                            pick = best[1]
                    if pick is not None:
                        used.add(pick)
                        filtered.append(full_content[pick])
                # If nothing matched but titles exist, keep original to avoid empty review
                if not filtered and result_titles:
                    filtered = full_content
                content_storage[content_id] = filtered
                session['content_storage'] = content_storage
                persisted = True
                logger.info(f"AI titles updated content for {content_id} ({len(filtered)} topics)")
                _save_content_backup(content_id, filtered)
            except Exception:
                logger.exception('Failed to persist AI titles to session')
        return jsonify({'success': True, 'titles': result_titles, 'persisted': persisted, 'content_id': content_id or None, 'provider_used': provider_used, 'used_model': used_model})
    except Exception as e:
        logger.error(f"AI titles error: {e}")
        return jsonify({'error': str(e)}), 500

# ----------------- Custom Flowables ----------------- #
class BoxedTitle(Flowable):
    """Draw a colored banner box with the section title inside."""
    def __init__(self, text, width, height=0.4*inch, bgcolor=colors.HexColor("#0d6efd"), textColor=colors.white, padding=6):
        super().__init__()
        self.text = text
        self.width = width
        self.height = height
        self.bgcolor = bgcolor
        self.textColor = textColor
        self.padding = padding
        self.style = ParagraphStyle('boxed', fontSize=14, leftIndent=0, textColor=self.textColor, fontName='Helvetica-Bold')

    def wrap(self, availWidth, availHeight):
        return (self.width, self.height + self.padding/2)

    def draw(self):
        c = self.canv
        c.saveState()
        # Add a bookmark and outline entry for this section to enable navigation/TOC in PDF viewers
        try:
            key = _re.sub(r"[^A-Za-z0-9]+", "-", self.text).strip('-') or f"sec-{int(datetime.now().timestamp())}"
            c.bookmarkPage(key)
            c.addOutlineEntry(self.text, key, level=0, closed=None)
        except Exception:
            pass
        
        # Create professional black frost gradient matching website
        # Using advanced gradient with smooth color transition
        gradient_steps = 50  # More steps for smoother gradient
        corner_radius = 8
        
        # Gradient from pure black #000000 to elegant gray #434343
        for i in range(gradient_steps):
            ratio = i / (gradient_steps - 1)
            # Smooth interpolation: black (0,0,0) -> #434343 (67,67,67)
            gray_value = ratio * 67 / 255.0
            c.setFillColorRGB(gray_value, gray_value, gray_value)
            
            # Calculate position for gradient slice
            step_height = self.height / gradient_steps
            y_pos = i * step_height
            
            # Draw slices with minimal overlap for seamless gradient
            overlap = 0.3
            if i == 0:
                # Bottom with rounded corners
                c.roundRect(0, y_pos, self.width, step_height + overlap, corner_radius, fill=1, stroke=0)
            elif i == gradient_steps - 1:
                # Top with rounded corners
                c.roundRect(0, y_pos - overlap, self.width, step_height + overlap, corner_radius, fill=1, stroke=0)
            else:
                # Middle slices - rectangles for smooth blending
                c.rect(0, y_pos - overlap, self.width, step_height + overlap * 2, fill=1, stroke=0)
        
        # Add professional shadow effect at bottom edge
        shadow_height = 2
        c.setFillColorRGB(0, 0, 0, alpha=0.2)
        c.rect(0, 0, self.width, shadow_height, fill=1, stroke=0)
        
        # Draw crisp white text centered vertically
        c.setFillColor(self.textColor)
        c.setFont("Helvetica-Bold", 16)  # Slightly larger for better readability
        text_x = 18
        text_y = self.height/2 - 6.5
        c.drawString(text_x, text_y, self.text)
        c.restoreState()

class Divider(Flowable):
    """A decorative divider line with a short gradient-style effect."""
    def __init__(self, width, height=6, color1=colors.HexColor("#16a085"), color2=colors.HexColor("#2ecc71")):
        super().__init__()
        self.width = width
        self.height = height
        self.color1 = color1
        self.color2 = color2

    def wrap(self, availWidth, availHeight):
        return (self.width, self.height)

    def draw(self):
        c = self.canv
        c.saveState()
        seg = self.width / 3.0
        c.setFillColor(self.color1)
        c.rect(0, 0, seg*2, self.height/2, stroke=0, fill=1)
        c.setFillColor(self.color2)
        c.rect(seg*2, 0, seg, self.height/2, stroke=0, fill=1)
        c.restoreState()

class TOCEntry(Flowable):
    """A single Table-of-Contents entry that links to a section anchor."""
    def __init__(self, text: str, dest_key: str, width: float, style: ParagraphStyle | None = None):
        super().__init__()
        self.text = str(text)
        self.dest_key = dest_key
        self.width = width
        self.style = style or ParagraphStyle('toc', fontSize=11, textColor=colors.black)
        self.height = 14

    def wrap(self, availWidth, availHeight):
        return (self.width, self.height)

    def draw(self):
        c = self.canv
        c.saveState()
        c.setFont(self.style.fontName or 'Helvetica', self.style.fontSize or 11)
        c.setFillColor(self.style.textColor or colors.black)
        # text
        c.drawString(0, 0, self.text)
        # clickable area
        try:
            c.linkRect('', self.dest_key, (0, -2, self.width, self.height), relative=1, thickness=0, color=None)
        except Exception:
            pass
        c.restoreState()

# ----------------- PDF helpers ----------------- #
def add_header_footer(canvas, doc):
    """Header and footer on every page."""
    canvas.saveState()
    width, height = letter
    header_text = "Notexia - Smart Study Notes with AI"
    canvas.setFont('Helvetica-Bold', 10)
    canvas.setFillColor(colors.black)
    canvas.drawString(0.75 * inch, height - 0.55 * inch, header_text)
    page_num_text = f"Page {canvas.getPageNumber()}"
    canvas.setFont('Helvetica', 9)
    canvas.setFillColor(colors.grey)
    canvas.drawRightString(width - 0.75 * inch, height - 0.55 * inch, page_num_text)
    footer_text = "Made with Notexia - Smart Study Notes with AI"
    canvas.setFont('Helvetica-Oblique', 9)
    canvas.setFillColor(colors.grey)
    canvas.drawCentredString(width / 2.0, 0.45 * inch, footer_text)
    canvas.restoreState()

def _rl_escape_text(s: str) -> str:
    """Escape text to be safe inside ReportLab Paragraph, preserving our tags to be added later."""
    return _html.escape(str(s), quote=False)

def _rl_sanitize(s: str) -> str:
    """Strip characters that ReportLab may choke on (control chars, unsupported unicode).
    Keeps basic punctuation and BMP range; replaces other codepoints with '?' to avoid crashes.
    """
    if s is None:
        return ''
    try:
        # Remove control characters except tab/newline
        import re
        s = str(s)
        s = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", s)
        # Replace non-BMP characters (surrogates) with '?'
        s = ''.join(ch if ord(ch) <= 0xFFFF else '?' for ch in s)
        return s
    except Exception:
        return str(s)

def _to_rl_markup(s: str) -> str:
    """Convert lightweight formatting markers to ReportLab Paragraph mini-HTML.

    Supported:
    - **bold** -> <b>bold</b>
    - *italic* -> <i>italic</i>
    - __underline__ -> <u>underline</u>
    - ==highlight== -> <font backColor="yellow">highlight</font>
    - [hl=color]text[/hl] -> <font backColor="color">text</font>
    - [size=14]text[/size] -> <font size="14">text</font>
    - \n (newlines) -> <br/>
    """
    if not s:
        return ''
    s = _rl_sanitize(s)
    # Preserve newlines by converting to <br/> before escaping
    s = s.replace('\n', '<br/>')
    t = _rl_escape_text(s)
    # Size first to avoid interfering inside
    t = _re.sub(r"\[size=(\d{1,2})\](.+?)\[/size\]", lambda m: f"<font size=\"{m.group(1)}\">{m.group(2)}</font>", t)
    # Bold
    t = _re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", t)
    # Italic (single * not adjacent to another *)
    t = _re.sub(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)", r"<i>\1</i>", t)
    # Underline using __text__
    t = _re.sub(r"__(.+?)__", r"<u>\1</u>", t)
    # Highlight
    t = _re.sub(r"==(.+?)==", r"<font backColor=\"yellow\">\1</font>", t)
    # Highlight with color: [hl=color]text[/hl]
    def _hl_color(m):
        color = m.group(1).lower()
        text = m.group(2)
        # Basic whitelist of color names supported by ReportLab (maps to toColor)
        allowed = {
            'yellow': 'yellow', 'green': 'lightgreen', 'blue': '#b3d4fc', 'pink': '#ffd1dc',
            'cyan': '#c8f7ff', 'orange': '#ffe0b2'
        }
        back = allowed.get(color, 'yellow')
        return f"<font backColor=\"{back}\">{text}</font>"
    t = _re.sub(r"\[hl=([a-zA-Z#0-9]+)\](.+?)\[/hl\]", _hl_color, t)
    return t

def _download_image_if_needed(img_ref, dest_folder):
    """If img_ref is a URL, download and save; return local path. If it's a local path, return as-is."""
    if isinstance(img_ref, str) and img_ref.startswith('data:'):
        # Handle data URL (e.g., data:image/png;base64,XXXX)
        try:
            header, b64data = img_ref.split(',', 1)
            # determine extension
            ext = 'png'
            if 'image/jpeg' in header: ext = 'jpg'
            elif 'image/jpg' in header: ext = 'jpg'
            elif 'image/gif' in header: ext = 'gif'
            elif 'image/webp' in header: ext = 'webp'
            elif 'image/png' in header: ext = 'png'
            # decode base64
            import base64
            binary = base64.b64decode(b64data)
            filename = secure_filename(f"img_{int(datetime.now().timestamp()*1000)}.{ext}")
            path = os.path.join(dest_folder, filename)
            with open(path, 'wb') as f:
                f.write(binary)
            logger.info(f"Saved image from data URL to {path}")
            return path
        except Exception as e:
            logger.error(f"Failed to decode data URL image: {e}")
            return None
    if isinstance(img_ref, str) and (img_ref.startswith("http") or img_ref.startswith("//")):
        # Normalize protocol-relative URLs
        if img_ref.startswith("//"):
            img_ref = "https:" + img_ref
        headers = _build_image_headers(img_ref)
        try:
            resp = requests.get(img_ref, timeout=12, headers=headers, stream=True)
            resp.raise_for_status()
            # Try to infer extension from Content-Type
            ctype = resp.headers.get('Content-Type', '').lower()
            ext = None
            if 'png' in ctype:
                ext = 'png'
            elif 'jpeg' in ctype or 'jpg' in ctype:
                ext = 'jpg'
            elif 'gif' in ctype:
                ext = 'gif'
            elif 'webp' in ctype:
                ext = 'webp'
            elif 'svg' in ctype:
                ext = 'svg'
            # Read a bit of the content to help detect type if needed
            content = resp.content
            if not ext:
                try:
                    import imghdr
                    kind = imghdr.what(None, h=content)
                    if kind:
                        ext = 'jpg' if kind == 'jpeg' else kind
                except Exception:
                    ext = None

            # As a stronger fallback, try PIL to detect formats not covered by imghdr (e.g., webp)
            if not ext:
                try:
                    from PIL import Image as PILImage
                    from io import BytesIO
                    im = PILImage.open(BytesIO(content))
                    fmt = (im.format or '').lower()
                    if fmt:
                        ext = 'jpg' if fmt == 'jpeg' else fmt
                except Exception:
                    pass

            # Detect inline SVG by content if headers/sniffing fail
            if not ext and content[:200].lstrip().startswith(b'<'):
                # naive check for svg tag
                try:
                    head = content[:4096].decode('utf-8', errors='ignore').lower()
                    if '<svg' in head:
                        ext = 'svg'
                except Exception:
                    pass

            if not ext:
                ext = 'jpg'  # fallback

            # Transcode problematic formats to PNG for downstream (webp/svg)
            try:
                from io import BytesIO
                if ext == 'webp':
                    from PIL import Image as PILImage
                    im = PILImage.open(BytesIO(content))
                    if im.mode in ('RGBA', 'LA'):
                        bg = PILImage.new('RGBA', im.size, (255, 255, 255, 255))
                        bg.alpha_composite(im)
                        im = bg.convert('RGB')
                    else:
                        im = im.convert('RGB')
                    bio = BytesIO()
                    im.save(bio, format='PNG')
                    content = bio.getvalue()
                    ext = 'png'
                elif ext == 'svg':
                    try:
                        import cairosvg  # type: ignore
                        content = cairosvg.svg2png(bytestring=content)
                        ext = 'png'
                    except Exception:
                        pass
            except Exception:
                pass

            filename = secure_filename(f"img_{int(datetime.now().timestamp()*1000)}.{ext}")
            path = os.path.join(dest_folder, filename)
            with open(path, 'wb') as f:
                f.write(content)
            logger.info(f"Downloaded image to {path} from {img_ref}")
            return path
        except Exception as e:
            logger.error(f"Image download failed for {img_ref}: {e}")
            return None
    else:
        # Handle local images (passed as just the filename)
        if img_ref:
            path = os.path.join(dest_folder, os.path.basename(img_ref)) # basename is for safety
            if os.path.exists(path):
                logger.info(f"Using local image for PDF: {path}")
                return path
        
        logger.error(f"Local image for PDF not found: {img_ref}")
        return None

def _make_centered_image_flowable(img_path, max_w=4*inch, max_h=3*inch, caption=None):
    """Return a KeepTogether(Image, caption) flowable sequence for centered image + caption."""
    try:
        if not img_path or not os.path.exists(img_path):
            logger.error(f"Image path invalid or not found: {img_path}")
            return None

        # --- Process image to add a white background if it's transparent ---
        processed_path = img_path
        try:
            pil_img = PILImage.open(img_path)
            if pil_img.mode in ('RGBA', 'LA') or (pil_img.mode == 'P' and 'transparency' in pil_img.info):
                bg = PILImage.new("RGB", pil_img.size, (255, 255, 255))
                bg.paste(pil_img, (0, 0), pil_img.convert('RGBA'))
                
                # Save to a new path to avoid overwriting original
                name, ext = os.path.splitext(os.path.basename(img_path))
                new_filename = f"{name}_processed.png"
                processed_path = os.path.join(os.path.dirname(img_path), new_filename)
                bg.save(processed_path, format='PNG')
                logger.info(f"Processed transparent image and saved to {processed_path}")
        except Exception as e:
            logger.error(f"Could not process image {img_path} for transparency: {e}")
            # Continue with the original image if processing fails
            processed_path = img_path
        # --- End of image processing ---

        img = Image(processed_path)
        img._restrictSize(max_w, max_h)
        elems = [Spacer(1, 0.05*inch), img]
        if caption:
            cap_style = ParagraphStyle('cap', fontSize=10, textColor=colors.HexColor("#555555"), alignment=1, italic=True)
            elems.append(Spacer(1, 0.05*inch))
            elems.append(Paragraph(caption, cap_style))
        return KeepTogether(elems)
    except Exception as e:
        logger.error(f"Error creating image flowable for {img_path}: {e}")
        return None

# ----------------- Minimal PDF fallback ----------------- #
def _generate_pdf_minimal(content_hierarchy):
    """Generate a very simple PDF without custom flowables or images as a fallback."""
    try:
        timestamp = datetime.now().strftime('%Y%m%d%H%M%S')
        output_filename = f"Lecture_Notes_{timestamp}_basic.pdf"
        output_path = os.path.join(app.config.get('OUTPUT_FOLDER', '.'), output_filename)
        doc = SimpleDocTemplate(output_path, pagesize=letter, rightMargin=36, leftMargin=36, topMargin=48, bottomMargin=48)
        styles = getSampleStyleSheet()
        story = [Paragraph(_rl_sanitize("Lecture Notes"), styles['Title']), Spacer(1, 0.2*inch)]
        content = content_hierarchy or []
        try:
            from config import Config as _CFG
        except Exception:
            class _CFG:
                PDF_CONTENT_AS_PARAGRAPHS = True
        for t in content:
            title = str(t.get('title', 'Untitled'))
            story.append(Paragraph(_html.escape(_rl_sanitize(title)), styles['Heading1']))
            lines = (t.get('content', []) or [])
            if getattr(_CFG, 'PDF_CONTENT_AS_PARAGRAPHS', False):
                for line in lines:
                    story.append(Paragraph(_html.escape(_rl_sanitize(str(line))), styles['Normal']))
                    story.append(Spacer(1, 0.04*inch))
                story.append(Spacer(1, 0.08*inch))
            else:
                bullets = []
                for line in lines:
                    bullets.append(ListItem(Paragraph(_html.escape(_rl_sanitize(str(line))), styles['Normal'])))
                if bullets:
                    story.append(ListFlowable(bullets, bulletType='bullet', start='•', leftPadding=12))
                    story.append(Spacer(1, 0.08*inch))
            for sub in (t.get('subtopics', []) or []):
                st = str(sub.get('title', ''))
                if st:
                    story.append(Paragraph(_html.escape(_rl_sanitize(st)), styles['Heading2']))
                for line in (sub.get('content', []) or []):
                    story.append(Paragraph(_html.escape(_rl_sanitize(str(line))), styles['Normal']))
                story.append(Spacer(1, 0.06*inch))
        doc.build(story)
        return os.path.abspath(output_path)
    except Exception:
        logger.exception('Minimal PDF generation failed')
        return None

# ----------------- Main PDF generation (wrapper to stable implementation) ----------------- #
def generate_pdf(content_hierarchy):
    """Generate PDF based on selected theme; default to rich with fallback to minimal."""
    try:
        theme = (session.get('settings', {}) or {}).get('pdf_theme') or 'modern'
    except Exception:
        theme = 'modern'
    try:
        if theme == 'minimal':
            path = _generate_pdf_minimal(content_hierarchy)
        else:
            # modern/classic -> rich impl; classic may later change styles internally
            path = _generate_pdf_impl_good(content_hierarchy)
        if path and os.path.exists(path):
            return path
    except Exception:
        logger.exception('PDF generation failed for theme=%s; falling back to minimal', theme)
    return _generate_pdf_minimal(content_hierarchy)

# (Do NOT overwrite _generate_pdf_impl_good here; it was captured after the primary implementation earlier.)

def fetch_web_content(url):
    """Fetch content from a URL, handling both HTML and PDF."""
    try:
        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'}
        # Reduced timeout for faster response
        response = requests.get(url, timeout=8, headers=headers)
        response.raise_for_status()
        content_type = response.headers.get('Content-Type', '').lower()
        if 'application/pdf' in content_type:
            return 'pdf', response.content
        elif 'text/html' in content_type:
            return 'html', response.text
        else:
            logger.warning(f"Unsupported content type: {content_type}")
            return None, None
    except requests.RequestException as e:
        logger.error(f"Web fetch error for {url}: {e}")
        return None, None

def extract_content_from_pdf(pdf_bytes):
    """
    Extracts content from a PDF, identifying titles, text, and images,
    and correctly associating them based on their position on the page.
    """
    hierarchy = []
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        
        font_counts = {}
        for page in doc:
            for block in page.get_text("dict")["blocks"]:
                if "lines" in block:
                    for line in block["lines"]:
                        for span in line["spans"]:
                            size = round(span["size"])
                            font_counts[size] = font_counts.get(size, 0) + 1
        
        body_font_size = max(font_counts, key=font_counts.get) if font_counts else None
        
        current_topic = None

        for page_num, page in enumerate(doc):
            # Get all items on the page (text and images) and sort them by vertical position
            page_items = []
            
            # Add text blocks to items
            blocks = page.get_text("dict", flags=fitz.TEXTFLAGS_SEARCH)["blocks"]
            for block in blocks:
                if "lines" in block:
                    for line in block["lines"]:
                        if line["spans"]:
                            # Use the bounding box of the line for its position
                            r = fitz.Rect(line["bbox"])
                            span = line["spans"][0]
                            text = span["text"].strip()
                            if text:
                                page_items.append({'type': 'text', 'bbox': r, 'size': round(span["size"]), 'text': text})

            # Add images to items
            image_list = page.get_images(full=True)
            for img_index, img in enumerate(image_list):
                xref = img[0]
                # Get the bounding box for the image
                try:
                    bbox = page.get_image_bbox(img)
                    base_image = doc.extract_image(xref)
                    image_bytes = base_image["image"]
                    image_ext = base_image["ext"]
                    image_filename = f"img_{page_num}_{xref}.{image_ext}"
                    page_items.append({'type': 'image', 'bbox': bbox, 'filename': image_filename, 'bytes': image_bytes})
                except ValueError:
                    # This can happen for some image types (e.g., in-line images)
                    logger.warning(f"Could not get bbox for image {xref} on page {page_num}. Skipping.")
                    continue

            # Sort all items by their vertical position (y0)
            page_items.sort(key=lambda item: item['bbox'].y0)

            # Process sorted items
            for item in page_items:
                if item['type'] == 'text':
                    text = item['text']
                    # Heuristic for a title
                    if body_font_size and item['size'] > body_font_size and not text.isdigit() and len(text) > 2:
                        if current_topic:
                            hierarchy.append(current_topic)
                        current_topic = {'title': text, 'content': [], 'images': [], 'subtopics': []}
                    elif text:
                        if not current_topic:
                            current_topic = {'title': 'Document Content', 'content': [], 'images': [], 'subtopics': []}
                        current_topic['content'].append(text)
                
                elif item['type'] == 'image':
                    # --- Process image to add a white background if it's transparent ---
                    img_bytes = item['bytes']
                    processed_filename = item['filename']
                    try:
                        pil_img = PILImage.open(BytesIO(img_bytes))
                        # Check for transparency
                        if pil_img.mode in ('RGBA', 'LA') or (pil_img.mode == 'P' and 'transparency' in pil_img.info):
                            # Create a new image with a white background
                            background = PILImage.new('RGB', pil_img.size, (255, 255, 255))
                            # Paste the original image onto the white background, using the alpha channel as a mask
                            background.paste(pil_img, (0, 0), pil_img.convert('RGBA'))
                            
                            # Save the processed image to bytes in PNG format
                            output_bytes = BytesIO()
                            background.save(output_bytes, format='PNG')
                            img_bytes = output_bytes.getvalue()
                            
                            # Update filename to use .png extension
                            processed_filename = os.path.splitext(item['filename'])[0] + ".png"
                            logger.info(f"Processed transparent image, new filename: {processed_filename}")

                    except Exception as e:
                        logger.error(f"Could not process image {item['filename']} for transparency: {e}")
                    # --- End of image processing ---

                    # Save the (potentially processed) image
                    image_path = os.path.join(app.config['IMAGE_FOLDER'], processed_filename)
                    with open(image_path, "wb") as f:
                        f.write(img_bytes)
                    
                    # Add to the current topic's image list using the new filename
                    if current_topic:
                        current_topic['images'].append(processed_filename)

        if current_topic:
            hierarchy.append(current_topic)

    except Exception as e:
        logger.error(f"Error extracting content from PDF: {e}", exc_info=True)
        return []
        
    return hierarchy

def extract_diagrams_from_pdf(pdf_bytes):
    """
    Detect and extract diagrams, charts, and visual elements from PDF.
    Returns a list of extracted diagram images with metadata.
    """
    diagrams = []
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        try:
            max_pages = int(os.environ.get('PDF_DIAGRAM_MAX_PAGES', '8'))
        except Exception:
            max_pages = 8
        try:
            max_diagrams = int(os.environ.get('PDF_DIAGRAM_MAX_ITEMS', '24'))
        except Exception:
            max_diagrams = 24
        
        for page_num, page in enumerate(doc):
            if max_pages > 0 and page_num >= max_pages:
                break
            if max_diagrams > 0 and len(diagrams) >= max_diagrams:
                break
            # Get page dimensions
            page_width = page.rect.width
            page_height = page.rect.height
            
            # Extract images from the page
            image_list = page.get_images(full=True)
            
            for img_index, img in enumerate(image_list):
                try:
                    xref = img[0]
                    bbox = page.get_image_bbox(img)
                    base_image = doc.extract_image(xref)
                    image_bytes = base_image["image"]
                    image_ext = base_image["ext"]
                    
                    # Calculate image dimensions and position
                    img_width = bbox.width
                    img_height = bbox.height
                    img_area = img_width * img_height
                    page_area = page_width * page_height
                    
                    # Heuristics to identify diagrams (not just inline icons/logos)
                    is_diagram = False
                    diagram_type = "image"
                    
                    # 1. Size-based detection: diagrams typically take up significant space
                    if img_area > page_area * 0.05:  # At least 5% of page
                        is_diagram = True
                        if img_width > img_height * 1.5:
                            diagram_type = "chart/graph"
                        elif abs(img_width - img_height) < min(img_width, img_height) * 0.3:
                            diagram_type = "diagram/flowchart"
                    
                    # 2. Aspect ratio detection
                    aspect_ratio = img_width / img_height if img_height > 0 else 1
                    if 0.5 < aspect_ratio < 2.0 and img_area > page_area * 0.03:
                        is_diagram = True
                    
                    # 3. Position-based: centered images are more likely diagrams
                    center_x = bbox.x0 + img_width / 2
                    page_center_x = page_width / 2
                    if abs(center_x - page_center_x) < page_width * 0.15:  # Within 15% of center
                        is_diagram = True
                    
                    if is_diagram:
                        # Process image for better quality
                        pil_img = PILImage.open(BytesIO(image_bytes))
                        
                        # Add white background if transparent
                        if pil_img.mode in ('RGBA', 'LA') or (pil_img.mode == 'P' and 'transparency' in pil_img.info):
                            background = PILImage.new('RGB', pil_img.size, (255, 255, 255))
                            background.paste(pil_img, (0, 0), pil_img.convert('RGBA'))
                            pil_img = background
                        
                        # Save to bytes
                        output_bytes = BytesIO()
                        pil_img.save(output_bytes, format='PNG')
                        processed_bytes = output_bytes.getvalue()
                        
                        # Generate unique filename
                        diagram_filename = f"diagram_p{page_num + 1}_{img_index + 1}.png"
                        diagram_path = os.path.join(app.config['IMAGE_FOLDER'], diagram_filename)
                        
                        with open(diagram_path, "wb") as f:
                            f.write(processed_bytes)
                        
                        # Store diagram metadata
                        diagrams.append({
                            'filename': diagram_filename,
                            'page': page_num + 1,
                            'type': diagram_type,
                            'width': int(img_width),
                            'height': int(img_height),
                            'position': {
                                'x': int(bbox.x0),
                                'y': int(bbox.y0)
                            },
                            'area_percent': round((img_area / page_area) * 100, 2)
                        })
                        
                        logger.info(f"Extracted diagram: {diagram_filename} from page {page_num + 1}")
                        if max_diagrams > 0 and len(diagrams) >= max_diagrams:
                            break
                
                except Exception as e:
                    logger.warning(f"Could not extract diagram from page {page_num}: {e}")
                    continue
        
        doc.close()
        
    except Exception as e:
        logger.error(f"Error extracting diagrams from PDF: {e}", exc_info=True)
        return []
    
    return diagrams


def _local_generate_notes(topics, instruction):
    """Lightweight offline generator: create concise headings and 3-6 bullet points per topic.
    Used as a fallback when external AI providers are unavailable.
    """
    out = []
    try:
        for t in topics or []:
            title = str(t.get('title') or '').strip() or 'Untitled'
            # Merge content lines into a single text blob
            content_lines = t.get('content') or []
            blob = ' '.join([str(x).strip() for x in content_lines if str(x).strip()])
            # Create simple bullets by splitting sentences
            import re
            sentences = re.split(r'(?<=[.!?])\s+', blob)
            bullets = [s.strip() for s in sentences if s.strip()]
            # Limit bullets to 6, prefer first informative sentences
            bullets = bullets[:6] if bullets else [blob[:200]]
            out.append({'title': title, 'content': bullets, 'images': t.get('images', []), 'subtopics': t.get('subtopics', [])})
        # If instruction references a style, optionally prepend a note topic
        if instruction and isinstance(instruction, str) and instruction.strip():
            out.insert(0, {'title': f'Instruction: {instruction[:80]}', 'content': [instruction], 'images': [], 'subtopics': []})
    except Exception:
        return topics
    return out

def extract_tables_from_pdf(pdf_bytes):
    """
    Extract tables from PDF with proper formatting.
    Returns a list of tables with their page numbers and data.
    """
    tables = []
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        try:
            max_pages = int(os.environ.get('PDF_TABLE_MAX_PAGES', '12'))
        except Exception:
            max_pages = 12
        
        for page_num, page in enumerate(doc):
            if max_pages > 0 and page_num >= max_pages:
                break
            # Get all text blocks with position information
            blocks = page.get_text("dict")["blocks"]
            
            # Look for table-like structures
            potential_tables = []
            current_table = []
            last_y = None
            
            for block in blocks:
                if "lines" not in block:
                    continue
                
                for line in block["lines"]:
                    y_pos = line["bbox"][1]
                    
                    # Check if this could be part of a table (aligned content)
                    spans = line["spans"]
                    if len(spans) > 0:
                        text = " ".join([s["text"] for s in spans]).strip()
                        
                        if text:
                            # Detect table rows by checking for multiple tab-like spaces or pipe characters
                            if "|" in text or "\t" in text or "  " in text:
                                if last_y is None or abs(y_pos - last_y) < 20:
                                    current_table.append({
                                        "text": text,
                                        "y": y_pos,
                                        "x": line["bbox"][0]
                                    })
                                else:
                                    if len(current_table) >= 2:  # Minimum 2 rows for a table
                                        potential_tables.append(current_table)
                                    current_table = [{"text": text, "y": y_pos, "x": line["bbox"][0]}]
                                
                                last_y = y_pos
                            else:
                                if len(current_table) >= 2:
                                    potential_tables.append(current_table)
                                current_table = []
                                last_y = None
            
            # Add last table if exists
            if len(current_table) >= 2:
                potential_tables.append(current_table)
            
            # Process potential tables into structured format
            for table_data in potential_tables:
                parsed_table = parse_table_structure(table_data)
                if parsed_table and len(parsed_table) >= 2:  # At least header + 1 row
                    tables.append({
                        "page": page_num + 1,
                        "rows": len(parsed_table),
                        "cols": len(parsed_table[0]) if parsed_table else 0,
                        "data": parsed_table,
                        "html": convert_table_to_html(parsed_table)
                    })
        
        doc.close()
        logger.info(f"Extracted {len(tables)} tables from PDF")
        
    except Exception as e:
        logger.error(f"Error extracting tables from PDF: {e}", exc_info=True)
        return []
    
    return tables

def parse_table_structure(table_data):
    """
    Parse raw table data into structured rows and columns.
    """
    if not table_data:
        return []
    
    rows = []
    for item in table_data:
        text = item["text"]
        
        # Split by common delimiters
        if "|" in text:
            cells = [cell.strip() for cell in text.split("|") if cell.strip()]
        elif "\t" in text:
            cells = [cell.strip() for cell in text.split("\t") if cell.strip()]
        else:
            # Split by multiple spaces (2+)
            cells = [cell.strip() for cell in _re.split(r'\s{2,}', text) if cell.strip()]
        
        if cells:
            rows.append(cells)
    
    # Normalize column count (pad shorter rows)
    if rows:
        max_cols = max(len(row) for row in rows)
        for row in rows:
            while len(row) < max_cols:
                row.append("")
    
    return rows

def convert_table_to_html(table_data):
    """
    Convert structured table data to HTML format.
    """
    if not table_data:
        return ""
    
    html = '<table class="extracted-table">\n'
    
    # First row as header
    if len(table_data) > 0:
        html += '  <thead>\n    <tr>\n'
        for cell in table_data[0]:
            html += f'      <th>{_html.escape(str(cell))}</th>\n'
        html += '    </tr>\n  </thead>\n'
    
    # Remaining rows as body
    if len(table_data) > 1:
        html += '  <tbody>\n'
        for row in table_data[1:]:
            html += '    <tr>\n'
            for cell in row:
                html += f'      <td>{_html.escape(str(cell))}</td>\n'
            html += '    </tr>\n'
        html += '  </tbody>\n'
    
    html += '</table>'
    return html

def _ocr_image_to_text(image_bytes: bytes) -> str:
    """Run OCR on an image and return extracted text.

    Applies light preprocessing for better OCR on scans.
    Requires local Tesseract installation accessible to pytesseract.
    """
    if not _has_pytesseract or pytesseract is None:
        raise RuntimeError('OCR not available: pytesseract not installed')
    # Verify tesseract executable availability early to provide clearer error and allow fallback
    try:
        import shutil as _sh
        cmd = getattr(pytesseract.pytesseract, 'tesseract_cmd', '') or 'tesseract'
        if os.path.isabs(cmd):
            if not os.path.exists(cmd):
                raise RuntimeError(f"tesseract executable not found at '{cmd}'")
        else:
            if not _sh.which(cmd):
                raise RuntimeError("tesseract command not found in PATH")
    except Exception as _e:
        raise RuntimeError(f"OCR not available: {_e}")
    try:
        im = PILImage.open(BytesIO(image_bytes))
        # Convert to grayscale
        if im.mode not in ('L', 'LA'):
            im = im.convert('L')
        
        # Enhanced preprocessing for better handwriting and math recognition
        try:
            import numpy as _np  # type: ignore
            from PIL import ImageEnhance, ImageFilter
            
            # Step 1: Increase contrast for faint handwriting
            enhancer = ImageEnhance.Contrast(im)
            im = enhancer.enhance(2.0)
            
            # Step 2: Sharpen to improve edge detection
            im = im.filter(ImageFilter.SHARPEN)
            
            # Step 3: Adaptive binarization (better than simple threshold)
            arr = _np.array(im)
            
            # Use improved thresholding for handwriting
            try:
                import cv2  # type: ignore
                # Otsu's method for automatic threshold selection
                _, binary = cv2.threshold(arr, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
                
                # Denoise with morphological operations
                kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (2, 2))
                binary = cv2.morphologyEx(binary, cv2.MORPH_CLOSE, kernel)
                
                im = PILImage.fromarray(binary.astype('uint8'), mode='L')
            except ImportError:
                # Fallback without cv2: adaptive threshold
                thr = int(arr.mean() * 0.9)  # Lower threshold for handwriting
                arr = (arr > thr) * 255
                im = PILImage.fromarray(arr.astype('uint8'), mode='L')
        except Exception:
            # Fallback: simple contrast enhancement
            try:
                from PIL import ImageEnhance as _IE
                im = _IE.Contrast(im).enhance(1.5)
            except Exception:
                pass
        
        # OCR config optimized for handwriting and equations
        # OEM 1: LSTM neural net mode (best for handwriting)
        # PSM 6: Uniform block of text
        config = '--oem 1 --psm 6'
        text = pytesseract.image_to_string(im, config=config)
        return (text or '').strip()
    except Exception as e:
        raise RuntimeError(f"OCR failed: {e}")

def _vision_ocr_gemini(image_bytes: bytes, mime: str = 'image/png') -> str:
    """Use Google Gemini Vision as an OCR fallback to extract text from an image.

    Requires GOOGLE_API_KEY and google-generativeai SDK. Network call.
    """
    if not (genai and _google_api_key()):
        raise RuntimeError('Vision OCR not available: Google GenAI not configured')
    try:
        import base64
        genai.configure(api_key=_google_api_key())
        part = {
            'inline_data': {
                'mime_type': mime,
                'data': base64.b64encode(image_bytes).decode('utf-8')
            }
        }
        prompt = (
            'Transcribe all text from this image with high accuracy. '
            'For mathematical equations and formulas, use LaTeX notation in $ $ for inline math or $$ $$ for display math. '
            'For handwritten text, carefully interpret each character. '
            'Preserve the structure and layout. Return only the transcribed content without extra commentary.'
        )
        # Try a few model candidates for broader availability
        def ensure_models_prefix(name):
            if name and not name.startswith('models/'):
                return f'models/{name}'
            return name
        
        candidates = [
            ensure_models_prefix(_google_model_name('gemini-2.5-flash')),
            'models/gemini-2.5-flash',
            'models/gemini-2.0-flash',
            'models/gemini-flash-latest',
        ]
        last_err = None
        for name in candidates:
            try:
                model = genai.GenerativeModel(name)
                resp = model.generate_content([part, prompt])
                text = getattr(resp, 'text', None)
                if not text:
                    # Try to reconstruct from candidates when SDK structure differs
                    try:
                        cands = getattr(resp, 'candidates', []) or []
                        for c in cands:
                            parts = c.get('content', {}).get('parts', []) if isinstance(c, dict) else getattr(c, 'content', {}).parts  # type: ignore
                            if parts:
                                first = parts[0]
                                t = first.get('text') if isinstance(first, dict) else getattr(first, 'text', '')
                                if t:
                                    text = t
                                    break
                    except Exception:
                        pass
                if text:
                    return text.strip()
            except Exception as e:
                last_err = e
                continue
        # As a last resort, list available models and pick a likely 1.5 multimodal model
        try:
            models = list(getattr(genai, 'list_models')())
            def supports_generate(m):
                methods = getattr(m, 'supported_generation_methods', None)
                if methods is None:
                    methods = getattr(m, 'generation_methods', None)
                return methods and ('generateContent' in methods or 'generateText' in methods)
            picks = [m for m in models if supports_generate(m)]
            # Prefer 1.5 flash, then any 1.5
            name = None
            for m in picks:
                if '1.5' in m.name and 'flash' in m.name:
                    name = m.name; break
            if not name:
                for m in picks:
                    if '1.5' in m.name:
                        name = m.name; break
            if not name and picks:
                name = picks[0].name
            if name:
                model = genai.GenerativeModel(name)
                resp = model.generate_content([part, prompt])
                text = getattr(resp, 'text', '')
                if text:
                    return text.strip()
        except Exception as _e2:
            last_err = f"{last_err} | list_models fallback: {_e2}"
        raise RuntimeError(f"Vision OCR returned no text (last error: {last_err})")
    except Exception as e:
        raise RuntimeError(f"Vision OCR failed: {e}")

def extract_content_from_image(image_bytes: bytes, save_original: bool = False, original_name: str | None = None, exact_text: bool = False):
    """Extract notes structure from an image by OCR (supports handwriting).

    Strategy:
    1. Optional EasyOCR (better for messy handwriting) if OCR_ENGINE=easyocr or session setting.
    2. Tesseract (_ocr_image_to_text) as standard fallback.
    3. Gemini Vision fallback if both fail.
    Returns a list with one topic capturing OCR text (raw or paragraph structured).
    """
    text = ''
    # Determine preferred engine
    try:
        from config import Config as _CFG
        preferred = getattr(_CFG, 'OCR_ENGINE', 'auto')
    except Exception:
        preferred = os.environ.get('OCR_ENGINE', 'auto')
    preferred = str(preferred).lower().strip()
    # Allow per-session override (e.g., user toggled in settings panel)
    try:
        sess_pref = (session.get('settings', {}) or {}).get('ocr_engine')
        if sess_pref:
            preferred = str(sess_pref).lower().strip()
    except Exception:
        pass

    if preferred in ('easyocr','auto'):
        try:
            import easyocr  # type: ignore
            import numpy as _np  # type: ignore
            # Lazy singleton reader stored on function attribute to avoid re-init cost
            if not hasattr(extract_content_from_image, '_easyocr_reader'):
                langs_raw = os.environ.get('EASYOCR_LANGS') or (getattr(_CFG, 'EASYOCR_LANGS', 'en') if '_CFG' in globals() else 'en')
                langs = [l.strip() for l in str(langs_raw).split(',') if l.strip()]
                extract_content_from_image._easyocr_reader = easyocr.Reader(langs, gpu=False)
            reader = extract_content_from_image._easyocr_reader
            import cv2  # type: ignore
            arr = _np.frombuffer(image_bytes, dtype=_np.uint8)
            img = cv2.imdecode(arr, cv2.IMREAD_COLOR)
            proc = None
            if img is not None:
                gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
                thr = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 31, 11)
                kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (2, 2))
                clean = cv2.morphologyEx(thr, cv2.MORPH_OPEN, kernel)
                proc = clean
            # detail=1 for bbox,text,conf
            raw_result = reader.readtext(proc if proc is not None else img if img is not None else image_bytes, detail=1, paragraph=False)
            # Confidence threshold from settings or env
            conf_thr = 0.0
            try:
                conf_thr = float((session.get('settings',{}) or {}).get('ocr_conf_threshold', os.environ.get('OCR_CONF_THRESHOLD','0.45')))
            except Exception:
                conf_thr = 0.45
            lines = []
            low_conf = []
            # raw_result entries: [bbox, text, confidence]
            for item in raw_result:
                try:
                    bbox, txt, conf = item
                except Exception:
                    txt = item[1] if len(item)>1 else ''
                    conf = 1.0
                    bbox = None
                txt = (txt or '').strip()
                if not txt:
                    continue
                if conf < conf_thr:
                    low_conf.append({'text': txt, 'confidence': conf, 'bbox': bbox})
                else:
                    lines.append({'text': txt, 'confidence': conf, 'bbox': bbox})
            # If easyocr produced very few confident lines and preferred=='auto', let tesseract try
            if preferred == 'auto' and len(lines) < 3:
                text = ''  # trigger tesseract fallback
            else:
                # Simple block segmentation: group by vertical proximity & horizontal overlap
                blocks = []
                def _line_mid(b):
                    try:
                        ys = [p[1] for p in b]
                        return sum(ys)/len(ys)
                    except Exception:
                        return 0
                # Convert lines to centers
                norm = []
                for ln in lines:
                    b = ln['bbox'] or []
                    if len(b)>=4:
                        ys = [p[1] for p in b]
                        xs = [p[0] for p in b]
                        norm.append({'y': sum(ys)/len(ys), 'x': sum(xs)/len(xs), 'text': ln['text']})
                    else:
                        norm.append({'y': 0, 'x':0, 'text': ln['text']})
                norm.sort(key=lambda r: r['y'])
                current = []
                last_y = None
                for ln in norm:
                    if last_y is None or abs(ln['y']-last_y) < 18:  # pixel threshold heuristic
                        current.append(ln['text'])
                    else:
                        blocks.append(current)
                        current = [ln['text']]
                    last_y = ln['y']
                if current:
                    blocks.append(current)
                text = "\n".join([" ".join(b) for b in blocks])
                # Attach low confidence lines in session for optional UI review
                if low_conf:
                    try:
                        review_store = session.get('ocr_low_conf', [])
                        review_store.append({'original': original_name, 'items': low_conf})
                        session['ocr_low_conf'] = review_store
                    except Exception:
                        pass
        except Exception as e:
            if preferred == 'easyocr':
                logger.warning(f"EasyOCR handwriting engine failed; will try Tesseract next: {e}")
            text = ''  # ensure we still attempt tesseract

    if not text:  # Tesseract fallback
        try:
            text = _ocr_image_to_text(image_bytes)
        except Exception as e:
            logger.warning(f"Tesseract OCR failed; attempting Vision fallback: {e}")
            # Try Google Vision (Gemini) fallback if configured
            try:
                # Heuristic mime detection from header
                mime = 'image/png'
                try:
                    from imghdr import what as _what
                    kind = _what(None, h=image_bytes)
                    if kind == 'jpeg':
                        mime = 'image/jpeg'
                    elif kind:
                        mime = f'image/{kind}'
                except Exception:
                    pass
                text = _vision_ocr_gemini(image_bytes, mime=mime)
            except Exception as e2:
                logger.error(f"Vision OCR fallback failed: {e2}")
                # Provide a minimal topic to keep flow
                title = (original_name or 'Scanned Notes').rsplit('.', 1)[0] if original_name else 'Scanned Notes'
                return [{
                    'title': title,
                    'content': [
                        "OCR failed. Please ensure Tesseract is installed OR set OCR_ENGINE=easyocr OR provide GOOGLE_API_KEY for cloud OCR.",
                        str(e), str(e2)
                    ],
                    'images': [],
                    'subtopics': []
                }]

    # Parsing: either exact OCR text (no cleanup) or structured paragraphs
    if exact_text:
        raw_lines = (text or '').splitlines()
        # Prefer first non-empty line as title; otherwise fallback to filename
        title = None
        for ln in raw_lines[:5]:
            if (ln or '').strip():
                title = ln.strip()[:120]
                break
        if not title:
            title = (original_name or 'Scanned Notes').rsplit('.', 1)[0] if original_name else 'Scanned Notes'
        # Keep content as raw lines (drop empty lines to avoid blank bullets)
        content_lines = [ln for ln in raw_lines if str(ln).strip() != '']
        topic = {'title': title, 'content': content_lines, 'images': [], 'subtopics': []}
    else:
        # Basic parsing: split by blank lines into paragraphs
        lines = [ln.strip() for ln in (text or '').splitlines()]
        lines = [ln for ln in lines if ln]
        if not lines:
            title = (original_name or 'Scanned Notes').rsplit('.', 1)[0] if original_name else 'Scanned Notes'
            return [{ 'title': title, 'content': [], 'images': [], 'subtopics': [] }]

        # Title heuristic: first non-empty line with some letters
        title = None
        for ln in lines[:5]:
            if len(ln) >= 3 and any(c.isalpha() for c in ln):
                title = ln[:120]
                break
        if not title:
            title = (original_name or 'Scanned Notes').rsplit('.', 1)[0] if original_name else 'Scanned Notes'

        # Build paragraphs by grouping into chunks of 2-4 sentences
        sents = _sent_tokenize(lines)
        sents = _dedup_sentences(sents)
        paragraphs = _group_into_paragraphs(sents, max_chars=500, max_sents=4)

        topic = {'title': title, 'content': paragraphs or lines, 'images': [], 'subtopics': []}
    if save_original:
        # Save original image to image folder for reference and attach a caption containing the OCR text
        try:
            safe = secure_filename(original_name or f"scan_{int(datetime.now().timestamp()*1000)}.png")
            if not os.path.splitext(safe)[1]:
                safe = f"{safe}.png"
            out_path = os.path.join(app.config['IMAGE_FOLDER'], safe)
            with open(out_path, 'wb') as f:
                f.write(image_bytes)
            # Include the same extracted text as the image caption so it's present in both places
            caption_text = "\n".join(paragraphs or lines)
            topic['images'].append({'url': safe, 'label': caption_text})
        except Exception as e:
            logger.warning(f"Failed saving original image: {e}")

    return [topic]

def extract_html_content(html, base_url):
    """Extracts structured content from HTML."""
    from urllib.parse import urljoin
    soup = BeautifulSoup(html, 'html.parser')
    hierarchy = []
    
    # Try to find the main content area of the page
    main_content = soup.find('main') or soup.find('article') or soup.find(id='content') or soup.body or soup
    
    current_topic = None
    paragraph_count = 0
    max_paragraphs = 100  # Limit paragraphs to speed up processing
    
    # Expanded to include more heading levels
    for elem in main_content.find_all(['h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'p', 'img'], recursive=True):
        # Stop if we've collected enough content
        if paragraph_count >= max_paragraphs:
            break
            
        text = elem.get_text(strip=True)
        if elem.name in ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
            if text:
                current_topic = {'title': text, 'content': [], 'images': [], 'subtopics': []}
                hierarchy.append(current_topic)
        elif elem.name == 'p' and current_topic and text:
            current_topic['content'].append(text)
            paragraph_count += 1
        elif elem.name == 'img' and current_topic:
            img_src = elem.get('src')
            if img_src:
                # Resolve relative image URLs to absolute URLs
                absolute_img_url = urljoin(base_url, img_src)
                current_topic['images'].append(absolute_img_url)
                
    return hierarchy

@app.route('/ocr/images', methods=['POST'])
def ocr_images():
    """Ingest multiple uploaded images, OCR each to notes, and redirect into the review flow.

    Form fields:
    - images: multiple file inputs (png/jpg/jpeg/bmp/tif/tiff/webp)
    - merge: optional ('1'|'true'|'on') to combine all pages into one topic
    """
    files = request.files.getlist('images')
    if not files:
        return render_template('error.html', message='No images uploaded.'), 400
    merge = str(request.form.get('merge', '')).lower() in ('1', 'true', 'on', 'yes')
    # If batch size large and queue available, suggest async endpoint usage (non-blocking)
    if len(files) > 8:
        try:
            from tasks import get_queue  # type: ignore
            if get_queue():
                logger.info('Large OCR upload detected; consider /ocr/images/queue for async processing.')
        except Exception:
            pass
    combined_content = []
    for f in files:
        if not f:
            continue
        name = (f.filename or '').lower()
        if not name.endswith(('.png', '.jpg', '.jpeg', '.bmp', '.tif', '.tiff', '.webp')):
            continue
        img_bytes = f.read()
        # Text-only from uploaded images: do not save or attach original images
        topics = extract_content_from_image(img_bytes, save_original=False, original_name=f.filename, exact_text=True)
        if topics:
            combined_content.extend(topics)
    if not combined_content:
        return render_template('error.html', message='No text detected in the uploaded images.'), 400

    # Optionally merge all topics into a single one
    if merge and len(combined_content) > 1:
        title = combined_content[0].get('title') or 'Scanned Notes'
        content = []
        images = []
        for t in combined_content:
            content.extend(t.get('content', []) or [])
            # preserve any saved images
            imgs = t.get('images', []) or []
            for it in imgs:
                # Keep dicts (with labels) intact so image captions remain available
                if isinstance(it, dict):
                    images.append(it)
                elif isinstance(it, str):
                    images.append(it)
        combined_content = [{ 'title': title, 'content': content, 'images': images, 'subtopics': [] }]

    # Optional AI cleanup (reuse same flow as index)
    try:
        from config import Config as _CFG
    except Exception:
        class _CFG:
            AUTO_AI_CLEANUP = True
            AI_CLEANUP_PROVIDER = 'auto'
            AI_CLEANUP_INSTRUCTION = (
                'Rewrite these notes into clean, concise paragraphs with clear sentences. Remove filler and repetitions, '
                'merge overlapping points, add short informative subheadings when helpful, and keep key terms and examples. '
                'Return only JSON topics matching the schema; content should be paragraph strings (not bullet fragments).'
            )
    # Preserve exact OCR text from images: skip AI cleanup in multi-image endpoint
    cleaned_content = combined_content

    # Persist and redirect into flow
    content_id = str(datetime.now().timestamp())
    content_storage = session.get('content_storage', {})
    content_storage[content_id] = _ensure_topic_dicts(cleaned_content)
    session['content_storage'] = content_storage
    _save_content_backup(content_id, content_storage[content_id])
    try:
        logger.info(f"OCR images ingestion created content_id: {content_id}")
    except Exception:
        pass
    return redirect(url_for('select_titles', content_id=content_id))

def extract_youtube_content(url):
    """Extract transcript from a YouTube URL and return as a simple hierarchy.

    Order of attempts:
    1) youtube_transcript_api (manual or auto, prefer English) with translation fallback
    2) yt-dlp: fetch subtitles/automatic captions URLs (vtt/srt/ttml/srv*) and parse
    3) STT fallback (faster-whisper or OpenAI Whisper)
    If all fail, return a minimal informative topic so the flow can continue.
    """
    try:
        # Helper to provide a minimal topic instead of erroring out
        def _minimal_topic(msg: str | None = None, title_hint: str | None = None):
            """Provide a minimal, AI-friendly topic that at least includes the YouTube URL.

            Title will be the URL so users can select/edit it, and content includes a helpful note.
            If a video ID is available, attach its thumbnail to make the review more informative.
            """
            note = (
                msg
                or 'No captions were available and automatic transcription did not succeed.'
            )
            items = [
                f"Source: {url}",
                'Tip: Click Edit and use AI to generate a summary or notes from the URL/title.'
            ]
            # Attach thumbnail if possible
            try:
                from urllib.parse import urlparse, parse_qs
                parsed = urlparse(url)
                vid_local = None
                if 'youtu.be' in parsed.netloc.lower():
                    vid_local = parsed.path.lstrip('/').split('/')[0]
                elif 'youtube.com' in parsed.netloc.lower() and parsed.path.startswith('/watch'):
                    vid_local = parse_qs(parsed.query).get('v', [None])[0]
                thumb = {'url': f"https://img.youtube.com/vi/{vid_local}/maxresdefault.jpg", 'label': 'Video thumbnail'} if vid_local else None
            except Exception:
                thumb = None
            topic = {
                'title': (title_hint or url),
                'content': [note] + items,
                'images': ([thumb] if thumb else []),
                'subtopics': []
            }
            return [topic]

        import importlib
        from urllib.parse import urlparse, parse_qs
        yta = importlib.import_module('youtube_transcript_api')
        YouTubeTranscriptApi = getattr(yta, 'YouTubeTranscriptApi')
        NoTranscriptFound = getattr(yta, 'NoTranscriptFound')
        TranscriptsDisabled = getattr(yta, 'TranscriptsDisabled')

        # Parse video id
        vid = None
        parsed = urlparse(url)
        host = parsed.netloc.lower()
        path = parsed.path
        if 'youtu.be' in host:
            vid = path.lstrip('/').split('/')[0]
        elif 'youtube.com' in host:
            if path.startswith('/watch'):
                vid = parse_qs(parsed.query).get('v', [None])[0]
            elif path.startswith('/shorts/'):
                vid = path.split('/shorts/')[1].split('/')[0]
            elif path.startswith('/live/'):
                vid = path.split('/live/')[1].split('/')[0]
            elif path.startswith('/embed/'):
                vid = path.split('/embed/')[1].split('/')[0]
            elif path.startswith('/v/'):
                vid = path.split('/v/')[1].split('/')[0]
        if not vid:
            logger.warning(f"YouTube URL parsing failed for: {url}")
            return _minimal_topic('The link could not be recognized as a valid YouTube video. You can still proceed and use AI to create notes.')

        # Resolve cookies preference from settings/config
        def _apply_cookies_opts(ydl_opts: dict):
            try:
                user = (session.get('settings', {}) or {}).get('cookie_src') or ''
            except Exception:
                user = ''
            try:
                from config import Config as _CFG
            except Exception:
                class _CFG:
                    YT_COOKIES_FILE = ''
                    YT_COOKIES_FROM_BROWSER = ''
            cookies_file = getattr(_CFG, 'YT_COOKIES_FILE', '') or ''
            browsers_cfg = [b.strip() for b in str(getattr(_CFG, 'YT_COOKIES_FROM_BROWSER', '')).split(',') if b.strip()]
            # Apply by user selection first
            if user == 'file' and cookies_file:
                ydl_opts['cookiefile'] = cookies_file
            elif user == 'browser':
                browser = browsers_cfg[0] if browsers_cfg else 'chrome'
                ydl_opts['cookiesfrombrowser'] = (browser, None, None)
            # else: fallback to config defaults
            elif cookies_file:
                ydl_opts['cookiefile'] = cookies_file
            elif browsers_cfg:
                ydl_opts['cookiesfrombrowser'] = (browsers_cfg[0], None, None)

        # Try to fetch basic video metadata upfront (title, description, thumbnails)
        meta_title = None
        meta_description = None
        extra_image = None
        try:
            import yt_dlp  # type: ignore
            # Use cookies if available to bypass age/consent/region blocks
            ydl_opts = {'quiet': True}
            _apply_cookies_opts(ydl_opts)
            with yt_dlp.YoutubeDL(ydl_opts) as ydl:
                info = ydl.extract_info(url, download=False)
            meta_title = (info.get('title') or '').strip() or None
            meta_description = (info.get('description') or '').strip() or None
            thumbs = info.get('thumbnails') or []
            if thumbs:
                # pick highest resolution
                t = sorted(thumbs, key=lambda t: t.get('height', 0) or 0, reverse=True)[0]
                u = (t.get('url') or '').strip()
                if u:
                    extra_image = {'url': u, 'label': 'Video thumbnail'}
            if not extra_image and vid:
                extra_image = {'url': f"https://img.youtube.com/vi/{vid}/maxresdefault.jpg", 'label': 'Video thumbnail'}
        except Exception:
            pass

        # Secondary metadata fallback: YouTube oEmbed (often returns title even when other methods fail)
        if not meta_title:
            try:
                oembed = f"https://www.youtube.com/oembed?url={url}&format=json"
                resp = requests.get(oembed, timeout=10, headers={'User-Agent': 'Mozilla/5.0'})
                if resp.ok:
                    data = resp.json()
                    t = (data.get('title') or '').strip()
                    if t:
                        meta_title = t
            except Exception:
                pass

    # Attempt 1: youtube_transcript_api
        lines = []
        try:
            # Pass cookies to access restricted videos when available
            try:
                from config import Config as _CFG
            except Exception:
                class _CFG:
                    YT_COOKIES_FILE = ''
            _cookies = getattr(_CFG, 'YT_COOKIES_FILE', '') or None
            if _cookies:
                transcripts = YouTubeTranscriptApi.list_transcripts(vid, cookies=_cookies)
            else:
                transcripts = YouTubeTranscriptApi.list_transcripts(vid)
            # Build a language preference list: env-configured + sensible fallbacks
            try:
                from config import Config as _CFG
            except Exception:
                class _CFG:
                    YT_PREFERRED_LANGS = ''
                    YT_TRANSCRIPT_TARGET_LANG = ''
            pref = []
            if getattr(_CFG, 'YT_PREFERRED_LANGS', ''):
                pref += [p.strip() for p in str(_CFG.YT_PREFERRED_LANGS).split(',') if p.strip()]
            # Session overrides from Settings
            try:
                user_pref = (session.get('settings', {}) or {}).get('yt_langs')
                if user_pref:
                    pref = [p.strip() for p in str(user_pref).split(',') if p.strip()] + [p for p in pref if p not in user_pref]
            except Exception:
                pass
            # Add common Hindi/English variants if not already present
            for p in ['hi', 'hi-IN', 'en', 'en-US', 'en-GB']:
                if p not in pref:
                    pref.append(p)
            tr = None
            try:
                tr = transcripts.find_transcript(pref)
            except NoTranscriptFound:
                try:
                    # Try generated for preferred languages
                    tr = transcripts.find_generated_transcript(pref)
                except NoTranscriptFound:
                    pass
            if tr is None:
                # Take first available and try translate to English
                available = list(transcripts)
                if available:
                    tr = available[0]
                    target_lang = getattr(_CFG, 'YT_TRANSCRIPT_TARGET_LANG', '') or 'en'
                    try:
                        tr = tr.translate(target_lang)
                    except Exception:
                        pass
            if tr is not None:
                entries = tr.fetch()
                lines = [e.get('text', '').strip() for e in entries if e.get('text')]
                # mark path for UI badge
                s = session.get('last_ingest', {})
                s['yt_path'] = 'captions'
                session['last_ingest'] = s
        except (NoTranscriptFound, TranscriptsDisabled) as e:
            logger.warning(f"Transcript unavailable for {vid}: {e}")
            lines = []
        except Exception as e:
            logger.error(f"Failed to retrieve transcript for {vid}: {e}")
            lines = []

        # Attempt 2: yt-dlp fallback to fetch caption files when API fails
        if not lines:
            try:
                import yt_dlp  # type: ignore
                ydl_opts = {'quiet': True, 'skip_download': True}
                _apply_cookies_opts(ydl_opts)
                with yt_dlp.YoutubeDL(ydl_opts) as ydl:
                    info = ydl.extract_info(url, download=False)
                # Prefer manual subtitles, then automatic captions
                tracks = info.get('subtitles') or {}
                if not tracks:
                    tracks = info.get('automatic_captions') or {}
                if tracks:
                    def pick_lang(d):
                        # Try configured preferences first, then first available
                        try:
                            from config import Config as _CFG
                        except Exception:
                            class _CFG:
                                YT_PREFERRED_LANGS = ''
                        prefs = [p.strip() for p in str(getattr(_CFG, 'YT_PREFERRED_LANGS', '')).split(',') if p.strip()]
                        # Ensure common variants prioritized
                        for p in ['hi', 'hi-IN', 'en', 'en-US', 'en-GB']:
                            if p not in prefs:
                                prefs.append(p)
                        for k in prefs:
                            if k in d:
                                return k
                        return next(iter(d.keys())) if d else None
                    lang = pick_lang(tracks)
                    cand = tracks.get(lang) or []
                    # Pick a preferred format URL
                    pref_order = ['vtt', 'srt', 'ttml', 'srv3', 'srv2', 'srv1']
                    chosen_url = None
                    chosen_ext = None
                    for fmt in pref_order:
                        for it in cand:
                            ext = (it.get('ext') or '').lower()
                            if ext == fmt:
                                chosen_url = it.get('url')
                                chosen_ext = ext
                                break
                        if chosen_url:
                            break
                    if not chosen_url and cand:
                        chosen_url = cand[0].get('url')
                        chosen_ext = (cand[0].get('ext') or '').lower()
                    if chosen_url:
                        try:
                            timeout_s = 60
                            try:
                                from config import Config as _CFG
                                timeout_s = int(getattr(_CFG, 'YT_CAPTION_TIMEOUT', 60))
                            except Exception:
                                pass
                            r = requests.get(chosen_url, timeout=timeout_s)
                            r.raise_for_status()
                            text = r.text
                            def _strip_tags(s: str) -> str:
                                # remove simple tags
                                return _re.sub(r'<[^>]+>', '', s)
                            parsed_lines = []
                            if (chosen_ext or '').lower() in ('vtt', 'srt'):
                                for ln in text.splitlines():
                                    ln = ln.strip()
                                    if not ln:
                                        continue
                                    # skip headers and timing lines
                                    if ln.startswith('WEBVTT'):
                                        continue
                                    if _re.match(r"^\d+$", ln):
                                        continue
                                    if '-->' in ln:
                                        continue
                                    # strip tags and styling
                                    ln = _strip_tags(ln)
                                    # collapse artifacts like <c>...</c>, &[...] etc.
                                    ln = _html.unescape(ln)
                                    if ln:
                                        parsed_lines.append(ln)
                            else:
                                # XML-based (ttml/srv*) - very naive text extraction
                                try:
                                    from bs4 import BeautifulSoup as _BS
                                    soup = _BS(text, 'xml')
                                except Exception:
                                    from bs4 import BeautifulSoup as _BS
                                    soup = _BS(text, 'html.parser')
                                # YouTube srv3 uses <text> nodes
                                for node in soup.find_all(text=True):
                                    s = (node.string or '').strip()
                                    if s:
                                        parsed_lines.append(_html.unescape(s))
                            lines = parsed_lines
                            if lines:
                                s = session.get('last_ingest', {})
                                s['yt_path'] = 'captions-yt-dlp'
                                session['last_ingest'] = s
                        except Exception as e:
                            logger.warning(f"Failed to download/parse captions via yt-dlp for {vid}: {e}")
            except Exception as e:
                logger.info(f"yt-dlp fallback unavailable or failed for {vid}: {e}")

        # If still no lines and STT fallback enabled: download audio and transcribe
        try:
            from config import Config as _CFG
        except Exception:
            class _CFG:
                ENABLE_STT_FALLBACK = True
                STT_ENGINE = 'faster-whisper'
                WHISPER_MODEL = 'base'
                STT_LANGUAGE = 'auto'
        if not lines and _CFG.ENABLE_STT_FALLBACK:
            try:
                import yt_dlp  # type: ignore
                # Download best audio to temp
                temp_dir = os.path.join(basedir, 'temp')
                os.makedirs(temp_dir, exist_ok=True)
                audio_path = os.path.join(temp_dir, f"yt_{int(datetime.now().timestamp())}.m4a")
                has_ffmpeg = bool(shutil.which('ffmpeg') or shutil.which('ffmpeg.exe'))
                if not has_ffmpeg:
                    # Try to provision ffmpeg via imageio-ffmpeg (bundled binary)
                    try:
                        import imageio_ffmpeg  # type: ignore
                        ff = imageio_ffmpeg.get_ffmpeg_exe()
                        if ff and os.path.exists(ff):
                            # Prepend ffmpeg directory to PATH so yt-dlp and faster-whisper can find it
                            ff_dir = os.path.dirname(ff)
                            os.environ['PATH'] = ff_dir + os.pathsep + os.environ.get('PATH', '')
                            has_ffmpeg = True
                            logger.info(f"Using bundled ffmpeg at: {ff}")
                    except Exception as e:
                        logger.info(f"Bundled ffmpeg not available: {e}")
                # Template for original extension when ffmpeg is not present
                raw_tmpl = os.path.join(temp_dir, f"yt_{int(datetime.now().timestamp())}.%(ext)s")
                ydl_opts = {
                    'quiet': True,
                    'format': 'bestaudio/best',
                    'outtmpl': (audio_path if has_ffmpeg else raw_tmpl),
                }
                _apply_cookies_opts(ydl_opts)
                if has_ffmpeg:
                    ydl_opts['postprocessors'] = [{
                        'key': 'FFmpegExtractAudio',
                        'preferredcodec': 'mp3',
                        'preferredquality': '192',
                    }]
                with yt_dlp.YoutubeDL(ydl_opts) as ydl:
                    ydl.download([url])
                # Determine the path of the downloaded audio
                mp3_path = os.path.splitext(audio_path)[0] + '.mp3'
                if not has_ffmpeg or not os.path.exists(mp3_path):
                    # Find the latest file that matches the raw template prefix
                    prefix = os.path.splitext(raw_tmpl)[0].rsplit('.', 1)[0]
                    candidates = [
                        os.path.join(temp_dir, f) for f in os.listdir(temp_dir)
                        if f.startswith(os.path.basename(prefix))
                    ]
                    candidates = sorted(candidates, key=lambda p: os.path.getmtime(p), reverse=True)
                    mp3_path = candidates[0] if candidates else None
                transcribed_text = ''
                if mp3_path and _CFG.STT_ENGINE == 'openai-api' and OPENAI_API_KEY and _openai_available:
                    try:
                        from openai import OpenAI as _OAI
                        client = _OAI(api_key=OPENAI_API_KEY)
                        with open(mp3_path, 'rb') as f:
                            # Whisper-1 transcription (OpenAI API)
                            resp = client.audio.transcriptions.create(model='whisper-1', file=f)
                            transcribed_text = getattr(resp, 'text', '') or ''
                    except Exception as e:
                        logger.warning(f"OpenAI Whisper API transcription failed: {e}")
                        transcribed_text = ''
                if mp3_path and not transcribed_text:
                    try:
                        # Local faster-whisper
                        from faster_whisper import WhisperModel  # type: ignore
                        # Choose device automatically if GPU is present; otherwise CPU
                        device = "cuda" if shutil.which('nvidia-smi') else "cpu"
                        compute_type = getattr(_CFG, 'STT_COMPUTE_TYPE', 'int8')
                        model = WhisperModel(_CFG.WHISPER_MODEL, device=device, compute_type=compute_type)
                        # Determine language: use configured STT_LANGUAGE if provided, else auto-detect
                        stt_lang = getattr(_CFG, 'STT_LANGUAGE', None)
                        if isinstance(stt_lang, str) and stt_lang.lower() == 'auto':
                            stt_lang = None
                        # Task: transcribe (same language) or translate (to English)
                        # Override STT task from settings if provided
                        try:
                            stt_task_override = (session.get('settings', {}) or {}).get('stt_task') or ''
                        except Exception:
                            stt_task_override = ''
                        task = (stt_task_override if stt_task_override in ('transcribe','translate') else getattr(_CFG, 'STT_TASK', 'transcribe'))
                        # Enable VAD for better long-video segmentation/mixed speech
                        vad_filter = bool(getattr(_CFG, 'STT_VAD_FILTER', True))
                        beam_size = int(getattr(_CFG, 'STT_BEAM_SIZE', 5))
                        segments, info = model.transcribe(
                            mp3_path,
                            language=stt_lang,
                            task=task,
                            vad_filter=vad_filter,
                            beam_size=beam_size,
                        )
                        buf = []
                        for seg in segments:
                            s = (seg.text or '').strip()
                            if s:
                                buf.append(s)
                        transcribed_text = '\n'.join(buf)
                    except Exception as e:
                        logger.warning(f"Local faster-whisper transcription failed: {e}")
                        transcribed_text = ''
                if transcribed_text:
                    # Break into sentences/short paragraphs
                    raw_lines = [ln.strip() for ln in transcribed_text.split('\n') if ln.strip()]
                    # Simple sentence split fallback if no line breaks
                    if len(raw_lines) <= 2:
                        raw_lines = [s.strip() for s in _re.split(r'(?<=[.!?])\s+', transcribed_text) if s.strip()]
                    lines = raw_lines
                    if lines:
                        s = session.get('last_ingest', {})
                        s['yt_path'] = 'stt'
                        session['last_ingest'] = s
            except Exception as e:
                logger.info(f"STT fallback unavailable/failed: {e}")

        # Build topics from lines (if any)
        if not lines:
            # If we have video metadata, build a best-effort topic from description/title
            if meta_title or meta_description:
                desc_lines = []
                if meta_description:
                    # Split description into paragraphs or reasonable lines
                    parts = [p.strip() for p in meta_description.replace('\r','').split('\n')]
                    desc_lines = [p for p in parts if p]
                    # Limit excessively long descriptions
                    if len(desc_lines) > 40:
                        desc_lines = desc_lines[:40]
                # Always include the original URL to help AI generate from context
                desc_lines = [f"Source: {url}"] + desc_lines
                topic = {
                    'title': meta_title or 'Video',
                    'content': desc_lines or ['No transcript available. Use Edit to generate summary from the description.'],
                    'images': [],
                    'subtopics': []
                }
                # Normalize and attach thumbnail if available
                try:
                    topics = _normalize_topics_to_paragraphs([topic])
                except Exception:
                    topics = [topic]
                if extra_image and topics:
                    imgs = topics[0].get('images') or []
                    if isinstance(imgs, list):
                        imgs.append(extra_image)
                        topics[0]['images'] = imgs
                return topics
            # Otherwise provide a minimal informative topic
            return _minimal_topic(title_hint=meta_title)
        topics = []
        chunk = []
        for line in lines:
            if not line:
                continue
            chunk.append(line)
            if len(chunk) >= 10:
                topics.append({'title': f'Section {len(topics)+1}', 'content': chunk.copy(), 'images': [], 'subtopics': []})
                chunk.clear()
        if chunk:
            topics.append({'title': f'Section {len(topics)+1}', 'content': chunk.copy(), 'images': [], 'subtopics': []})
        if not topics and lines:
            topics = [{'title': 'Transcript', 'content': lines, 'images': [], 'subtopics': []}]
        # Normalize to paragraphs (dedup + sentence grouping)
        try:
            topics = _normalize_topics_to_paragraphs(topics)
        except Exception:
            pass
        # Attach thumbnail image to first topic if available
        try:
            if extra_image and topics:
                imgs = topics[0].get('images') or []
                if isinstance(imgs, list):
                    imgs.append(extra_image)
                    topics[0]['images'] = imgs
        except Exception:
            pass
        return topics
    except Exception as e:
        logger.error(f"YouTube extraction failed for {url}: {e}")
        # If we already fetched metadata, use it to build a best-effort topic
        try:
            if 'meta_title' in locals() or 'meta_description' in locals():
                mt = locals().get('meta_title')
                md = locals().get('meta_description')
                ei = locals().get('extra_image')
                if mt or md:
                    desc_lines = []
                    if md:
                        parts = [p.strip() for p in str(md).replace('\r','').split('\n')]
                        desc_lines = [p for p in parts if p]
                        if len(desc_lines) > 40:
                            desc_lines = desc_lines[:40]
                    topic = {
                        'title': mt or 'Video',
                        'content': desc_lines or ['No transcript available. Use Edit to generate summary from the description.'],
                        'images': [],
                        'subtopics': []
                    }
                    try:
                        topics = _normalize_topics_to_paragraphs([topic])
                    except Exception:
                        topics = [topic]
                    if ei and topics:
                        imgs = topics[0].get('images') or []
                        if isinstance(imgs, list):
                            imgs.append(ei)
                            topics[0]['images'] = imgs
                    return topics
        except Exception:
            pass
        # Return a minimal topic rather than breaking the user flow
    return _minimal_topic('An unexpected error occurred while extracting the transcript.', title_hint=meta_title if 'meta_title' in locals() else None)

# Bind stable reference to avoid later duplicate overshadowing
_extract_youtube_content_good = extract_youtube_content

# This is the old, simple function. We are replacing its usage.
def extract_pdf_content(pdf_text):
    lines = pdf_text.split('\n')
    hierarchy = []
    topic = None
    for line in lines:
        line = line.strip()
        if not line:
            continue
        if line.isupper() and len(line) > 3:
            topic = {'title': line, 'content': [], 'images': [], 'subtopics': []}
            hierarchy.append(topic)
        elif topic:
            topic['content'].append(line)
    return hierarchy

# ----------------- Flask routes ----------------- #

# (Duplicate serve_image removed; single definition kept earlier)

# (Removed duplicate index stub; main implementation appears later)
 
# ---------------- Additional file extractors ---------------- #
def extract_content_from_word(doc_bytes):
    """
    Extracts content from a Word document (.docx or .doc) as a hierarchy of topics.
    """
    import io
    hierarchy = []
    try:
        doc_stream = io.BytesIO(doc_bytes)
        document = Document(doc_stream)
        current_topic = None
        for para in document.paragraphs:
            text = para.text.strip()
            if not text:
                continue
            if para.style.name.startswith('Heading'):
                if current_topic:
                    hierarchy.append(current_topic)
                current_topic = {'title': text, 'content': [], 'images': []}
            else:
                if current_topic:
                    current_topic['content'].append(text)
                else:
                    current_topic = {'title': 'Untitled', 'content': [text], 'images': []}
        if current_topic:
            hierarchy.append(current_topic)
    except Exception as e:
        logger.error(f"Error extracting content from Word: {e}")
    return hierarchy

def extract_content_from_ppt(ppt_bytes):
    """
    Extracts content from a PowerPoint file (.pptx or .ppt) as a hierarchy of topics.
    """
    import io
    hierarchy = []
    try:
        ppt_stream = io.BytesIO(ppt_bytes)
        presentation = Presentation(ppt_stream)
        for i, slide in enumerate(presentation.slides):
            title = None
            content = []
            images = []
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    if not title:
                        title = shape.text.strip()
                    else:
                        content.append(shape.text.strip())
                if shape.shape_type == 13:  # PICTURE
                    images.append('PPT_IMAGE_PLACEHOLDER')
            hierarchy.append({'title': title or f'Slide {i+1}', 'content': content, 'images': images})
    except Exception as e:
        logger.error(f"Error extracting content from PPT: {e}")
    return hierarchy

def extract_content_from_spreadsheet(file_bytes, file_name='spreadsheet'):
    """Extract rows from common spreadsheet formats into topic/content hierarchy."""
    import csv
    import io

    filename = (file_name or 'spreadsheet').lower()
    base_title = os.path.splitext(os.path.basename(file_name or 'spreadsheet'))[0] or 'Spreadsheet'
    hierarchy = []

    try:
        if filename.endswith(('.csv', '.tsv')):
            decoded = None
            for enc in ('utf-8-sig', 'utf-16', 'latin-1'):
                try:
                    decoded = file_bytes.decode(enc)
                    break
                except Exception:
                    continue
            if decoded is None:
                decoded = file_bytes.decode('utf-8', errors='ignore')

            delimiter = '\t' if filename.endswith('.tsv') else ','
            reader = csv.reader(io.StringIO(decoded), delimiter=delimiter)
            lines = []
            for row in reader:
                cells = [str(c).strip() for c in row if str(c).strip()]
                if cells:
                    lines.append(' | '.join(cells[:30]))
                if len(lines) >= 400:
                    break
            if lines:
                hierarchy.append({'title': base_title, 'content': lines, 'images': [], 'subtopics': []})
            return hierarchy

        if filename.endswith(('.xlsx', '.xlsm', '.xltx', '.xltm')):
            from openpyxl import load_workbook  # type: ignore

            wb = load_workbook(filename=BytesIO(file_bytes), read_only=True, data_only=True)
            for ws in wb.worksheets:
                lines = []
                for row in ws.iter_rows(values_only=True):
                    cells = [str(c).strip() for c in row if c is not None and str(c).strip()]
                    if cells:
                        lines.append(' | '.join(cells[:30]))
                    if len(lines) >= 400:
                        break
                if lines:
                    hierarchy.append({
                        'title': f"{base_title} - {ws.title}",
                        'content': lines,
                        'images': [],
                        'subtopics': []
                    })
            return hierarchy

        if filename.endswith('.xls'):
            import xlrd  # type: ignore

            wb = xlrd.open_workbook(file_contents=file_bytes)
            for sheet in wb.sheets():
                lines = []
                for r in range(sheet.nrows):
                    row = sheet.row_values(r)
                    cells = [str(c).strip() for c in row if str(c).strip()]
                    if cells:
                        lines.append(' | '.join(cells[:30]))
                    if len(lines) >= 400:
                        break
                if lines:
                    hierarchy.append({
                        'title': f"{base_title} - {sheet.name}",
                        'content': lines,
                        'images': [],
                        'subtopics': []
                    })
            return hierarchy

    except Exception as e:
        logger.warning(f"Spreadsheet extraction failed for {file_name}: {e}")

    return hierarchy

def extract_content_from_text_file(file_bytes, file_name='document.txt'):
    """Extract plain text/markdown/log-like files into a single topic."""
    decoded = None
    for enc in ('utf-8-sig', 'utf-16', 'latin-1'):
        try:
            decoded = file_bytes.decode(enc)
            break
        except Exception:
            continue
    if decoded is None:
        decoded = file_bytes.decode('utf-8', errors='ignore')

    lines = [ln.strip() for ln in decoded.splitlines() if ln.strip()]
    if not lines:
        return []

    title = os.path.splitext(os.path.basename(file_name or 'document'))[0] or 'Document'
    return [{
        'title': title,
        'content': lines[:600],
        'images': [],
        'subtopics': []
    }]

@app.route('/assistant', methods=['GET', 'POST'])
def assistant():
    """AI Assistant entry point: generate notes from user instruction and optional seeds.

    Form fields (POST):
    - instruction: str (required)
    - assistant_urls: str (optional, newline-separated URLs)
    - assistant_text: str (optional free text)
    Behavior:
    - Build initial topics from URLs and/or text if provided.
    - If no seeds provided, create a minimal placeholder topic using the instruction.
    - Invoke ai_edit_notes internally to generate full notes.
    - Persist to session and redirect to review.
    """
    if request.method == 'GET':
        # Reuse homepage which now contains the AI Assistant section
        return redirect(url_for('index'))

    instruction = (request.form.get('instruction') or '').strip()

    if not instruction:
        return render_template('error.html', message="Please provide an instruction for the AI Assistant."), 400

    # Create a minimal starter topic using the instruction
    topics = [{
        'title': instruction[:80] if instruction else 'Notes',
        'content': [f"Generate well-structured study notes for: {instruction}"],
        'images': [],
        'subtopics': []
    }]

    # Call the AI edit endpoint internally to generate notes according to instruction
    try:
        payload = {'topics': topics, 'instruction': instruction, 'provider': 'auto'}
        with app.test_request_context(json=payload):
            resp = ai_edit_notes()
        ai_topics = None
        if isinstance(resp, tuple):
            data, code = resp
            if code == 200 and hasattr(data, 'get_json'):
                out = data.get_json()  # type: ignore
                ai_topics = (out.get('ai_result') or out.get('topics')) if isinstance(out, dict) else None
        elif hasattr(resp, 'get_json'):
            out = resp.get_json()  # type: ignore
            ai_topics = (out.get('ai_result') or out.get('topics')) if isinstance(out, dict) else None
        final_topics = ai_topics if isinstance(ai_topics, list) and ai_topics else topics
    except Exception as e:
        logger.warning(f"assistant: AI generation failed, using seeds. Error: {e}")
        final_topics = topics

    # Persist and redirect to review
    content_id = str(datetime.now().timestamp())
    content_storage = session.get('content_storage', {})
    content_storage[content_id] = _ensure_topic_dicts(final_topics)
    session['content_storage'] = content_storage
    _save_content_backup(content_id, content_storage[content_id])
    return redirect(url_for('review_notes', content_id=content_id, intro='typing'))

@app.route('/select_titles/<content_id>', methods=['GET', 'POST'])
def select_titles(content_id):
    # Duplicate removed earlier; keep first definition only.
    content_storage = session.get('content_storage', {})
    full_content = content_storage.get(content_id)
    if not full_content:
        # Try restore from backup
        restored = _load_content_backup(content_id)
        if restored:
            content_storage[content_id] = restored
            session['content_storage'] = content_storage
            full_content = restored
        else:
            # Fall back to the latest available backup so the user can still continue.
            latest_id, latest_content = _load_latest_content_backup()
            if latest_id and latest_content:
                content_storage[latest_id] = latest_content
                session['content_storage'] = content_storage
                if latest_id != content_id:
                    return redirect(url_for('select_titles', content_id=latest_id))
                full_content = latest_content
            else:
                return render_template('error.html', message="Content not found. It might have expired."), 404
    # Normalize structure to avoid string entries
    full_content = _ensure_topic_dicts(full_content)
    if request.method == 'POST':
        action = request.form.get('action')
        if action == 'edit_full':
            return redirect(url_for('edit_notes', content_id=content_id))
        selected_titles = request.form.getlist('selected_titles')  # preserves DOM order
        # Preserve the selected order and map to topics by first unused match
        filtered_content = []
        used = set()
        title_to_indices = {}
        for idx, topic in enumerate(full_content):
            t = (topic.get('title') or '').strip()
            title_to_indices.setdefault(t, []).append(idx)
        for st in selected_titles:
            lst = title_to_indices.get(st, [])
            # pick first unused index
            pick = None
            for i in lst:
                if i not in used:
                    pick = i
                    break
            if pick is not None:
                used.add(pick)
                filtered_content.append(full_content[pick])
        if not filtered_content and selected_titles:
            logger.warning("Filtering resulted in empty content, but titles were selected. Falling back to full content for review.")
            filtered_content = full_content
        content_storage[content_id] = filtered_content
        session['content_storage'] = content_storage
        return redirect(url_for('review_notes', content_id=content_id, intro='typing'))
    titles = []
    try:
        for topic in full_content:
            if isinstance(topic, dict):
                t = str(topic.get('title') or '').strip()
                if t and t != '•' and len(t) > 1:
                    titles.append(t)
    except Exception:
        pass
    return render_template('select_titles.html', titles=titles, content_id=content_id)

@app.route('/select_titles', methods=['GET'])
def select_titles_latest():
    """Route alias that redirects to the latest available content id."""
    content_storage = session.get('content_storage', {})
    if isinstance(content_storage, dict) and content_storage:
        # Prefer the latest inserted item in current session.
        latest_id = next(reversed(content_storage))
        return redirect(url_for('select_titles', content_id=latest_id))

    latest_id, latest_content = _load_latest_content_backup()
    if latest_id and latest_content:
        content_storage = session.get('content_storage', {})
        content_storage[latest_id] = latest_content
        session['content_storage'] = content_storage
        return redirect(url_for('select_titles', content_id=latest_id))

    return render_template('error.html', message="No recent content found. Please upload or generate notes first."), 404

@app.route('/view_diagrams/<content_id>', methods=['GET'])
def view_diagrams(content_id):
    """Display extracted diagrams from uploaded PDFs."""
    diagrams_storage = session.get('diagrams_storage', {})
    diagrams = diagrams_storage.get(content_id, [])
    
    if not diagrams:
        return render_template('error.html', message="No diagrams found for this content."), 404
    
    return render_template('view_diagrams.html', diagrams=diagrams, content_id=content_id)

@app.route('/download_diagram/<filename>', methods=['GET'])
def download_diagram(filename):
    """Download a specific diagram image."""
    try:
        return send_from_directory(app.config['IMAGE_FOLDER'], filename, as_attachment=True)
    except Exception as e:
        logger.error(f"Error downloading diagram {filename}: {e}")
        return render_template('error.html', message="Diagram not found."), 404

@app.route('/view_tables/<content_id>', methods=['GET'])
def view_tables(content_id):
    """Display extracted tables from uploaded PDFs."""
    tables_storage = session.get('tables_storage', {})
    tables = tables_storage.get(content_id, [])
    
    if not tables:
        return render_template('error.html', message="No tables found for this content."), 404
    
    return render_template('view_tables.html', tables=tables, content_id=content_id)

@app.route('/export_table/<content_id>/<int:table_index>', methods=['GET'])
def export_table(content_id, table_index):
    """Export a specific table as CSV."""
    tables_storage = session.get('tables_storage', {})
    tables = tables_storage.get(content_id, [])
    
    if table_index >= len(tables):
        return render_template('error.html', message="Table not found."), 404
    
    table = tables[table_index]
    csv_data = convert_table_to_csv(table['data'])
    
    # Create response with CSV content
    from io import BytesIO
    output = BytesIO()
    output.write(csv_data.encode('utf-8'))
    output.seek(0)
    
    return send_file(
        output,
        mimetype='text/csv',
        as_attachment=True,
        download_name=f'table_page{table["page"]}.csv'
    )

def convert_table_to_csv(table_data):
    """Convert table data to CSV format."""
    import csv
    from io import StringIO
    
    output = StringIO()
    writer = csv.writer(output)
    
    for row in table_data:
        writer.writerow(row)
    
    return output.getvalue()

# (Duplicate download_pdf removed)

# (Duplicate edit_notes removed)

# (Duplicate generate_and_download_pdf removed)


# (Duplicate save_edits removed)

# ----------------- Flask routes ----------------- #

# (Duplicate serve_static_image removed)


## (Duplicate upload_image removed)

# ---------------- Image removal (fixed and single definition) ---------------- #
## (Duplicate remove_image removed)

# ---------------- AI Assist Endpoint ---------------- #
## (Duplicate ai_assist removed)

# ---------------- AI Quiz Generation ---------------- #
## (Duplicate ai_quiz removed)

# ---------------- DOCX Export ---------------- #
@app.route('/export_docx/<content_id>', methods=['GET'])
def export_docx(content_id):
    """Export the current content hierarchy to a DOCX file.

    This is a simple and robust implementation that writes headings and bullet
    points without complex inline styling to avoid parser issues.
    """
    from docx import Document  # type: ignore
    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(content_id)
    if not content_hierarchy:
        # Try restore from backup
        restored = _load_content_backup(content_id)
        if restored:
            content_storage[content_id] = restored
            session['content_storage'] = content_storage
            content_hierarchy = restored
        else:
            return render_template('error.html', message="No content to export."), 404

    doc = Document()
    doc.add_heading('Lecture Notes', 0)
    # Insert a TOC field (Word will populate on open/update)
    try:
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        p = doc.add_paragraph()
        r = p.add_run('')
        fld = OxmlElement('w:fldSimple')
        fld.set(qn('w:instr'), 'TOC \\o "1-2" \\h \\z \\u')
        r._r.append(fld)
    except Exception:
        pass
    for t in content_hierarchy:
        doc.add_heading(t.get('title', 'Untitled'), level=1)
        for raw in t.get('content', []) or []:
            doc.add_paragraph(str(raw), style='List Bullet')
        for sub in t.get('subtopics', []) or []:
            st = sub.get('title') or ''
            if st:
                doc.add_heading(st, level=2)
            for raw in sub.get('content', []) or []:
                doc.add_paragraph(str(raw), style='List Bullet')

    # Save to output folder
    ts = datetime.now().strftime('%Y%m%d%H%M%S')
    out_name = f"Lecture_Notes_{ts}.docx"
    out_path = os.path.join(app.config.get('OUTPUT_FOLDER', '.'), out_name)
    try:
        doc.save(out_path)
    except Exception as e:
        logger.error(f"DOCX export failed: {e}")
        return render_template('error.html', message="Failed to generate DOCX."), 500

    return send_file(out_path, as_attachment=True)

@app.route('/customize_docx/<content_id>', methods=['GET'])
def customize_docx(content_id):
    """Show DOCX customization page"""
    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(content_id)
    if not content_hierarchy:
        restored = _load_content_backup(content_id)
        if restored:
            content_storage[content_id] = restored
            session['content_storage'] = content_storage
            content_hierarchy = restored
        else:
            return render_template('error.html', message="No content found."), 404
    
    return render_template('customize_docx.html', content_id=content_id)

@app.route('/generate_custom_docx/<content_id>', methods=['POST'])
def generate_custom_docx(content_id):
    """Generate customized DOCX based on user preferences"""
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    
    req_data = request.get_json(silent=True) or {}
    body_content_id = str(req_data.get('contentId') or '').strip()
    effective_content_id = body_content_id or content_id

    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(effective_content_id)
    if not content_hierarchy:
        restored = _load_content_backup(effective_content_id)
        if restored:
            content_storage[effective_content_id] = restored
            session['content_storage'] = content_storage
            content_hierarchy = restored
        else:
            return jsonify({'error': f'No content found for content_id={effective_content_id}'}), 404

    try:
        config = req_data
        template = config.get('template', 'professional')
        page_size = config.get('pageSize', 'letter')
        font_family = config.get('fontFamily', 'Calibri')
        font_size = int(config.get('fontSize', 11))
        heading_color = config.get('headingColor', '#000000')
        line_spacing = float(config.get('lineSpacing', 1.15))
        margin_size = config.get('marginSize', 'normal')
        doc_title = config.get('title', 'Lecture Notes - Notexia')
        author_name = config.get('author', '')
        subject = config.get('subject', '')
        keywords = config.get('keywords', '')
        features = config.get('features', {})

        # Apply template-specific behavior so selected style affects output.
        template_name = str(template or 'professional').strip().lower()
        template_preset = {
            'professional': {
                'content_mode': 'bullet',
                'center_headings': False,
                'section_prefix': False,
                'page_break_each_topic': False,
                'line_spacing': 1.15,
                'heading_delta': 6,
            },
            'minimal': {
                'content_mode': 'plain',
                'center_headings': False,
                'section_prefix': False,
                'page_break_each_topic': False,
                'line_spacing': 1.0,
                'heading_delta': 4,
            },
            'academic': {
                'content_mode': 'numbered',
                'center_headings': False,
                'section_prefix': False,
                'page_break_each_topic': False,
                'line_spacing': max(line_spacing, 1.5),
                'heading_delta': 6,
            },
            'modern': {
                'content_mode': 'bullet',
                'center_headings': True,
                'section_prefix': False,
                'page_break_each_topic': False,
                'line_spacing': max(line_spacing, 1.2),
                'heading_delta': 7,
            },
            'report': {
                'content_mode': 'numbered',
                'center_headings': False,
                'section_prefix': True,
                'page_break_each_topic': True,
                'line_spacing': max(line_spacing, 1.2),
                'heading_delta': 6,
            },
            'notebook': {
                'content_mode': 'dash',
                'center_headings': False,
                'section_prefix': False,
                'page_break_each_topic': False,
                'line_spacing': 1.25,
                'heading_delta': 5,
            },
        }.get(template_name, {
            'content_mode': 'bullet',
            'center_headings': False,
            'section_prefix': False,
            'page_break_each_topic': False,
            'line_spacing': line_spacing,
            'heading_delta': 6,
        })

        line_spacing = float(template_preset['line_spacing'])

        def _add_content_para(_doc, _text: str, _mode: str):
            txt = str(_text or '').strip()
            if not txt:
                return None
            if _mode == 'plain':
                para = _doc.add_paragraph(txt)
            elif _mode == 'numbered':
                para = _doc.add_paragraph(txt, style='List Number')
            elif _mode == 'dash':
                para = _doc.add_paragraph(f"- {txt}")
            else:
                para = _doc.add_paragraph(txt, style='List Bullet')
            return para

        # Create document
        doc = Document()
        
        # Set page margins
        sections = doc.sections
        for section in sections:
            if margin_size == 'narrow':
                section.top_margin = Inches(0.5)
                section.bottom_margin = Inches(0.5)
                section.left_margin = Inches(0.5)
                section.right_margin = Inches(0.5)
            elif margin_size == 'wide':
                section.top_margin = Inches(1.5)
                section.bottom_margin = Inches(1.5)
                section.left_margin = Inches(1.5)
                section.right_margin = Inches(1.5)
            else:  # normal
                section.top_margin = Inches(1)
                section.bottom_margin = Inches(1)
                section.left_margin = Inches(1)
                section.right_margin = Inches(1)

        # Convert hex color to RGB
        def hex_to_rgb(hex_color):
            hex_color = hex_color.lstrip('#')
            return tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))
        
        heading_rgb = hex_to_rgb(heading_color)

        # Add cover page if enabled
        if features.get('cover-page', True):
            # Title
            title = doc.add_paragraph()
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            title_run = title.add_run(doc_title)
            title_run.font.size = Pt(28)
            title_run.font.bold = True
            title_run.font.name = font_family
            title_run.font.color.rgb = RGBColor(*heading_rgb)
            
            # Spacing
            doc.add_paragraph()
            
            # Author and date
            if author_name:
                author = doc.add_paragraph()
                author.alignment = WD_ALIGN_PARAGRAPH.CENTER
                author_run = author.add_run(f"By {author_name}")
                author_run.font.size = Pt(14)
                author_run.font.name = font_family
            
            date_para = doc.add_paragraph()
            date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            date_run = date_para.add_run(datetime.now().strftime('%B %d, %Y'))
            date_run.font.size = Pt(12)
            date_run.font.name = font_family
            
            if subject:
                doc.add_paragraph()
                subject_para = doc.add_paragraph()
                subject_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                subject_run = subject_para.add_run(f"Subject: {subject}")
                subject_run.font.size = Pt(12)
                subject_run.font.name = font_family
                subject_run.font.italic = True
            
            # Page break
            doc.add_page_break()

        # Add TOC if enabled
        if features.get('toc', True):
            toc_heading = doc.add_heading('Table of Contents', level=1)
            toc_heading.runs[0].font.color.rgb = RGBColor(*heading_rgb)
            toc_heading.runs[0].font.name = font_family
            
            # Add TOC field
            paragraph = doc.add_paragraph()
            run = paragraph.add_run()
            fldChar = OxmlElement('w:fldChar')
            fldChar.set(qn('w:fldCharType'), 'begin')
            
            instrText = OxmlElement('w:instrText')
            instrText.set(qn('xml:space'), 'preserve')
            instrText.text = 'TOC \\o "1-3" \\h \\z \\u'
            
            fldChar2 = OxmlElement('w:fldChar')
            fldChar2.set(qn('w:fldCharType'), 'separate')
            fldChar3 = OxmlElement('w:fldChar')
            fldChar3.set(qn('w:fldCharType'), 'end')
            
            run._r.append(fldChar)
            run._r.append(instrText)
            run._r.append(fldChar2)
            run._r.append(fldChar3)
            
            doc.add_page_break()

        # Add content
        for idx, topic in enumerate(content_hierarchy, 1):
            # Add heading
            heading_text = str(topic.get('title', 'Untitled') or 'Untitled')
            if template_preset['section_prefix']:
                heading_text = f"Section {idx}: {heading_text}"
            heading = doc.add_heading(heading_text, level=1)
            heading.runs[0].font.color.rgb = RGBColor(*heading_rgb)
            heading.runs[0].font.name = font_family
            heading.runs[0].font.size = Pt(font_size + int(template_preset['heading_delta']))
            if template_preset['center_headings']:
                heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Add content
            content_lines = topic.get('content', [])
            if content_lines:
                for line in content_lines:
                    line_text = str(line).strip()
                    if not line_text:
                        continue

                    para = _add_content_para(doc, line_text, template_preset['content_mode'])
                    if para is None:
                        continue
                    para_format = para.paragraph_format
                    para_format.line_spacing = line_spacing
                    
                    for run in para.runs:
                        run.font.name = font_family
                        run.font.size = Pt(font_size)
            
            # Add subtopics
            for sub in topic.get('subtopics', []) or []:
                sub_title = sub.get('title')
                if sub_title:
                    sub_heading = doc.add_heading(sub_title, level=2)
                    sub_heading.runs[0].font.color.rgb = RGBColor(*heading_rgb)
                    sub_heading.runs[0].font.name = font_family
                    sub_heading.runs[0].font.size = Pt(font_size + 4)
                    if template_preset['center_headings']:
                        sub_heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
                
                for line in sub.get('content', []) or []:
                    line_text = str(line).strip()
                    if not line_text:
                        continue

                    para = _add_content_para(doc, line_text, template_preset['content_mode'])
                    if para is None:
                        continue
                    para_format = para.paragraph_format
                    para_format.line_spacing = line_spacing
                    
                    for run in para.runs:
                        run.font.name = font_family
                        run.font.size = Pt(font_size)
            
            # Add spacing between topics
            doc.add_paragraph()
            if template_preset['page_break_each_topic'] and idx < len(content_hierarchy):
                doc.add_page_break()

        # Add header if enabled
        if features.get('header', True):
            section = doc.sections[0]
            header = section.header
            header_para = header.paragraphs[0]
            header_para.text = doc_title
            header_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in header_para.runs:
                run.font.size = Pt(9)
                run.font.name = font_family
                run.font.color.rgb = RGBColor(100, 100, 100)

        # Add footer if enabled
        if features.get('footer', True):
            section = doc.sections[0]
            footer = section.footer
            footer_para = footer.paragraphs[0]
            footer_para.text = "Notexia - Smart Study Notes with AI"
            footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in footer_para.runs:
                run.font.size = Pt(9)
                run.font.name = font_family
                run.font.color.rgb = RGBColor(100, 100, 100)

        # Set document properties
        core_props = doc.core_properties
        core_props.title = doc_title
        if author_name:
            core_props.author = author_name
        if subject:
            core_props.subject = subject
        if keywords:
            core_props.keywords = keywords

        # Save document
        ts = datetime.now().strftime('%Y%m%d%H%M%S')
        out_name = f"Notexia_Document_{ts}.docx"
        out_path = os.path.join(app.config.get('OUTPUT_FOLDER', '.'), out_name)
        doc.save(out_path)

        mode = (request.args.get('mode') or '').strip().lower()
        if mode == 'json':
            file_url = url_for('serve_output_file', filename=out_name, _external=True)
            return jsonify({
                'ok': True,
                'filename': out_name,
                'file_url': file_url,
            })

        return send_file(out_path, as_attachment=True, download_name=out_name)

    except Exception as e:
        logger.error(f"Custom DOCX generation failed: {e}", exc_info=True)
        return jsonify({'error': str(e)}), 500

@app.route('/customize_pptx/<content_id>', methods=['GET'])
def customize_pptx(content_id):
    """Show PPTX customization page"""
    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(content_id)
    if not content_hierarchy:
        restored = _load_content_backup(content_id)
        if restored:
            content_storage[content_id] = restored
            session['content_storage'] = content_storage
            content_hierarchy = restored
        else:
            return render_template('error.html', message="No content found."), 404
    
    return render_template('customize_pptx.html', content_id=content_id)

@app.route('/generate_custom_pptx/<content_id>', methods=['POST'])
def generate_custom_pptx(content_id):
    """Generate customized PPTX based on user preferences"""
    req_data = request.get_json(silent=True) or {}
    body_content_id = str(req_data.get('contentId') or '').strip()
    effective_content_id = body_content_id or content_id

    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(effective_content_id)
    if not content_hierarchy:
        restored = _load_content_backup(effective_content_id)
        if restored:
            content_storage[effective_content_id] = restored
            session['content_storage'] = content_storage
            content_hierarchy = restored
        else:
            return jsonify({'error': f'No content found for content_id={effective_content_id}'}), 404

    try:
        from pptx.util import Inches, Pt
        from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
        from pptx.dml.color import RGBColor
        from pptx.enum.shapes import MSO_SHAPE
        
        config = req_data
        template = config.get('template', 'professional')
        slide_size = config.get('slideSize', 'widescreen')
        font_family = config.get('fontFamily', 'Calibri')
        font_size = int(config.get('fontSize', 18))
        primary_color = config.get('primaryColor', '#000000')
        title_text = config.get('title', 'Lecture Notes - Notexia')
        author_text = config.get('author', '')
        features = config.get('features', {})

        # Create presentation with custom settings
        prs = Presentation()
        
        # Set slide size
        if slide_size == 'widescreen':
            prs.slide_width = Inches(10)
            prs.slide_height = Inches(7.5)
        elif slide_size == 'standard':
            prs.slide_width = Inches(10)
            prs.slide_height = Inches(7.5)
        elif slide_size == 'a4':
            prs.slide_width = Inches(11.69)
            prs.slide_height = Inches(8.27)

        # Convert hex color to RGB
        def hex_to_rgb(hex_color):
            hex_color = hex_color.lstrip('#')
            return tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))
        
        primary_rgb = hex_to_rgb(primary_color)

        # Font mapping
        font_map = {
            'calibri': 'Calibri',
            'arial': 'Arial',
            'times': 'Times New Roman',
            'georgia': 'Georgia',
            'helvetica': 'Helvetica'
        }
        selected_font = font_map.get(font_family, 'Calibri')

        # Add cover slide if enabled
        if features.get('cover-slide', True):
            title_slide_layout = prs.slide_layouts[6]  # Blank layout
            title_slide = prs.slides.add_slide(title_slide_layout)
            
            # Add gradient background
            background = title_slide.background
            fill = background.fill
            fill.gradient()
            fill.gradient_angle = 135
            fill.gradient_stops[0].color.rgb = RGBColor(*primary_rgb)
            fill.gradient_stops[1].color.rgb = RGBColor(
                min(primary_rgb[0] + 67, 255),
                min(primary_rgb[1] + 67, 255),
                min(primary_rgb[2] + 67, 255)
            )
            
            # Add decorative shape
            shape = title_slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(2), Inches(2.5), Inches(6), Inches(2.5)
            )
            shape.fill.solid()
            shape.fill.fore_color.rgb = RGBColor(255, 255, 255)
            shape.line.fill.background()
            shape.shadow.inherit = False
            
            # Add title text
            title_box = title_slide.shapes.add_textbox(Inches(2.2), Inches(2.8), Inches(5.6), Inches(1))
            title_frame = title_box.text_frame
            title_frame.text = title_text
            title_para = title_frame.paragraphs[0]
            title_para.alignment = PP_ALIGN.CENTER
            title_para.font.size = Pt(36)
            title_para.font.bold = True
            title_para.font.name = selected_font
            title_para.font.color.rgb = RGBColor(*primary_rgb)
            
            # Add subtitle/date
            subtitle_box = title_slide.shapes.add_textbox(Inches(2.2), Inches(4), Inches(5.6), Inches(0.8))
            subtitle_frame = subtitle_box.text_frame
            if author_text:
                subtitle_frame.text = f"By {author_text}\n{datetime.now().strftime('%B %d, %Y')}"
            else:
                subtitle_frame.text = datetime.now().strftime('%B %d, %Y')
            subtitle_para = subtitle_frame.paragraphs[0]
            subtitle_para.alignment = PP_ALIGN.CENTER
            subtitle_para.font.size = Pt(14)
            subtitle_para.font.name = selected_font
            subtitle_para.font.color.rgb = RGBColor(100, 100, 100)

        # Add TOC if enabled
        if features.get('toc', True):
            toc_layout = prs.slide_layouts[6]
            toc_slide = prs.slides.add_slide(toc_layout)
            
            # White background
            background = toc_slide.background
            fill = background.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor(255, 255, 255)
            
            # Add header
            header_shape = toc_slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(0), Inches(0), Inches(10), Inches(1.2)
            )
            header_fill = header_shape.fill
            header_fill.gradient()
            header_fill.gradient_angle = 135
            header_fill.gradient_stops[0].color.rgb = RGBColor(*primary_rgb)
            header_fill.gradient_stops[1].color.rgb = RGBColor(
                min(primary_rgb[0] + 67, 255),
                min(primary_rgb[1] + 67, 255),
                min(primary_rgb[2] + 67, 255)
            )
            header_shape.line.fill.background()
            
            # Add title
            title_box = toc_slide.shapes.add_textbox(Inches(0.5), Inches(0.35), Inches(9), Inches(0.6))
            title_frame = title_box.text_frame
            title_frame.text = "Table of Contents"
            title_para = title_frame.paragraphs[0]
            title_para.font.size = Pt(32)
            title_para.font.bold = True
            title_para.font.name = selected_font
            title_para.font.color.rgb = RGBColor(255, 255, 255)
            
            # Add TOC content
            content_box = toc_slide.shapes.add_textbox(Inches(1.5), Inches(1.8), Inches(7), Inches(5))
            tf = content_box.text_frame
            tf.word_wrap = True
            
            for idx, topic in enumerate(content_hierarchy, 1):
                p = tf.add_paragraph() if idx > 1 else tf.paragraphs[0]
                p.text = f"{idx}. {topic.get('title', 'Untitled')}"
                p.font.size = Pt(font_size)
                p.font.name = selected_font
                p.font.color.rgb = RGBColor(51, 51, 51)
                p.space_before = Pt(8)

        # Add content slides based on template
        for idx, topic in enumerate(content_hierarchy, 1):
            slide_layout = prs.slide_layouts[6]
            slide = prs.slides.add_slide(slide_layout)
            
            # White background
            background = slide.background
            fill = background.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor(255, 255, 255)
            
            # Add header with gradient
            header_shape = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(0), Inches(0), Inches(10), Inches(1)
            )
            header_fill = header_shape.fill
            header_fill.gradient()
            header_fill.gradient_angle = 135
            header_fill.gradient_stops[0].color.rgb = RGBColor(*primary_rgb)
            header_fill.gradient_stops[1].color.rgb = RGBColor(
                min(primary_rgb[0] + 67, 255),
                min(primary_rgb[1] + 67, 255),
                min(primary_rgb[2] + 67, 255)
            )
            header_shape.line.fill.background()
            
            # Add title
            title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(8.5), Inches(0.5))
            title_frame = title_box.text_frame
            title_frame.text = topic.get('title', 'Untitled')
            title_para = title_frame.paragraphs[0]
            title_para.font.size = Pt(28)
            title_para.font.bold = True
            title_para.font.name = selected_font
            title_para.font.color.rgb = RGBColor(255, 255, 255)
            
            # Add slide number if enabled
            if features.get('slide-numbers', True):
                num_box = slide.shapes.add_textbox(Inches(9), Inches(0.3), Inches(0.5), Inches(0.5))
                num_frame = num_box.text_frame
                num_frame.text = str(idx)
                num_para = num_frame.paragraphs[0]
                num_para.alignment = PP_ALIGN.CENTER
                num_para.font.size = Pt(16)
                num_para.font.bold = True
                num_para.font.name = selected_font
                num_para.font.color.rgb = RGBColor(255, 255, 255)
            
            # Add content
            content_lines = topic.get('content', [])
            if content_lines:
                content_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.5), Inches(8.4), Inches(5.5))
                tf = content_box.text_frame
                tf.word_wrap = True
                
                for line_idx, line in enumerate(content_lines[:12]):
                    line_text = str(line).strip()
                    if not line_text:
                        continue
                        
                    p = tf.add_paragraph() if line_idx > 0 else tf.paragraphs[0]
                    p.text = f"• {line_text}"
                    p.font.size = Pt(font_size)
                    p.font.name = selected_font
                    p.font.color.rgb = RGBColor(51, 51, 51)
                    p.space_before = Pt(6)
                    p.level = 0
            
            # Add footer if enabled
            if features.get('footer', True):
                footer_box = slide.shapes.add_textbox(Inches(0.5), Inches(7), Inches(9), Inches(0.3))
                footer_frame = footer_box.text_frame
                footer_frame.text = "Notexia - Smart Study Notes with AI"
                footer_para = footer_frame.paragraphs[0]
                footer_para.alignment = PP_ALIGN.CENTER
                footer_para.font.size = Pt(10)
                footer_para.font.name = selected_font
                footer_para.font.color.rgb = RGBColor(150, 150, 150)

        # Save presentation
        ts = datetime.now().strftime('%Y%m%d%H%M%S')
        out_name = f"Notexia_Presentation_{ts}.pptx"
        out_path = os.path.join(app.config.get('OUTPUT_FOLDER', '.'), out_name)
        prs.save(out_path)

        # Optional JSON mode used by the Customize UI to launch desktop PowerPoint.
        # Default behavior remains direct file download.
        mode = (request.args.get('mode') or '').strip().lower()
        if mode == 'json':
            file_url = url_for('serve_output_file', filename=out_name, _external=True)
            return jsonify({
                'ok': True,
                'filename': out_name,
                'file_url': file_url,
            })

        return send_file(out_path, as_attachment=True, download_name=out_name)

    except Exception as e:
        logger.error(f"Custom PPTX generation failed: {e}", exc_info=True)
        return jsonify({'error': str(e)}), 500

@app.route('/export_pptx/<content_id>', methods=['GET'])
def export_pptx(content_id):
    """Export the current content hierarchy to a PPTX presentation.

    Produces one or more slides per topic:
    - Title and content bullets (chunked if many lines)
    - Subtopics become additional slides with their own bullets
    Images are not embedded in this first version to keep export robust.
    """
    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(content_id)
    if not content_hierarchy:
        # Try restore from backup
        restored = _load_content_backup(content_id)
        if restored:
            content_storage[content_id] = restored
            session['content_storage'] = content_storage
            content_hierarchy = restored
        else:
            return render_template('error.html', message="No content to export."), 404

    try:
        prs = Presentation()
        # Title slide
        title_slide_layout = prs.slide_layouts[0]
        s = prs.slides.add_slide(title_slide_layout)
        s.shapes.title.text = "Lecture Notes"
        try:
            s.placeholders[1].text = datetime.now().strftime('%Y-%m-%d %H:%M')
        except Exception:
            pass

        # Helper to add a Title+Content slide
        def add_topic_slide(title: str, lines: list[str]):
            layout = prs.slide_layouts[1]  # Title and Content
            slide = prs.slides.add_slide(layout)
            try:
                slide.shapes.title.text = title or 'Untitled'
            except Exception:
                pass
            try:
                body = slide.shapes.placeholders[1]
                tf = body.text_frame
                tf.clear()
                first = True
                for ln in (lines or []):
                    txt = str(ln).strip()
                    if not txt:
                        continue
                    if first:
                        tf.text = txt
                        first = False
                    else:
                        p = tf.add_paragraph()
                        p.text = txt
                        p.level = 0
            except Exception:
                pass

        # Chunk content to avoid overly long slides
        def chunk(lst, n):
            buf = []
            for x in lst:
                buf.append(x)
                if len(buf) >= n:
                    yield buf
                    buf = []
            if buf:
                yield buf

        for topic in content_hierarchy:
            title = str(topic.get('title') or 'Untitled')
            content_lines = [str(x) for x in (topic.get('content') or [])]
            # Limit bullets per slide (e.g., 10)
            for group in chunk(content_lines, 10):
                add_topic_slide(title, group)
                # After the first group, subsequent groups can use a shorter continued title
                title = f"{title} (cont.)"
            # Subtopics
            for sub in (topic.get('subtopics') or []):
                stitle = str(sub.get('title') or '').strip() or f"{title} – Subtopic"
                slines = [str(x) for x in (sub.get('content') or [])]
                for group in chunk(slines, 10):
                    add_topic_slide(stitle, group)
                    stitle = f"{stitle} (cont.)"

        # Save to output folder
        ts = datetime.now().strftime('%Y%m%d%H%M%S')
        out_name = f"Lecture_Notes_{ts}.pptx"
        out_path = os.path.join(app.config.get('OUTPUT_FOLDER', '.'), out_name)
        prs.save(out_path)
        return send_file(out_path, as_attachment=True, download_name=os.path.basename(out_path), mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation')
    except Exception as e:
        logger.error(f"PPTX export failed: {e}")
        return render_template('error.html', message="Failed to generate PPTX."), 500


@app.route('/output/<filename>', methods=['GET'])
def serve_output_file(filename):
    """Serve generated files from OUTPUT_FOLDER for browser/desktop-app handoff."""
    safe_name = secure_filename(filename or '')
    if not safe_name or safe_name != filename:
        return jsonify({'error': 'Invalid filename'}), 400

    full_path = os.path.join(app.config['OUTPUT_FOLDER'], safe_name)
    if not os.path.exists(full_path):
        return jsonify({'error': 'File not found'}), 404

    return send_from_directory(app.config['OUTPUT_FOLDER'], safe_name, as_attachment=False)


@app.route('/open_with_powerpoint', methods=['POST'])
def open_with_powerpoint():
    """Open a generated PPT/PPTX file with the locally installed desktop app."""
    data = request.get_json(silent=True) or {}
    filename = str(data.get('filename') or '').strip()
    safe_name = secure_filename(filename)
    if not safe_name or safe_name != filename:
        return jsonify({'ok': False, 'error': 'Invalid filename'}), 400
    if not safe_name.lower().endswith(('.ppt', '.pptx')):
        return jsonify({'ok': False, 'error': 'Only .ppt/.pptx can be opened'}), 400

    output_dir = os.path.abspath(app.config['OUTPUT_FOLDER'])
    file_path = os.path.abspath(os.path.join(output_dir, safe_name))
    if not file_path.startswith(output_dir + os.sep):
        return jsonify({'ok': False, 'error': 'Invalid path'}), 400
    if not os.path.exists(file_path):
        return jsonify({'ok': False, 'error': 'File not found'}), 404

    try:
        if os.name == 'nt':
            # 1) Default file association (works for most setups)
            startfile = getattr(os, 'startfile', None)
            if callable(startfile):
                try:
                    startfile(file_path)  # type: ignore[misc]
                    return jsonify({'ok': True, 'method': 'os.startfile', 'file': safe_name})
                except Exception:
                    logger.warning('os.startfile failed for %s', file_path, exc_info=True)

            # 2) Explicit POWERPNT.EXE launch (helps older installs like Office 2013)
            def _find_powerpoint_exe():
                candidates = []
                pf = os.environ.get('ProgramFiles', r'C:\Program Files')
                pfx86 = os.environ.get('ProgramFiles(x86)', r'C:\Program Files (x86)')
                office_versions = ['Office19', 'Office18', 'Office17', 'Office16', 'Office15', 'Office14', 'Office12']

                for base in (pf, pfx86):
                    for root in ('Microsoft Office', 'Microsoft Office\root'):
                        for ver in office_versions:
                            candidates.append(os.path.join(base, root, ver, 'POWERPNT.EXE'))

                # Probe App Paths registry if available.
                try:
                    import winreg  # type: ignore
                    reg_paths = [
                        (winreg.HKEY_LOCAL_MACHINE, r'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE'),
                        (winreg.HKEY_CURRENT_USER, r'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE'),
                        (winreg.HKEY_LOCAL_MACHINE, r'SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE'),
                    ]
                    for hive, key_path in reg_paths:
                        try:
                            with winreg.OpenKey(hive, key_path) as k:
                                exe_path, _ = winreg.QueryValueEx(k, None)
                                if exe_path:
                                    candidates.insert(0, exe_path)
                        except Exception:
                            continue
                except Exception:
                    pass

                seen = set()
                for c in candidates:
                    if not c:
                        continue
                    n = os.path.normpath(c)
                    if n.lower() in seen:
                        continue
                    seen.add(n.lower())
                    if os.path.exists(n):
                        return n
                return None

            ppt_exe = _find_powerpoint_exe()
            if ppt_exe:
                try:
                    subprocess.Popen([ppt_exe, file_path], close_fds=True)
                    return jsonify({'ok': True, 'method': 'powerpnt-exe', 'file': safe_name, 'exe': ppt_exe})
                except Exception:
                    logger.warning('Explicit POWERPNT.EXE launch failed for %s', file_path, exc_info=True)

            # 3) Shell start as a final Windows fallback.
            subprocess.Popen(['cmd', '/c', 'start', '', file_path], close_fds=True)
            return jsonify({'ok': True, 'method': 'cmd-start', 'file': safe_name})

        if shutil.which('open'):
            subprocess.Popen(['open', file_path], close_fds=True)
            return jsonify({'ok': True, 'method': 'open', 'file': safe_name})
        if shutil.which('xdg-open'):
            subprocess.Popen(['xdg-open', file_path], close_fds=True)
            return jsonify({'ok': True, 'method': 'xdg-open', 'file': safe_name})

        return jsonify({'ok': False, 'error': 'No desktop opener found'}), 501
    except Exception as e:
        logger.exception('open_with_powerpoint failed')
        return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/open_with_word', methods=['POST'])
def open_with_word():
    """Open a generated DOC/DOCX file with locally installed Microsoft Word."""
    data = request.get_json(silent=True) or {}
    filename = str(data.get('filename') or '').strip()
    safe_name = secure_filename(filename)
    if not safe_name or safe_name != filename:
        return jsonify({'ok': False, 'error': 'Invalid filename'}), 400
    if not safe_name.lower().endswith(('.doc', '.docx')):
        return jsonify({'ok': False, 'error': 'Only .doc/.docx can be opened'}), 400

    output_dir = os.path.abspath(app.config['OUTPUT_FOLDER'])
    file_path = os.path.abspath(os.path.join(output_dir, safe_name))
    if not file_path.startswith(output_dir + os.sep):
        return jsonify({'ok': False, 'error': 'Invalid path'}), 400
    if not os.path.exists(file_path):
        return jsonify({'ok': False, 'error': 'File not found'}), 404

    try:
        if os.name == 'nt':
            startfile = getattr(os, 'startfile', None)
            if callable(startfile):
                try:
                    startfile(file_path)  # type: ignore[misc]
                    return jsonify({'ok': True, 'method': 'os.startfile', 'file': safe_name})
                except Exception:
                    logger.warning('os.startfile failed for %s', file_path, exc_info=True)

            def _find_word_exe():
                candidates = []
                pf = os.environ.get('ProgramFiles', r'C:\Program Files')
                pfx86 = os.environ.get('ProgramFiles(x86)', r'C:\Program Files (x86)')
                office_versions = ['Office19', 'Office18', 'Office17', 'Office16', 'Office15', 'Office14', 'Office12']

                for base in (pf, pfx86):
                    for root in ('Microsoft Office', 'Microsoft Office\\root'):
                        for ver in office_versions:
                            candidates.append(os.path.join(base, root, ver, 'WINWORD.EXE'))

                try:
                    import winreg  # type: ignore
                    reg_paths = [
                        (winreg.HKEY_LOCAL_MACHINE, r'SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\WINWORD.EXE'),
                        (winreg.HKEY_CURRENT_USER, r'SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\WINWORD.EXE'),
                        (winreg.HKEY_LOCAL_MACHINE, r'SOFTWARE\\WOW6432Node\\Microsoft\\Windows\\CurrentVersion\\App Paths\\WINWORD.EXE'),
                    ]
                    for hive, key_path in reg_paths:
                        try:
                            with winreg.OpenKey(hive, key_path) as k:
                                exe_path, _ = winreg.QueryValueEx(k, None)
                                if exe_path:
                                    candidates.insert(0, exe_path)
                        except Exception:
                            continue
                except Exception:
                    pass

                seen = set()
                for c in candidates:
                    if not c:
                        continue
                    n = os.path.normpath(c)
                    if n.lower() in seen:
                        continue
                    seen.add(n.lower())
                    if os.path.exists(n):
                        return n
                return None

            word_exe = _find_word_exe()
            if word_exe:
                try:
                    subprocess.Popen([word_exe, file_path], close_fds=True)
                    return jsonify({'ok': True, 'method': 'winword-exe', 'file': safe_name, 'exe': word_exe})
                except Exception:
                    logger.warning('Explicit WINWORD.EXE launch failed for %s', file_path, exc_info=True)

            subprocess.Popen(['cmd', '/c', 'start', '', file_path], close_fds=True)
            return jsonify({'ok': True, 'method': 'cmd-start', 'file': safe_name})

        if shutil.which('open'):
            subprocess.Popen(['open', file_path], close_fds=True)
            return jsonify({'ok': True, 'method': 'open', 'file': safe_name})
        if shutil.which('xdg-open'):
            subprocess.Popen(['xdg-open', file_path], close_fds=True)
            return jsonify({'ok': True, 'method': 'xdg-open', 'file': safe_name})

        return jsonify({'ok': False, 'error': 'No desktop opener found'}), 501
    except Exception as e:
        logger.exception('open_with_word failed')
        return jsonify({'ok': False, 'error': str(e)}), 500

def _download_image_if_needed(img_ref, dest_folder):
    """If img_ref is a URL, download and save; return local path. If it's a local path, return as-is."""
    if isinstance(img_ref, str) and img_ref.startswith('data:'):
        # Handle data URL (e.g., data:image/png;base64,XXXX)
        try:
            header, b64data = img_ref.split(',', 1)
            # determine extension
            ext = 'png'
            if 'image/jpeg' in header: ext = 'jpg'
            elif 'image/jpg' in header: ext = 'jpg'
            elif 'image/gif' in header: ext = 'gif'
            elif 'image/webp' in header: ext = 'webp'
            elif 'image/png' in header: ext = 'png'
            # decode base64
            import base64
            binary = base64.b64decode(b64data)
            filename = secure_filename(f"img_{int(datetime.now().timestamp()*1000)}.{ext}")
            path = os.path.join(dest_folder, filename)
            with open(path, 'wb') as f:
                f.write(binary)
            logger.info(f"Saved image from data URL to {path}")
            return path
        except Exception as e:
            logger.error(f"Failed to decode data URL image: {e}")
            return None
    if isinstance(img_ref, str) and (img_ref.startswith("http") or img_ref.startswith("//")):
        # Normalize protocol-relative URLs
        if img_ref.startswith("//"):
            img_ref = "https:" + img_ref
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36'
        }
        try:
            resp = requests.get(img_ref, timeout=12, headers=headers, stream=True)
            resp.raise_for_status()
            # Try to infer extension from Content-Type
            ctype = resp.headers.get('Content-Type', '').lower()
            ext = None
            if 'png' in ctype:
                ext = 'png'
            elif 'jpeg' in ctype or 'jpg' in ctype:
                ext = 'jpg'
            elif 'gif' in ctype:
                ext = 'gif'
            # Read a bit of the content to help detect type if needed
            content = resp.content
            if not ext:
                try:
                    import imghdr
                    kind = imghdr.what(None, h=content)
                    if kind:
                        ext = 'jpg' if kind == 'jpeg' else kind
                except Exception:
                    ext = None

            if not ext:
                ext = 'jpg'  # fallback

            filename = secure_filename(f"img_{int(datetime.now().timestamp()*1000)}.{ext}")
            path = os.path.join(dest_folder, filename)
            with open(path, 'wb') as f:
                f.write(content)
            logger.info(f"Downloaded image to {path} from {img_ref}")
            return path
        except Exception as e:
            logger.error(f"Image download failed for {img_ref}: {e}")
            return None
    else:
        # Handle local images (passed as just the filename)
        if img_ref:
            path = os.path.join(dest_folder, os.path.basename(img_ref)) # basename is for safety
            if os.path.exists(path):
                logger.info(f"Using local image for PDF: {path}")
                return path
        
        logger.error(f"Local image for PDF not found: {img_ref}")
        return None

def _make_centered_image_flowable(img_path, max_w=4*inch, max_h=3*inch, caption=None):
    """Return a KeepTogether(Image, caption) flowable sequence for centered image + caption."""
    try:
        if not img_path or not os.path.exists(img_path):
            logger.error(f"Image path invalid or not found: {img_path}")
            return None

        # --- Process image to add a white background if it's transparent ---
        processed_path = img_path
        try:
            pil_img = PILImage.open(img_path)
            if pil_img.mode in ('RGBA', 'LA') or (pil_img.mode == 'P' and 'transparency' in pil_img.info):
                bg = PILImage.new("RGB", pil_img.size, (255, 255, 255))
                bg.paste(pil_img, (0, 0), pil_img.convert('RGBA'))
                
                # Save to a new path to avoid overwriting original
                name, ext = os.path.splitext(os.path.basename(img_path))
                new_filename = f"{name}_processed.png"
                processed_path = os.path.join(os.path.dirname(img_path), new_filename)
                bg.save(processed_path, format='PNG')
                logger.info(f"Processed transparent image and saved to {processed_path}")
        except Exception as e:
            logger.error(f"Could not process image {img_path} for transparency: {e}")
            # Continue with the original image if processing fails
            processed_path = img_path
        # --- End of image processing ---

        img = Image(processed_path)
        img._restrictSize(max_w, max_h)
        elems = [Spacer(1, 0.05*inch), img]
        if caption:
            cap_style = ParagraphStyle('cap', fontSize=10, textColor=colors.HexColor("#555555"), alignment=1, italic=True)
            elems.append(Spacer(1, 0.05*inch))
            elems.append(Paragraph(caption, cap_style))
        return KeepTogether(elems)
    except Exception as e:
        logger.error(f"Error creating image flowable for {img_path}: {e}")
        return None

# ----------------- Main PDF generation (beautiful) ----------------- #
def generate_pdf_rich(content_hierarchy):
    """Generate a modern, styled PDF (cover, toc, sections, images, header/footer)."""
    timestamp = datetime.now().strftime('%Y%m%d%H%M%S')
    output_filename = f"Lecture_Notes_{timestamp}.pdf"
    output_path = os.path.join(app.config.get('OUTPUT_FOLDER', '.'), output_filename)
    doc = SimpleDocTemplate(output_path, pagesize=letter, rightMargin=0.75*inch, leftMargin=0.75*inch, topMargin=1*inch, bottomMargin=0.9*inch)
    story = []
    width, _ = letter
    styles = getSampleStyleSheet()
    # Theme-aware colors - Black and gradient theme
    try:
        theme = (session.get('settings', {}) or {}).get('pdf_theme') or 'modern'
    except Exception:
        theme = 'modern'
    brand = colors.black
    accent1 = colors.HexColor("#434343")
    accent_light = colors.HexColor("#999999")
    
    # Enhanced professional styles
    cover_title_style = ParagraphStyle(
        'CoverTitle', 
        fontSize=48, 
        alignment=1, 
        textColor=colors.black, 
        leading=54, 
        fontName='Helvetica-Bold',
        spaceAfter=24
    )
    cover_subtitle_style = ParagraphStyle(
        'CoverSubtitle', 
        fontSize=16, 
        alignment=1, 
        textColor=colors.HexColor("#333333"),
        leading=22,
        fontName='Helvetica',
        spaceAfter=12
    )
    cover_sub_style = ParagraphStyle(
        'CoverSub', 
        fontSize=11, 
        alignment=1, 
        textColor=colors.HexColor("#888888"),
        fontName='Helvetica'
    )
    toc_header_style = ParagraphStyle(
        'TOCHeader', 
        fontSize=24, 
        alignment=0, 
        textColor=colors.black, 
        fontName='Helvetica-Bold',
        spaceAfter=20,
        spaceBefore=10
    )
    section_title_style = ParagraphStyle(
        'SectionTitle', 
        fontSize=18, 
        textColor=colors.white, 
        leftIndent=12, 
        leading=22, 
        fontName='Helvetica-Bold'
    )
    normal_style = ParagraphStyle(
        'Normal', 
        parent=styles['Normal'], 
        fontSize=11, 
        leading=16,
        textColor=colors.HexColor("#333333")
    )
    bullet_style = ParagraphStyle(
        'MyBullet', 
        parent=styles['Normal'], 
        fontSize=11, 
        leftIndent=20, 
        leading=16,
        textColor=colors.HexColor("#333333"),
        bulletIndent=8
    )

    # --- Professional Cover Page matching website ---
    story.append(Spacer(1, 2.2*inch))
    
    # Create centered logo matching website exactly
    # Single line with icon and text together
    from reportlab.platypus import Table, TableStyle
    
    logo_combined_style = ParagraphStyle(
        'LogoCombined',
        fontSize=48,
        alignment=1,
        fontName='Helvetica-Bold',
        textColor=colors.black,
        leading=52
    )
    
    story.append(Paragraph("📚 Notexia", logo_combined_style))
    story.append(Spacer(1, 0.25*inch))
    
    story.append(Paragraph("Smart Study Notes with AI", cover_subtitle_style))
    story.append(Spacer(1, 0.5*inch))
    
    # Add decorative line
    from reportlab.platypus import HRFlowable
    story.append(HRFlowable(width="30%", thickness=2, color=colors.black, spaceAfter=0.4*inch, spaceBefore=0.2*inch, hAlign='CENTER'))
    
    story.append(Paragraph(f"Generated: {datetime.now().strftime('%B %d, %Y at %I:%M %p')}", cover_sub_style))
    story.append(Spacer(1, 0.6*inch))
    
    # Professional intro box
    intro_style = ParagraphStyle(
        'IntroBox',
        fontSize=11,
        alignment=1,
        textColor=colors.HexColor("#555555"),
        leading=18,
        leftIndent=60,
        rightIndent=60
    )
    intro = "This document contains AI-extracted and intelligently curated study notes. Enhanced with professional formatting, code syntax highlighting, LaTeX mathematical equations, and smart content organization."
    story.append(Paragraph(intro, intro_style))
    story.append(PageBreak())

    # --- Professional Table of Contents ---
    story.append(Spacer(1, 0.3*inch))
    story.append(Paragraph("Table of Contents", toc_header_style))
    story.append(HRFlowable(width="100%", thickness=1, color=colors.HexColor("#CCCCCC"), spaceAfter=0.25*inch, spaceBefore=0.15*inch))
    
    toc_entry_style = ParagraphStyle(
        'TOCEntry',
        fontSize=11,
        textColor=colors.HexColor("#333333"),
        leading=18,
        leftIndent=0
    )
    
    if content_hierarchy:
        for idx, topic in enumerate(content_hierarchy, start=1):
            title_txt = f"{idx}. {topic.get('title','Untitled')}"
            try:
                key = _re.sub(r"[^A-Za-z0-9]+", "-", str(topic.get('title','Untitled'))).strip('-') or f"sec-{idx}"
            except Exception:
                key = f"sec-{idx}"
            story.append(TOCEntry(title_txt, key, width=width - 1.5*inch, style=toc_entry_style))
            story.append(Spacer(1, 0.08*inch))
    else:
        story.append(Paragraph("No topics found.", normal_style))
    story.append(PageBreak())

    # --- Content Sections with Professional Styling ---
    for topic in content_hierarchy:
        # Enhanced section header with gradient-like effect
        boxed = BoxedTitle(topic.get('title', 'Untitled'), width=width - 1.5*inch, height=0.5*inch, bgcolor=brand)
        story.append(boxed)
        story.append(Spacer(1, 0.18*inch))
        
        content_list = topic.get('content', [])
        if content_list:
            try:
                from config import Config as _CFG
            except Exception:
                class _CFG:
                    PDF_CONTENT_AS_PARAGRAPHS = True
            if getattr(_CFG, 'PDF_CONTENT_AS_PARAGRAPHS', False):
                for line in content_list:
                    story.append(Paragraph(_to_rl_markup(line), normal_style))
                    story.append(Spacer(1, 0.08*inch))
            else:
                bullets = []
                for line in content_list:
                    p = Paragraph(_to_rl_markup(line), bullet_style)
                    bullets.append(ListItem(p))
                story.append(ListFlowable(bullets, bulletType='bullet', start='•', leftPadding=20))
            story.append(Spacer(1, 0.15*inch))
            
        # Enhanced subtopic styling
        for sub in topic.get('subtopics', []):
            story.append(Spacer(1, 0.1*inch))
            subh_style = ParagraphStyle(
                'SubtopicHeader',
                fontSize=14,
                textColor=colors.black,
                fontName='Helvetica-Bold',
                spaceAfter=8,
                spaceBefore=6,
                leftIndent=10,
                borderPadding=(8, 4, 8, 4),
                backColor=colors.HexColor("#F5F5F5"),
                borderColor=colors.HexColor("#DDDDDD"),
                borderWidth=0,
                borderRadius=4
            )
            subh = Paragraph(f"{sub.get('title','')}", subh_style)
            story.append(subh)
            story.append(Spacer(1, 0.08*inch))
            
            for line in sub.get('content', []):
                story.append(Paragraph(_to_rl_markup(line), normal_style))
                story.append(Spacer(1, 0.06*inch))
            story.append(Spacer(1, 0.12*inch))
        for img_ref in topic.get('images', []):
            logger.info(f"Processing image: {img_ref}")
            
            img_url = img_ref.get('url') if isinstance(img_ref, dict) else img_ref
            img_caption = img_ref.get('label') if isinstance(img_ref, dict) else None

            local_img = _download_image_if_needed(img_url, app.config['IMAGE_FOLDER'])
            if local_img:
                flow = _make_centered_image_flowable(local_img, caption=img_caption)
                if flow:
                    story.append(flow)
            else:
                continue
            story.append(Spacer(1, 0.12*inch))
        div = Divider(width=width - 1.5*inch, height=8)
        story.append(Spacer(1, 0.08*inch))
        story.append(div)
        story.append(Spacer(1, 0.18*inch))
    story.append(Spacer(1, 0.2*inch))
    story.append(Paragraph("End of Notes • Thank you for using Notexia", ParagraphStyle('end', fontSize=10, alignment=1, textColor=colors.HexColor("#666666"))))
    doc.build(story, onFirstPage=add_header_footer, onLaterPages=add_header_footer)
    return os.path.abspath(output_path)

# Bind a stable reference to the rich implementation for the final wrapper to use
_generate_pdf_impl_good = generate_pdf_rich

def fetch_web_content(url):
    """Fetch content from a URL, handling both HTML and PDF."""
    try:
        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'}
        response = requests.get(url, timeout=15, headers=headers)
        response.raise_for_status()
        content_type = response.headers.get('Content-Type', '').lower()
        if 'application/pdf' in content_type:
            return 'pdf', response.content
        elif 'text/html' in content_type:
            return 'html', response.text
        else:
            logger.warning(f"Unsupported content type: {content_type}")
            return None, None
    except requests.RequestException as e:
        logger.error(f"Web fetch error for {url}: {e}")
        return None, None

def extract_content_from_pdf(pdf_bytes):
    """
    Extracts content from a PDF, identifying titles, text, and images,
    and correctly associating them based on their position on the page.
    """
    hierarchy = []
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        
        font_counts = {}
        for page in doc:
            for block in page.get_text("dict")["blocks"]:
                if "lines" in block:
                    for line in block["lines"]:
                        for span in line["spans"]:
                            size = round(span["size"])
                            font_counts[size] = font_counts.get(size, 0) + 1
        
        body_font_size = max(font_counts, key=font_counts.get) if font_counts else None
        
        current_topic = None

        for page_num, page in enumerate(doc):
            # Get all items on the page (text and images) and sort them by vertical position
            page_items = []
            
            # Add text blocks to items
            blocks = page.get_text("dict", flags=fitz.TEXTFLAGS_SEARCH)["blocks"]
            for block in blocks:
                if "lines" in block:
                    for line in block["lines"]:
                        if line["spans"]:
                            # Use the bounding box of the line for its position
                            r = fitz.Rect(line["bbox"])
                            span = line["spans"][0]
                            text = span["text"].strip()
                            if text:
                                page_items.append({'type': 'text', 'bbox': r, 'size': round(span["size"]), 'text': text})

            # Add images to items
            image_list = page.get_images(full=True)
            for img_index, img in enumerate(image_list):
                xref = img[0]
                # Get the bounding box for the image
                try:
                    bbox = page.get_image_bbox(img)
                    base_image = doc.extract_image(xref)
                    image_bytes = base_image["image"]
                    image_ext = base_image["ext"]
                    image_filename = f"img_{page_num}_{xref}.{image_ext}"
                    page_items.append({'type': 'image', 'bbox': bbox, 'filename': image_filename, 'bytes': image_bytes})
                except ValueError:
                    # This can happen for some image types (e.g., in-line images)
                    logger.warning(f"Could not get bbox for image {xref} on page {page_num}. Skipping.")
                    continue

            # Sort all items by their vertical position (y0)
            page_items.sort(key=lambda item: item['bbox'].y0)

            # Process sorted items
            for item in page_items:
                if item['type'] == 'text':
                    text = item['text']
                    # Heuristic for a title
                    if body_font_size and item['size'] > body_font_size and not text.isdigit() and len(text) > 2:
                        if current_topic:
                            hierarchy.append(current_topic)
                        current_topic = {'title': text, 'content': [], 'images': [], 'subtopics': []}
                    elif text:
                        if not current_topic:
                            current_topic = {'title': 'Document Content', 'content': [], 'images': [], 'subtopics': []}
                        current_topic['content'].append(text)
                
                elif item['type'] == 'image':
                    # --- Process image to add a white background if it's transparent ---
                    img_bytes = item['bytes']
                    processed_filename = item['filename']
                    try:
                        pil_img = PILImage.open(BytesIO(img_bytes))
                        # Check for transparency
                        if pil_img.mode in ('RGBA', 'LA') or (pil_img.mode == 'P' and 'transparency' in pil_img.info):
                            # Create a new image with a white background
                            background = PILImage.new('RGB', pil_img.size, (255, 255, 255))
                            # Paste the original image onto the white background, using the alpha channel as a mask
                            background.paste(pil_img, (0, 0), pil_img.convert('RGBA'))
                            
                            # Save the processed image to bytes in PNG format
                            output_bytes = BytesIO()
                            background.save(output_bytes, format='PNG')
                            img_bytes = output_bytes.getvalue()
                            
                            # Update filename to use .png extension
                            processed_filename = os.path.splitext(item['filename'])[0] + ".png"
                            logger.info(f"Processed transparent image, new filename: {processed_filename}")

                    except Exception as e:
                        logger.error(f"Could not process image {item['filename']} for transparency: {e}")
                    # --- End of image processing ---

                    # Save the (potentially processed) image
                    image_path = os.path.join(app.config['IMAGE_FOLDER'], processed_filename)
                    with open(image_path, "wb") as f:
                        f.write(img_bytes)
                    
                    # Add to the current topic's image list using the new filename
                    if current_topic:
                        current_topic['images'].append(processed_filename)

        if current_topic:
            hierarchy.append(current_topic)

        # Fallback for scanned/image-only PDFs: OCR rendered page images when no text was extracted.
        if not hierarchy:
            ocr_lines = []
            for page_num, page in enumerate(doc):
                if page_num >= 20:
                    break
                try:
                    pix = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False)
                    page_png = pix.tobytes('png')
                    page_topics = extract_content_from_image(
                        page_png,
                        save_original=False,
                        original_name=f"pdf_page_{page_num + 1}.png",
                        exact_text=True,
                    )
                    for topic in (page_topics or []):
                        for line in (topic.get('content') or []):
                            txt = str(line).strip()
                            if txt:
                                ocr_lines.append(txt)
                except Exception as e:
                    logger.debug(f"PDF OCR fallback failed on page {page_num + 1}: {e}")

            if ocr_lines:
                hierarchy = [{
                    'title': 'Scanned PDF Content',
                    'content': ocr_lines,
                    'images': [],
                    'subtopics': []
                }]

    except Exception as e:
        logger.error(f"Error extracting content from PDF: {e}", exc_info=True)
        return []
        
    return hierarchy

def extract_html_content(html, base_url):
    """Extracts structured content from HTML."""
    from urllib.parse import urljoin
    soup = BeautifulSoup(html, 'html.parser')
    hierarchy = []
    
    # Try to find the main content area of the page
    main_content = soup.find('main') or soup.find('article') or soup.find(id='content') or soup.body or soup
    
    current_topic = None
    # Expanded to include more heading levels
    for elem in main_content.find_all(['h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'p', 'img'], recursive=True):
        text = elem.get_text(strip=True)
        if elem.name in ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
            if text:
                current_topic = {'title': text, 'content': [], 'images': [], 'subtopics': []}
                hierarchy.append(current_topic)
        elif elem.name == 'p' and current_topic and text:
            current_topic['content'].append(text)
        elif elem.name == 'img' and current_topic:
            img_src = elem.get('src')
            if img_src:
                # Resolve relative image URLs to absolute URLs
                absolute_img_url = urljoin(base_url, img_src)
                current_topic['images'].append(absolute_img_url)
                
    return hierarchy

def extract_youtube_content(url):
    # Delegate to the primary implementation to avoid duplicate shadowing
    try:
        return _extract_youtube_content_good(url)
    except Exception:
        logger.exception('Delegated YouTube extractor failed')
        return []

# This is the old, simple function. We are replacing its usage.
def extract_pdf_content(pdf_text):
    lines = pdf_text.split('\n')
    hierarchy = []
    topic = None
    for line in lines:
        line = line.strip()
        if not line:
            continue
        if line.isupper() and len(line) > 3:
            topic = {'title': line, 'content': [], 'images': [], 'subtopics': []}
            hierarchy.append(topic)
        elif topic:
            topic['content'].append(line)
    return hierarchy

# ----------------- Flask routes ----------------- #

# Route to serve uploaded images
@app.route('/images/<path:filename>')
def serve_image(filename):
    return send_from_directory(app.config['IMAGE_FOLDER'], filename)

@app.route('/proxy_image')
def proxy_image():
    """Fetch and stream a remote image to the client to avoid hotlinking/CORS issues.

    Usage: /proxy_image?url=<encoded_image_url>
    Accepts image/*; if the source sends a generic content-type, we sniff bytes to determine type.
    """
    url = (request.args.get('url') or '').strip()
    if not url or not (url.startswith('http://') or url.startswith('https://') or url.startswith('//')):
        return ("Bad Request", 400)
    if url.startswith('//'):
        url = 'https:' + url
    cached = _get_cached_proxy_image(url)
    if cached:
        from flask import Response
        content, ct = cached
        resp = Response(content, content_type=ct)
        resp.headers['Cache-Control'] = 'public, max-age=3600'
        resp.headers['X-Proxy-Cache'] = 'HIT'
        return resp
    if _is_recent_image_fetch_failure(url):
        return ("Bad Gateway", 502)
    try:
        import requests, imghdr, os
        from urllib.parse import urlparse, unquote
        parsed = urlparse(url)
        referer = f"{parsed.scheme}://{parsed.netloc}/"
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36',
            'Accept': 'image/avif,image/webp,image/apng,image/svg+xml,image/*;q=0.8,*/*;q=0.5',
            'Referer': referer,
        }
        # Fetch full content (not streamed) to allow type sniffing for octet-stream
        r = requests.get(url, timeout=int(os.environ.get('IMAGE_FETCH_TIMEOUT_SECONDS', '10')), headers=headers)
        r.raise_for_status()
        content = r.content
        ct = (r.headers.get('Content-Type') or '').lower()
        # If server didn't send image/*, try to infer from content and URL extension
        if not ct.startswith('image/') and 'svg' not in ct:
            # Sniff content
            kind = None
            try:
                kind = imghdr.what(None, h=content)
            except Exception:
                kind = None
            if kind:
                if kind == 'jpeg':
                    ct = 'image/jpeg'
                else:
                    ct = f'image/{kind}'
            else:
                # As a last resort, try PIL to detect
                try:
                    from PIL import Image as PILImage
                    from io import BytesIO
                    im = PILImage.open(BytesIO(content))
                    fmt = (im.format or '').lower()
                    if fmt:
                        ct = 'image/jpeg' if fmt == 'jpeg' else f'image/{fmt}'
                except Exception:
                    # Detect inline SVG by content
                    try:
                        head = content[:2048].decode('utf-8', errors='ignore')
                        if '<svg' in head.lower():
                            ct = 'image/svg+xml'
                    except Exception:
                        pass
        # If still unknown, guess from URL extension
        if not ct or (not ct.startswith('image/') and 'svg' not in ct):
            try:
                path = unquote(parsed.path or '')
                ext = os.path.splitext(path)[1].lower()
                ext_map = {
                    '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif',
                    '.webp': 'image/webp', '.svg': 'image/svg+xml', '.bmp': 'image/bmp'
                }
                guess = ext_map.get(ext)
                if guess:
                    ct = guess
            except Exception:
                pass
        if not ct or (not ct.startswith('image/') and 'svg' not in ct):
            return ("Unsupported Media Type", 415)
        from flask import Response
        resp = Response(content, content_type=ct)
        # Basic caching headers for smoother UX while editing
        resp.headers['Cache-Control'] = 'public, max-age=3600'
        resp.headers['X-Proxy-Cache'] = 'MISS'
        _store_cached_proxy_image(url, content, ct)
        _clear_image_fetch_failure(url)
        return resp
    except Exception as e:
        _mark_image_fetch_failure(url)
        logger.warning(f"proxy_image failed for {url}: {e}")
        return ("Bad Gateway", 502)

# ---------- File conversion utilities (tools page) ---------- #

def _pdf_pages_to_jpegs(pdf_bytes: bytes, dpi: int = 200):
    images = []
    doc = None
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        for i, page in enumerate(doc):
            pix = page.get_pixmap(dpi=dpi)
            images.append((f"page_{i+1}.jpg", pix.tobytes(output='jpeg')))
    finally:
        if doc:
            doc.close()
    return images


def _zip_bytes(pairs):
    buf = BytesIO()
    with zipfile.ZipFile(buf, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data in pairs:
            zf.writestr(name, data)
    buf.seek(0)
    return buf


def _parse_page_ranges(rng: str, total: int):
    pages = set()
    for part in (rng or '').split(','):
        part = part.strip()
        if not part:
            continue
        if '-' in part:
            a, b = part.split('-', 1)
            try:
                start = max(1, int(a))
                end = min(total, int(b))
                if start <= end:
                    for p in range(start, end + 1):
                        pages.add(p)
            except Exception:
                continue
        else:
            try:
                p = int(part)
                if 1 <= p <= total:
                    pages.add(p)
            except Exception:
                continue
    return sorted(pages)


@app.route('/convert/jpeg_to_pdf', methods=['POST'])
def convert_jpeg_to_pdf():
    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        img = PILImage.open(file.stream)
        if img.mode != 'RGB':
            img = img.convert('RGB')
        pdf_buffer = BytesIO()
        img.save(pdf_buffer, format='PDF')
        pdf_buffer.seek(0)
        base = os.path.splitext(secure_filename(file.filename))[0] or 'image'
        return send_file(
            pdf_buffer,
            mimetype='application/pdf',
            as_attachment=True,
            download_name=f"{base}.pdf"
        )
    except Exception as e:
        logger.exception('convert_jpeg_to_pdf failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/pdf_to_jpeg', methods=['POST'])
def convert_pdf_to_jpeg():
    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        pdf_bytes = file.read()
        images = _pdf_pages_to_jpegs(pdf_bytes)
        if not images:
            return jsonify({'error': 'No pages found in PDF'}), 400
        if len(images) == 1:
            name, data = images[0]
            return send_file(BytesIO(data), mimetype='image/jpeg', as_attachment=True, download_name=name)
        zip_buf = _zip_bytes(images)
        return send_file(zip_buf, mimetype='application/zip', as_attachment=True, download_name='pdf_pages.zip')
    except Exception as e:
        logger.exception('convert_pdf_to_jpeg failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/pdf_to_word', methods=['POST'])
def convert_pdf_to_word():
    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        pdf_bytes = file.read()
        docx_doc = Document()
        pdf_doc = fitz.open(stream=pdf_bytes, filetype='pdf')
        for i, page in enumerate(pdf_doc):
            text = (page.get_text("text") or '').strip()
            if not text:
                continue
            docx_doc.add_heading(f"Page {i+1}", level=1)
            for line in text.splitlines():
                line = line.strip()
                if line:
                    docx_doc.add_paragraph(line)
        pdf_doc.close()
        buffer = BytesIO()
        docx_doc.save(buffer)
        buffer.seek(0)
        base = os.path.splitext(secure_filename(file.filename))[0] or 'document'
        return send_file(buffer, mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document', as_attachment=True, download_name=f"{base}.docx")
    except Exception as e:
        logger.exception('convert_pdf_to_word failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/word_to_pdf', methods=['POST'])
def convert_word_to_pdf():
    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        doc = Document(file.stream)
        pdf_buffer = BytesIO()
        pdf_doc = SimpleDocTemplate(pdf_buffer, pagesize=letter, rightMargin=36, leftMargin=36, topMargin=48, bottomMargin=48)
        styles = getSampleStyleSheet()
        story = []
        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                story.append(Spacer(1, 0.06*inch))
                continue
            if para.style and para.style.name.startswith('Heading'):
                story.append(Paragraph(_html.escape(_rl_sanitize(text)), styles['Heading2']))
            else:
                story.append(Paragraph(_html.escape(_rl_sanitize(text)), styles['Normal']))
            story.append(Spacer(1, 0.04*inch))
        pdf_doc.build(story)
        pdf_buffer.seek(0)
        base = os.path.splitext(secure_filename(file.filename))[0] or 'document'
        return send_file(pdf_buffer, mimetype='application/pdf', as_attachment=True, download_name=f"{base}.pdf")
    except Exception as e:
        logger.exception('convert_word_to_pdf failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/ppt_to_pdf', methods=['POST'])
def convert_ppt_to_pdf():
    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        ppt_bytes = file.read()
        presentation = Presentation(BytesIO(ppt_bytes))
        pdf_buffer = BytesIO()
        pdf_doc = SimpleDocTemplate(pdf_buffer, pagesize=letter, rightMargin=36, leftMargin=36, topMargin=48, bottomMargin=48)
        styles = getSampleStyleSheet()
        story = [Paragraph("Presentation", styles['Title']), Spacer(1, 0.15*inch)]
        for i, slide in enumerate(presentation.slides):
            title = None
            lines = []
            for shape in slide.shapes:
                if hasattr(shape, 'text') and shape.text.strip():
                    if not title:
                        title = shape.text.strip()
                    else:
                        lines.append(shape.text.strip())
            story.append(Paragraph(_html.escape(_rl_sanitize(title or f"Slide {i+1}")), styles['Heading1']))
            for ln in lines:
                story.append(Paragraph(_html.escape(_rl_sanitize(ln)), styles['Normal']))
            story.append(Spacer(1, 0.08*inch))
        pdf_doc.build(story)
        pdf_buffer.seek(0)
        base = os.path.splitext(secure_filename(file.filename))[0] or 'presentation'
        return send_file(pdf_buffer, mimetype='application/pdf', as_attachment=True, download_name=f"{base}.pdf")
    except Exception as e:
        logger.exception('convert_ppt_to_pdf failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/pdf_to_ppt', methods=['POST'])
def convert_pdf_to_ppt():
    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        pdf_bytes = file.read()
        pdf_doc = fitz.open(stream=pdf_bytes, filetype='pdf')
        ppt = Presentation()
        layout = ppt.slide_layouts[1] if ppt.slide_layouts else None
        for i, page in enumerate(pdf_doc):
            text = page.get_text("text") or ''
            if layout:
                slide = ppt.slides.add_slide(layout)
                slide.shapes.title.text = f"Page {i+1}"
                if len(slide.placeholders) > 1:
                    slide.placeholders[1].text = text
            else:
                slide = ppt.slides.add_slide(ppt.slide_layouts[0])
                slide.shapes.title.text = f"Page {i+1}"
                tx_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(5.5))
                tx_box.text = text
        pdf_doc.close()
        buffer = BytesIO()
        ppt.save(buffer)
        buffer.seek(0)
        base = os.path.splitext(secure_filename(file.filename))[0] or 'slides'
        return send_file(buffer, mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation', as_attachment=True, download_name=f"{base}.pptx")
    except Exception as e:
        logger.exception('convert_pdf_to_ppt failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/pdf_to_txt', methods=['POST'])
def convert_pdf_to_txt():
    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        pdf_bytes = file.read()
        doc = fitz.open(stream=pdf_bytes, filetype='pdf')
        lines = []
        for i, page in enumerate(doc):
            text = page.get_text('text') or ''
            if text.strip():
                lines.append(f"--- Page {i+1} ---\n{text.strip()}\n")
        doc.close()
        data = '\n'.join(lines)
        return send_file(BytesIO(data.encode('utf-8')), mimetype='text/plain', as_attachment=True, download_name=f"{os.path.splitext(secure_filename(file.filename))[0] or 'document'}.txt")
    except Exception as e:
        logger.exception('convert_pdf_to_txt failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/pdf_to_md', methods=['POST'])
def convert_pdf_to_md():
    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        pdf_bytes = file.read()
        doc = fitz.open(stream=pdf_bytes, filetype='pdf')
        parts = []
        for i, page in enumerate(doc):
            text = page.get_text('text') or ''
            if text.strip():
                parts.append(f"# Page {i+1}\n\n{text.strip()}\n")
        doc.close()
        md = '\n\n'.join(parts)
        return send_file(BytesIO(md.encode('utf-8')), mimetype='text/markdown', as_attachment=True, download_name=f"{os.path.splitext(secure_filename(file.filename))[0] or 'document'}.md")
    except Exception as e:
        logger.exception('convert_pdf_to_md failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/docx_to_txt', methods=['POST'])
def convert_docx_to_txt():
    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        doc = Document(file.stream)
        lines = [p.text.strip() for p in doc.paragraphs if p.text and p.text.strip()]
        data = '\n'.join(lines)
        return send_file(BytesIO(data.encode('utf-8')), mimetype='text/plain', as_attachment=True, download_name=f"{os.path.splitext(secure_filename(file.filename))[0] or 'document'}.txt")
    except Exception as e:
        logger.exception('convert_docx_to_txt failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/docx_to_md', methods=['POST'])
def convert_docx_to_md():
    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        doc = Document(file.stream)
        lines = []
        for p in doc.paragraphs:
            text = p.text.strip()
            if not text:
                continue
            if p.style and p.style.name.startswith('Heading'):
                level = min(int(p.style.name.replace('Heading','').strip() or '1'), 6)
                lines.append(f"{'#'*level} {text}")
            else:
                lines.append(text)
        md = '\n\n'.join(lines)
        return send_file(BytesIO(md.encode('utf-8')), mimetype='text/markdown', as_attachment=True, download_name=f"{os.path.splitext(secure_filename(file.filename))[0] or 'document'}.md")
    except Exception as e:
        logger.exception('convert_docx_to_md failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/ppt_to_text', methods=['POST'])
def convert_ppt_to_text():
    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        ppt_bytes = file.read()
        presentation = Presentation(BytesIO(ppt_bytes))
        parts = []
        for i, slide in enumerate(presentation.slides):
            lines = []
            for shape in slide.shapes:
                if hasattr(shape, 'text') and shape.text.strip():
                    lines.append(shape.text.strip())
            if lines:
                parts.append(f"# Slide {i+1}\n\n" + '\n'.join(lines))
        data = '\n\n'.join(parts)
        return send_file(BytesIO(data.encode('utf-8')), mimetype='text/markdown', as_attachment=True, download_name=f"{os.path.splitext(secure_filename(file.filename))[0] or 'slides'}.md")
    except Exception as e:
        logger.exception('convert_ppt_to_text failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/image_to_png', methods=['POST'])
def convert_image_to_png():
    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        img = PILImage.open(file.stream)
        img = img.convert('RGB')
        buf = BytesIO()
        img.save(buf, format='PNG')
        buf.seek(0)
        base = os.path.splitext(secure_filename(file.filename))[0] or 'image'
        return send_file(buf, mimetype='image/png', as_attachment=True, download_name=f"{base}.png")
    except Exception as e:
        logger.exception('convert_image_to_png failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/images_to_txt', methods=['POST'])
def convert_images_to_txt():
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': 'No files provided'}), 400
    if not _has_pytesseract:
        return jsonify({'error': 'pytesseract not available'}), 500
    try:
        outputs = []
        for f in files:
            if not f or not f.filename:
                continue
            img = PILImage.open(f.stream)
            text = pytesseract.image_to_string(img)
            outputs.append((f"{os.path.splitext(secure_filename(f.filename))[0] or 'image'}.txt", text))
        if not outputs:
            return jsonify({'error': 'No text extracted'}), 400
        if len(outputs) == 1:
            name, data = outputs[0]
            return send_file(BytesIO(data.encode('utf-8')), mimetype='text/plain', as_attachment=True, download_name=name)
        zip_buf = _zip_bytes([(n, d.encode('utf-8')) for n, d in outputs])
        return send_file(zip_buf, mimetype='application/zip', as_attachment=True, download_name='ocr_texts.zip')
    except Exception as e:
        logger.exception('convert_images_to_txt failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/pdf_merge', methods=['POST'])
def convert_pdf_merge():
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': 'No files provided'}), 400
    try:
        out = fitz.open()
        for f in files:
            if not f or not f.filename:
                continue
            src = fitz.open(stream=f.read(), filetype='pdf')
            out.insert_pdf(src)
            src.close()
        buf = BytesIO()
        out.save(buf)
        out.close()
        buf.seek(0)
        return send_file(buf, mimetype='application/pdf', as_attachment=True, download_name='merged.pdf')
    except Exception as e:
        logger.exception('convert_pdf_merge failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/pdf_split', methods=['POST'])
def convert_pdf_split():
    file = request.files.get('file')
    ranges = request.form.get('ranges', '')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    try:
        pdf = fitz.open(stream=file.read(), filetype='pdf')
        pages = _parse_page_ranges(ranges, pdf.page_count)
        if not pages:
            return jsonify({'error': 'No valid page ranges'}), 400
        out = fitz.open()
        for p in pages:
            out.insert_pdf(pdf, from_page=p-1, to_page=p-1)
        buf = BytesIO()
        out.save(buf)
        out.close(); pdf.close()
        buf.seek(0)
        base = os.path.splitext(secure_filename(file.filename))[0] or 'document'
        return send_file(buf, mimetype='application/pdf', as_attachment=True, download_name=f"{base}_split.pdf")
    except Exception as e:
        logger.exception('convert_pdf_split failed')
        return jsonify({'error': str(e)}), 500


@app.route('/convert/pdf_encrypt', methods=['POST'])
def convert_pdf_encrypt():
    file = request.files.get('file')
    password = (request.form.get('password') or '').strip()
    ranges = request.form.get('ranges', '')
    if not file or not file.filename:
        return jsonify({'error': 'No file provided'}), 400
    if not password:
        return jsonify({'error': 'Password required'}), 400
    try:
        pdf = fitz.open(stream=file.read(), filetype='pdf')
        pages = _parse_page_ranges(ranges, pdf.page_count) if ranges else list(range(1, pdf.page_count+1))
        out = fitz.open()
        for p in pages:
            out.insert_pdf(pdf, from_page=p-1, to_page=p-1)
        buf = BytesIO()
        out.save(buf, encryption=fitz.PDF_ENCRYPT_AES_256, owner_pw=password, user_pw=password, permissions=fitz.PDF_PERM_NONE)
        out.close(); pdf.close()
        buf.seek(0)
        base = os.path.splitext(secure_filename(file.filename))[0] or 'document'
        return send_file(buf, mimetype='application/pdf', as_attachment=True, download_name=f"{base}_encrypted.pdf")
    except Exception as e:
        logger.exception('convert_pdf_encrypt failed')
        return jsonify({'error': str(e)}), 500

@app.route('/convert_image', methods=['POST'])
def convert_image():
    """Download an external image (or proxied URL) to local storage and return its served URL."""
    try:
        data = request.get_json() or {}
        raw = (data.get('url') or '').strip()
        if not raw:
            return jsonify({'error': 'Missing url'}), 400
        # Resolve original if it's a call to our proxy
        from urllib.parse import urlparse, parse_qs
        def _resolve(u: str) -> str:
            try:
                parsed = urlparse(u)
                # If path ends with /proxy_image, extract the url param
                if parsed.path.endswith('/proxy_image'):
                    qs = parse_qs(parsed.query or '')
                    target = qs.get('url', [''])[0]
                    if target:
                        return target
            except Exception:
                pass
            return u
        resolved = _resolve(raw)
        # Allow protocol-relative URLs
        if isinstance(resolved, str) and resolved.startswith('//'):
            resolved = 'https:' + resolved
        local_path = _download_image_if_needed(resolved, app.config['IMAGE_FOLDER'])
        if not local_path:
            return jsonify({'error': 'Download failed'}), 502
        filename = os.path.basename(local_path)
        return jsonify({'success': True, 'filename': filename, 'image_url': url_for('serve_image', filename=filename)})
    except Exception as e:
        logger.exception('convert_image failed')
        return jsonify({'error': str(e)}), 500


@app.route('/')
def landing():
    """Marketing landing page with feature overview and auth placeholders."""
    return render_template('landing.html')


@app.route('/landing')
@app.route('/home')
def landing_alias():
    """Alias routes for the marketing landing page."""
    return render_template('landing.html')


def _append_async_preview(content_items, max_lines=3):
    lines = []
    try:
        for topic in content_items or []:
            title = str(topic.get('title') or '').strip()
            if title:
                lines.append(f"[{title}]")
            for ln in (topic.get('content') or []):
                txt = str(ln).strip()
                if txt:
                    lines.append(txt)
                if len(lines) >= max_lines:
                    return lines[:max_lines]
            if len(lines) >= max_lines:
                return lines[:max_lines]
    except Exception:
        return []
    return lines[:max_lines]


def _set_async_status(content_id, status=None, message=None, append_preview=None, error=None, note_mode=None):
    with ASYNC_LOCK:
        st = ASYNC_STATUS.get(content_id, {
            'status': 'pending',
            'message': 'Queued for processing...',
            'preview_lines': [],
            'error': None,
        })
        if status is not None:
            st['status'] = status
        if message is not None:
            st['message'] = message
        if append_preview:
            pv = st.get('preview_lines') or []
            pv.extend([x for x in append_preview if x])
            st['preview_lines'] = pv[-120:]
        if error is not None:
            st['error'] = error
        if note_mode is not None:
            st['note_mode'] = note_mode
        elif 'note_mode' not in st:
            st['note_mode'] = 'generated'
        ASYNC_STATUS[content_id] = st


def _normalize_input_url(raw_url):
    """Normalize pasted URLs and add scheme when missing."""
    u = str(raw_url or '').strip()
    if not u:
        return ''
    if not _re.match(r'^[a-zA-Z][a-zA-Z0-9+.-]*://', u):
        u = 'https://' + u
    return u


def _is_youtube_url(url):
    """Case-insensitive YouTube URL detection for common domains."""
    u = str(url or '').strip().lower()
    return (
        'youtube.com' in u
        or 'youtu.be' in u
        or 'youtube-nocookie.com' in u
    )


def _process_sources_payload(file_payloads, urls, instruction, content_id=None, note_mode='generated'):
    combined_content = []
    image_ocr_present = False
    all_diagrams = []
    all_tables = []
    mode = (note_mode or 'generated').strip().lower()
    scanned_mode = mode == 'scanned'

    def _process_file_payload(file_name, file_bytes):
        result = {
            'content': [],
            'diagrams': [],
            'tables': [],
            'image_ocr': False,
        }
        try:
            filename = (file_name or '').lower()
            if not filename:
                return result

            if filename.endswith('.pdf'):
                content_hierarchy = extract_content_from_pdf(file_bytes)
                if content_hierarchy:
                    result['content'].extend(content_hierarchy)
                    # When scanned-PDF OCR fallback is used, avoid extra AI cleanup pass.
                    try:
                        if any(
                            isinstance(t, dict)
                            and str(t.get('title') or '').strip().lower() == 'scanned pdf content'
                            for t in content_hierarchy
                        ):
                            result['image_ocr'] = True
                    except Exception:
                        pass

                diagrams = []
                tables = []
                if not scanned_mode:
                    diagrams = extract_diagrams_from_pdf(file_bytes)
                    if diagrams:
                        result['diagrams'].extend(diagrams)

                    tables = extract_tables_from_pdf(file_bytes)
                    if tables:
                        result['tables'].extend(tables)

                if not content_hierarchy:
                    fallback_lines = []
                    if tables:
                        fallback_lines.append(f"Detected {len(tables)} table(s) in this PDF.")
                        preview_count = 0
                        for t in tables:
                            data = t.get('data') or []
                            for row in data[:6]:
                                cells = [str(c).strip() for c in row if str(c).strip()]
                                if cells:
                                    fallback_lines.append(' | '.join(cells[:20]))
                                    preview_count += 1
                                if preview_count >= 24:
                                    break
                            if preview_count >= 24:
                                break
                    if diagrams:
                        fallback_lines.append(f"Detected {len(diagrams)} diagram/image element(s) in this PDF.")
                    if fallback_lines:
                        result['content'].append({
                            'title': 'PDF Visual/Tabular Content',
                            'content': fallback_lines,
                            'images': [],
                            'subtopics': []
                        })

            elif filename.endswith('.doc') or filename.endswith('.docx'):
                content_hierarchy = extract_content_from_word(file_bytes)
                if content_hierarchy:
                    result['content'].extend(content_hierarchy)

            elif filename.endswith('.ppt') or filename.endswith('.pptx'):
                content_hierarchy = extract_content_from_ppt(file_bytes)
                if content_hierarchy:
                    result['content'].extend(content_hierarchy)

            elif filename.endswith(('.xlsx', '.xls', '.xlsm', '.xltx', '.xltm', '.csv', '.tsv')):
                content_hierarchy = extract_content_from_spreadsheet(file_bytes, file_name)
                if content_hierarchy:
                    result['content'].extend(content_hierarchy)

            elif filename.endswith(('.txt', '.md', '.markdown', '.log', '.rtf')):
                content_hierarchy = extract_content_from_text_file(file_bytes, file_name)
                if content_hierarchy:
                    result['content'].extend(content_hierarchy)

            elif filename.endswith(('.png', '.jpg', '.jpeg', '.bmp', '.tif', '.tiff', '.webp')):
                content_hierarchy = extract_content_from_image(
                    file_bytes,
                    save_original=False,
                    original_name=file_name,
                    exact_text=True,
                )
                if content_hierarchy:
                    result['content'].extend(content_hierarchy)
                    result['image_ocr'] = True
        except Exception as e:
            logger.warning(f"Failed processing file {file_name}: {e}")
        return result

    def _process_url_payload(url):
        result = {
            'content': [],
            'diagrams': [],
            'tables': [],
            'image_ocr': False,
        }
        try:
            if _is_youtube_url(url):
                yt = extract_youtube_content(url)
                if yt:
                    result['content'].extend(yt)
                    return result

            content_type, content = fetch_web_content(url)
            if not content:
                return result

            if content_type == 'pdf':
                content_hierarchy = extract_content_from_pdf(content)
            elif content_type == 'html':
                content_hierarchy = extract_html_content(content, url)
            else:
                content_hierarchy = []

            if content_hierarchy:
                result['content'].extend(content_hierarchy)
        except Exception as e:
            logger.warning(f"Failed processing URL {url}: {e}")
        return result

    work_items = []
    for file_name, file_bytes in file_payloads:
        work_items.append(('file', file_name, file_bytes))
    for url in urls:
        work_items.append(('url', url, None))

    if work_items:
        extracting_msg = (
            'Extracting text from scanned sources while preserving original wording...'
            if scanned_mode else
            'Extracting content from your sources...'
        )
        _set_async_status(content_id, status='processing', message=extracting_msg, note_mode=mode)
        max_workers = min(8, max(1, len(work_items)))
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = []
            for kind, source, payload in work_items:
                if kind == 'file':
                    futures.append(executor.submit(_process_file_payload, source, payload))
                else:
                    futures.append(executor.submit(_process_url_payload, source))

            for fut in as_completed(futures):
                out = fut.result()
                if out.get('content'):
                    combined_content.extend(out['content'])
                    _set_async_status(content_id, append_preview=_append_async_preview(out.get('content')))
                if out.get('diagrams'):
                    all_diagrams.extend(out['diagrams'])
                if out.get('tables'):
                    all_tables.extend(out['tables'])
                if out.get('image_ocr'):
                    image_ocr_present = True

    if not combined_content:
        if any(_is_youtube_url(u) for u in urls):
            combined_content = [{
                'title': 'Transcript Unavailable',
                'content': [
                    'No captions were available and automatic transcription did not succeed. '
                    'You can still click Edit and use AI to generate a summary or notes from the video context/title.'
                ],
                'images': [],
                'subtopics': []
            }]
        elif instruction:
            fallback_line = (
                f"Generate well-structured study notes for: {instruction}"
                if not scanned_mode
                else f"Transcribe source as-is with minimal rewriting for: {instruction}"
            )
            combined_content = [{
                'title': instruction[:80] if instruction else 'Notes',
                'content': [fallback_line],
                'images': [],
                'subtopics': []
            }]
        else:
            combined_content = [{
                'title': 'No Content Extracted',
                'content': [
                    'We could not extract text from the provided files or URLs.',
                    'This can happen with scanned/non-selectable PDFs, blocked websites, or unsupported page structures.',
                    'You can still continue: click Edit Notes, paste your text manually, or try another source.'
                ],
                'images': [],
                'subtopics': []
            }]

    shaping_msg = (
        'Organizing scanned transcription with minimal rewriting...'
        if scanned_mode else
        'Structuring and refining notes...'
    )
    _set_async_status(content_id, message=shaping_msg, note_mode=mode)

    try:
        from config import Config as _CFG
    except Exception:
        class _CFG:
            AUTO_AI_CLEANUP = False
            AI_CLEANUP_PROVIDER = 'auto'
            AI_CLEANUP_INSTRUCTION = (
                'Rewrite these notes into clean, concise paragraphs with clear sentences. Remove filler and repetitions, '
                'merge overlapping points, add short informative subheadings when helpful, and keep key terms and examples. '
                'Return only JSON topics matching the schema; content should be paragraph strings (not bullet fragments).'
            )

    cleaned_content = combined_content

    def _extract_topics(obj):
        if not obj:
            return None
        topics = obj.get('ai_result') if isinstance(obj, dict) else None
        if not topics and isinstance(obj, dict):
            topics = obj.get('topics')
        if not topics and isinstance(obj, list):
            topics = obj
        return topics

    # Scanned mode is intentionally near-verbatim: skip AI rewriting/cleanup.
    if (not scanned_mode) and instruction and combined_content:
        try:
            payload = {
                'topics': combined_content,
                'instruction': instruction,
                'provider': 'auto',
            }
            with app.test_request_context(json=payload):
                resp = ai_edit_notes()
            if isinstance(resp, tuple):
                data, code = resp
                if code == 200 and hasattr(data, 'get_json'):
                    out = data.get_json()  # type: ignore
                    topics = _extract_topics(out)
                    if topics:
                        cleaned_content = topics
            elif hasattr(resp, 'get_json'):
                out = resp.get_json()  # type: ignore
                topics = _extract_topics(out)
                if topics:
                    cleaned_content = topics
        except Exception as e:
            logger.warning(f"Single-click instruction AI step skipped due to error: {e}")
        # If AI providers failed to produce edited topics, use a local offline generator as fallback
        if not cleaned_content or cleaned_content == combined_content:
            try:
                fallback = _local_generate_notes(combined_content, instruction)
                if fallback:
                    cleaned_content = fallback
                    logger.info('Applied local fallback generator for cleaned_content')
            except Exception:
                pass
    elif (not scanned_mode) and _CFG.AUTO_AI_CLEANUP and combined_content and (not image_ocr_present):
        try:
            payload = {
                'topics': combined_content,
                'instruction': _CFG.AI_CLEANUP_INSTRUCTION,
                'provider': _CFG.AI_CLEANUP_PROVIDER,
            }
            with app.test_request_context(json=payload):
                resp = ai_edit_notes()
            if isinstance(resp, tuple):
                data, code = resp
                if code == 200 and hasattr(data, 'get_json'):
                    out = data.get_json()  # type: ignore
                    topics = _extract_topics(out)
                    if topics:
                        cleaned_content = topics
            elif hasattr(resp, 'get_json'):
                out = resp.get_json()  # type: ignore
                topics = _extract_topics(out)
                if topics:
                    cleaned_content = topics
        except Exception as e:
            logger.warning(f"Auto AI cleanup skipped due to error: {e}")

    return {
        'content': _ensure_topic_dicts(cleaned_content),
        'diagrams': all_diagrams,
        'tables': all_tables,
    }


def _run_async_processing_job(content_id, file_payloads, urls, instruction, note_mode='generated'):
    try:
        mode = (note_mode or 'generated').strip().lower()
        start_msg = (
            'Starting scanned-note transcription pipeline...'
            if mode == 'scanned' else
            'Starting processing pipeline...'
        )
        _set_async_status(content_id, status='processing', message=start_msg, note_mode=mode)
        result = _process_sources_payload(
            file_payloads,
            urls,
            instruction,
            content_id=content_id,
            note_mode=mode,
        )
        content = result.get('content') or []
        diagrams = result.get('diagrams') or []
        tables = result.get('tables') or []

        with ASYNC_LOCK:
            ASYNC_CONTENT_RESULTS[content_id] = content
            ASYNC_DIAGRAM_RESULTS[content_id] = diagrams
            ASYNC_TABLE_RESULTS[content_id] = tables
            ASYNC_PENDING_INPUTS.pop(content_id, None)

        _save_content_backup(content_id, content)
        done_msg = (
            'Scanned transcription complete. Loading your notes...'
            if mode == 'scanned' else
            'Processing complete. Loading your notes...'
        )
        _set_async_status(content_id, status='completed', message=done_msg, append_preview=['Done. Notes are ready.'], note_mode=mode)
    except Exception as e:
        logger.exception(f"Async processing failed for {content_id}")
        _set_async_status(content_id, status='failed', message='Processing failed.', error=str(e), note_mode=note_mode)


@app.route('/processing/start/<content_id>', methods=['POST'])
def processing_start(content_id):
    with ASYNC_LOCK:
        st = ASYNC_STATUS.get(content_id)
        pending = ASYNC_PENDING_INPUTS.get(content_id)
        if not st:
            return jsonify({'ok': False, 'error': 'Unknown content id'}), 404
        if st.get('status') in ('processing', 'completed'):
            return jsonify({'ok': True, 'status': st.get('status')})
        if not pending:
            return jsonify({'ok': False, 'error': 'No pending payload found'}), 404

    thr = Thread(
        target=_run_async_processing_job,
        args=(
            content_id,
            pending.get('file_payloads') or [],
            pending.get('urls') or [],
            pending.get('instruction') or '',
            pending.get('note_mode') or 'generated',
        ),
        daemon=True,
    )
    thr.start()
    mode = ((pending.get('note_mode') if pending else None) or (st.get('note_mode') if st else None) or 'generated')
    processing_started_msg = (
        'Scanned-note processing started...'
        if mode == 'scanned' else
        'Processing started...'
    )
    _set_async_status(content_id, status='processing', message=processing_started_msg, note_mode=mode)
    return jsonify({'ok': True, 'status': 'processing'})


@app.route('/processing/status/<content_id>', methods=['GET'])
def processing_status(content_id):
    with ASYNC_LOCK:
        st = ASYNC_STATUS.get(content_id)
        if not st:
            return jsonify({'ok': False, 'error': 'Unknown content id'}), 404
        out = {
            'ok': True,
            'status': st.get('status'),
            'message': st.get('message'),
            'preview_lines': st.get('preview_lines') or [],
            'error': st.get('error'),
            'note_mode': st.get('note_mode') or 'generated',
            'ready': st.get('status') == 'completed',
            'review_url': url_for('review_notes', content_id=content_id),
            'select_titles_url': url_for('select_titles', content_id=content_id),
        }
    return jsonify(out)

@app.route('/app', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        files = request.files.getlist('files')
        urls_text = request.form.get('urls', '')
        instruction = (request.form.get('instruction') or '').strip()
        note_mode = (request.form.get('note_mode') or 'generated').strip().lower()
        if note_mode not in ('scanned', 'generated'):
            note_mode = 'generated'
        urls = [_normalize_input_url(url) for url in urls_text.splitlines() if url.strip()]

        if note_mode == 'scanned' and not instruction:
            instruction = (
                'Create scanned notes same as the scanned source by preserving original wording and structure from uploaded files, camera captures, URLs, and YouTube sources. '
                'Focus on clean digital transcription with clear headings and minimal rewriting.'
            )
        
        if not files and not urls and not instruction:
            return render_template('error.html', message="No files, URLs, or instruction provided."), 400
        file_payloads = []
        for file in files:
            if file and file.filename:
                try:
                    file_payloads.append((file.filename, file.read()))
                except Exception as e:
                    logger.warning(f"Failed to read uploaded file {getattr(file, 'filename', 'unknown')}: {e}")
        content_id = str(datetime.now().timestamp())

        # Create an immediate review placeholder and process in background.
        content_storage = session.get('content_storage', {})
        content_storage[content_id] = []
        session['content_storage'] = content_storage

        with ASYNC_LOCK:
            ASYNC_PENDING_INPUTS[content_id] = {
                'file_payloads': file_payloads,
                'urls': urls,
                'instruction': instruction,
                'note_mode': note_mode,
            }
        _set_async_status(
            content_id,
            status='pending',
            message='Redirected to Content Editor. Starting scanned-note transcription...' if note_mode == 'scanned' else 'Redirected to Content Editor. Starting generated-note processing...',
            note_mode=note_mode,
        )

        try:
            logger.info(f"Created content_id for new ingestion: {content_id}")
        except Exception:
            pass
        return redirect(url_for('review_notes', content_id=content_id, intro='typing', live='1'))
        
    return render_template('index.html')


@app.route('/settings', methods=['GET', 'POST'])
def settings_page():
    """Render and persist session-backed settings page."""
    defaults = {
        'yt_langs': 'en,hi',
        'stt_task': 'transcribe',
        'cookie_src': 'auto',
        'pdf_theme': 'modern',
        'ocr_engine': 'auto',
        'ocr_conf_threshold': '0.45',
    }

    allowed = {
        'stt_task': {'transcribe', 'translate'},
        'cookie_src': {'auto', 'browser', 'file'},
        'pdf_theme': {'modern', 'classic', 'academic'},
        'ocr_engine': {'auto', 'tesseract', 'easyocr', 'google'},
    }

    saved = False
    deleted = False

    if request.method == 'POST':
        action = (request.form.get('action') or 'save').strip().lower()
        if action == 'delete':
            session.pop('settings', None)
            deleted = True
        else:
            current = session.get('settings', {}) or {}
            updated = dict(current)

            yt_langs = (request.form.get('yt_langs') or defaults['yt_langs']).strip()
            updated['yt_langs'] = yt_langs[:120]

            for key in ('stt_task', 'cookie_src', 'pdf_theme', 'ocr_engine'):
                val = (request.form.get(key) or defaults[key]).strip().lower()
                updated[key] = val if val in allowed[key] else defaults[key]

            thr_raw = (request.form.get('ocr_conf_threshold') or defaults['ocr_conf_threshold']).strip()
            try:
                thr = float(thr_raw)
            except Exception:
                thr = float(defaults['ocr_conf_threshold'])
            thr = max(0.0, min(1.0, thr))
            updated['ocr_conf_threshold'] = f"{thr:.2f}"

            session['settings'] = updated
            saved = True

    st = session.get('settings', {}) or {}
    page_settings = dict(defaults)
    page_settings.update({
        'yt_langs': str(st.get('yt_langs', defaults['yt_langs']) or defaults['yt_langs']),
        'stt_task': str(st.get('stt_task', defaults['stt_task']) or defaults['stt_task']),
        'cookie_src': str(st.get('cookie_src', defaults['cookie_src']) or defaults['cookie_src']),
        'pdf_theme': str(st.get('pdf_theme', defaults['pdf_theme']) or defaults['pdf_theme']),
        'ocr_engine': str(st.get('ocr_engine', defaults['ocr_engine']) or defaults['ocr_engine']),
        'ocr_conf_threshold': str(st.get('ocr_conf_threshold', defaults['ocr_conf_threshold']) or defaults['ocr_conf_threshold']),
    })

    profile = session.get('profile', {}) or {}
    current_user_name = (profile.get('full_name') or '').strip()

    return render_template(
        'settings.html',
        settings=page_settings,
        saved=saved,
        deleted=deleted,
        current_user_name=current_user_name,
    )

@app.route('/settings/update', methods=['POST'])
def settings_update():
    """Persist lightweight user settings in session."""
    data = request.get_json(silent=True) or {}
    st = session.get('settings', {}) or {}
    for k in ('yt_langs','stt_task','cookie_src','pdf_theme','ocr_engine','ocr_conf_threshold'):
        v = data.get(k)
        if v is not None:
            st[k] = v
    session['settings'] = st
    return jsonify({'success': True, 'settings': st})

@app.route('/profile', methods=['GET', 'POST'])
def profile():
    """Simple session-backed user profile page."""
    current = session.get('profile', {}) or {}

    if request.method == 'POST':
        def _clip(value, max_len):
            return (value or '').strip()[:max_len]

        updated = {
            'full_name': _clip(request.form.get('full_name', ''), 80),
            'email': _clip(request.form.get('email', ''), 120),
            'phone': _clip(request.form.get('phone', ''), 25),
            'date_of_birth': _clip(request.form.get('date_of_birth', ''), 20),
            'city': _clip(request.form.get('city', ''), 80),
            'country': _clip(request.form.get('country', ''), 80),
            'institution': _clip(request.form.get('institution', ''), 120),
            'course': _clip(request.form.get('course', ''), 120),
            'year_level': _clip(request.form.get('year_level', ''), 40),
            'interests': _clip(request.form.get('interests', ''), 250),
            'learning_goal': _clip(request.form.get('learning_goal', ''), 350),
            'linkedin': _clip(request.form.get('linkedin', ''), 200),
            'github': _clip(request.form.get('github', ''), 200),
            'bio': _clip(request.form.get('bio', ''), 800),
            'avatar_url': (current.get('avatar_url') or '').strip(),
        }

        avatar = request.files.get('avatar')
        if avatar and avatar.filename:
            ext = os.path.splitext(avatar.filename)[1].lower()
            allowed_ext = {'.png', '.jpg', '.jpeg', '.webp', '.gif'}
            if ext not in allowed_ext:
                return render_template(
                    'profile.html',
                    profile=updated,
                    saved=False,
                    error='Invalid image type. Use PNG, JPG, JPEG, WEBP, or GIF.'
                )

            stamp = datetime.now().strftime('%Y%m%d%H%M%S%f')
            filename = secure_filename(f'profile_{stamp}{ext}')
            save_path = os.path.join(app.config['IMAGE_FOLDER'], filename)
            avatar.save(save_path)
            updated['avatar_url'] = url_for('static', filename=f'images/{filename}')

        session['profile'] = updated
        return render_template('profile.html', profile=updated, saved=True, error='')

    return render_template('profile.html', profile=current, saved=False, error='')

@app.route('/ocr/images/queue', methods=['POST'])
def ocr_images_queue():
    """Queue multiple images for asynchronous OCR processing.

    Form-Data:
      - images: multiple file inputs
      - engine: optional (tesseract|easyocr|auto)
    Response JSON:
      - job_id or error
    """
    try:
        from tasks import enqueue_batch  # type: ignore
    except Exception:
        return jsonify({'error': 'Background queue unavailable.'}), 503
    files = request.files.getlist('images')
    if not files:
        return jsonify({'error': 'No images provided.'}), 400
    blobs = []
    for f in files:
        if not f.filename.lower().endswith(('.png','.jpg','.jpeg','.bmp','.tif','.tiff','.webp')):
            continue
        blobs.append(f.read())
    if not blobs:
        return jsonify({'error': 'No supported image types.'}), 400
    engine = (request.form.get('engine') or (session.get('settings',{}) or {}).get('ocr_engine') or 'auto').lower()
    try:
        job = enqueue_batch(blobs, engine)
    except Exception as e:
        return jsonify({'error': f'Queueing failed: {e}'}), 500
    return jsonify({'queued': True, 'job_id': job.get_id()})

@app.route('/ocr/images/status/<job_id>')
def ocr_images_status(job_id):
    """Poll queued OCR job status."""
    try:
        from tasks import get_queue  # type: ignore
        q = get_queue()
        if not q:
            return jsonify({'error': 'Queue unavailable'}), 503
        job = q.fetch_job(job_id)
        if not job:
            return jsonify({'error': 'Job not found'}), 404
        if job.is_finished:
            return jsonify({'status': 'finished', 'result': job.result})
        if job.is_failed:
            return jsonify({'status': 'failed', 'error': str(job.exc_info)[-500:]})
        return jsonify({'status': 'running'})
    except Exception as e:
        return jsonify({'error': f'Status check failed: {e}'}), 500

@app.route('/settings/last_ingest')
def settings_last_ingest():
    try:
        return jsonify(session.get('last_ingest', {}) or {})
    except Exception:
        return jsonify({})
 
# ---------------- Additional file extractors ---------------- #
def extract_content_from_word(doc_bytes):
    """
    Extracts content from a Word document (.docx or .doc) as a hierarchy of topics.
    """
    import io
    hierarchy = []
    try:
        doc_stream = io.BytesIO(doc_bytes)
        document = Document(doc_stream)
        current_topic = None
        for para in document.paragraphs:
            text = para.text.strip()
            if not text:
                continue
            if para.style.name.startswith('Heading'):
                if current_topic:
                    hierarchy.append(current_topic)
                current_topic = {'title': text, 'content': [], 'images': []}
            else:
                if current_topic:
                    current_topic['content'].append(text)
                else:
                    current_topic = {'title': 'Untitled', 'content': [text], 'images': []}
        if current_topic:
            hierarchy.append(current_topic)
    except Exception as e:
        logger.error(f"Error extracting content from Word: {e}")
    return hierarchy

def extract_content_from_ppt(ppt_bytes):
    """
    Extracts content from a PowerPoint file (.pptx or .ppt) as a hierarchy of topics.
    """
    import io
    hierarchy = []
    try:
        ppt_stream = io.BytesIO(ppt_bytes)
        presentation = Presentation(ppt_stream)
        for i, slide in enumerate(presentation.slides):
            title = None
            content = []
            images = []
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    if not title:
                        title = shape.text.strip()
                    else:
                        content.append(shape.text.strip())
                if shape.shape_type == 13:  # PICTURE
                    images.append('PPT_IMAGE_PLACEHOLDER')
            hierarchy.append({'title': title or f'Slide {i+1}', 'content': content, 'images': images})
    except Exception as e:
        logger.error(f"Error extracting content from PPT: {e}")
    return hierarchy

@app.route('/review/<content_id>', methods=['GET', 'POST'])
def review_notes(content_id):
    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(content_id)

    # If async job already completed, hydrate session from async result cache.
    if not content_hierarchy:
        with ASYNC_LOCK:
            ready_content = ASYNC_CONTENT_RESULTS.get(content_id)
            ready_diagrams = ASYNC_DIAGRAM_RESULTS.get(content_id)
            ready_tables = ASYNC_TABLE_RESULTS.get(content_id)
        if ready_content:
            content_storage[content_id] = ready_content
            session['content_storage'] = content_storage
            content_hierarchy = ready_content
            if ready_diagrams:
                ds = session.get('diagrams_storage', {})
                ds[content_id] = ready_diagrams
                session['diagrams_storage'] = ds
            if ready_tables:
                ts = session.get('tables_storage', {})
                ts[content_id] = ready_tables
                session['tables_storage'] = ts

    if not content_hierarchy:
        # Try to restore from disk backup
        restored = _load_content_backup(content_id)
        if restored:
            content_storage[content_id] = restored
            session['content_storage'] = content_storage
            content_hierarchy = restored
        else:
            with ASYNC_LOCK:
                st = ASYNC_STATUS.get(content_id)
            if st and st.get('status') in ('pending', 'processing'):
                content_hierarchy = []
            else:
                return "No content found.", 404
    if request.method == 'POST':
        action = request.form.get("action")
        if action == "edit":
            return redirect(url_for('edit_notes', content_id=content_id))
        elif action == "download":
            pdf_path = generate_pdf(content_hierarchy)
            pdf_filename = os.path.basename(pdf_path)
            return jsonify({'download_url': url_for('download_pdf', filename=pdf_filename)})
    if content_hierarchy:
        # Do not block the review page waiting for dozens of image downloads.
        # The template already renders remote images through proxy_image and lazy fallback.
        # Keep the old pre-conversion path only when explicitly requested.
        if (request.args.get('precache_images') or '').strip() == '1':
            try:
                changed = False
                for t in content_hierarchy:
                    imgs = t.get('images', []) or []
                    new_imgs = []
                    for img in imgs:
                        url = ''
                        label = ''
                        if isinstance(img, dict):
                            url = (img.get('url') or '').strip()
                            label = img.get('label') or ''
                        elif isinstance(img, str):
                            url = img.strip()
                        if url.startswith('//'):
                            url = 'https:' + url
                        if url.startswith('http://') or url.startswith('https://'):
                            lp = _download_image_if_needed(url, app.config['IMAGE_FOLDER'])
                            if lp:
                                new_imgs.append({'url': os.path.basename(lp), 'label': label})
                                changed = True
                            else:
                                new_imgs.append({'url': url, 'label': label})
                        else:
                            new_imgs.append({'url': url, 'label': label})
                    t['images'] = new_imgs
                if changed:
                    content_storage[content_id] = content_hierarchy
                    session['content_storage'] = content_storage
                    _save_content_backup(content_id, content_hierarchy)
            except Exception as e:
                logger.warning(f"Pre-convert images in review failed: {e}")
    
    # Clean only when content is available.
    if content_hierarchy:
        content_hierarchy = _clean_content_hierarchy(content_hierarchy)
        # Process code blocks for syntax highlighting
        content_hierarchy = _format_content_with_code_highlighting(content_hierarchy)

    intro_mode = (request.args.get('intro') or '').strip().lower()
    processing_live = (request.args.get('live') or '').strip() == '1' and not bool(content_hierarchy)
    show_processing_intro = intro_mode in ('typing', 'final') or processing_live

    # Build final content lines for typewriter reveal (only when final notes are available).
    typewriter_lines = []
    if content_hierarchy:
        try:
            for topic in content_hierarchy:
                title = str(topic.get('title') or '').strip()
                if title:
                    typewriter_lines.append(title)
                for ln in (topic.get('content') or []):
                    txt = str(ln).strip()
                    if txt:
                        typewriter_lines.append(txt)
                    if len(typewriter_lines) >= 36:
                        break
                if len(typewriter_lines) >= 36:
                    break
        except Exception:
            typewriter_lines = []

    if not typewriter_lines:
        typewriter_lines = ['Final notes ready.', 'Opening your review workspace...']

    return render_template(
        'review_notes.html',
        content_hierarchy=content_hierarchy,
        content_id=content_id,
        show_processing_intro=show_processing_intro,
        processing_live=processing_live,
        intro_mode=intro_mode,
        typewriter_lines=typewriter_lines
    )

@app.route('/download_pdf/<filename>')
def download_pdf(filename):
    """Endpoint to download the generated PDF."""
    pdf_path = os.path.join(app.config['OUTPUT_FOLDER'], filename)
    if not os.path.exists(pdf_path):
        return "File not found.", 404
    # Explicitly set download name and mimetype for compatibility with newer Werkzeug/Flask
    return send_file(
        pdf_path,
        as_attachment=True,
        download_name=os.path.basename(pdf_path),
        mimetype='application/pdf'
    )

@app.route('/edit_notes/<content_id>', methods=['GET', 'POST'])
def edit_notes(content_id):
    def _normalize_content_lines_for_edit(content_value):
        """Convert mixed content (list/string with literal '\\n') into clean line list for Edit UI."""
        lines = []
        if isinstance(content_value, list):
            raw_items = content_value
        elif isinstance(content_value, str):
            raw_items = [content_value]
        else:
            raw_items = [str(content_value)] if content_value is not None else []

        for item in raw_items:
            text = str(item or '')
            if not text:
                continue
            # Normalize both real newlines and escaped newlines from upstream parsing.
            text = text.replace('\r\n', '\n').replace('\r', '\n').replace('\\n', '\n')
            for part in text.split('\n'):
                part = part.strip()
                if part:
                    lines.append(part)
        return lines

    def _expand_topics_for_edit(topics):
        """Flatten nested subtopics so Edit page can show every section as an editable topic."""
        normalized = _ensure_topic_dicts(topics)
        expanded = []
        for topic in normalized:
            if not isinstance(topic, dict):
                continue

            base_topic = {
                'title': str(topic.get('title') or 'Untitled'),
                'content': _normalize_content_lines_for_edit(topic.get('content') or []),
                'images': topic.get('images', []) if isinstance(topic.get('images', []), list) else [],
                'subtopics': []
            }
            expanded.append(base_topic)

            # Edit UI currently works with top-level topics only; expose subtopics as topics.
            for sub in (topic.get('subtopics') or []):
                if not isinstance(sub, dict):
                    continue
                expanded.append({
                    'title': str(sub.get('title') or f"{base_topic['title']} - Subtopic"),
                    'content': _normalize_content_lines_for_edit(sub.get('content') or []),
                    'images': [],
                    'subtopics': []
                })
        return expanded

    content_storage = session.get('content_storage', {})
    if request.method == 'POST':
        updated_content_str = request.form.get('content_hierarchy', '[]')
        try:
            updated_content = json.loads(updated_content_str)
            if not isinstance(updated_content, list):
                raise json.JSONDecodeError("JSON is not a list", updated_content_str, 0)
            updated_content = _ensure_topic_dicts(updated_content)

            # Defensive normalization: convert literal "\\n" artifacts into real line items.
            for topic in updated_content:
                if not isinstance(topic, dict):
                    continue

                def _normalize_lines(values):
                    out = []
                    if isinstance(values, str):
                        values = [values]
                    if not isinstance(values, list):
                        values = [str(values)] if values is not None else []
                    for v in values:
                        txt = str(v or '').replace('\r\n', '\n').replace('\r', '\n').replace('\\n', '\n')
                        for part in txt.split('\n'):
                            part = part.strip()
                            if part:
                                out.append(part)
                    return out

                topic['content'] = _normalize_lines(topic.get('content') or [])
                subs = topic.get('subtopics') or []
                if isinstance(subs, list):
                    for sub in subs:
                        if isinstance(sub, dict):
                            sub['content'] = _normalize_lines(sub.get('content') or [])
        except json.JSONDecodeError as e:
            logger.error(f"JSON Decode Error: {e}")
            return jsonify({'error': 'Invalid data format received. Could not save.'}), 400

        # Collect existing local image filenames referenced BEFORE update (for cleanup)
        prev_content = content_storage.get(content_id) or []
        prev_locals = set()
        try:
            for t in prev_content:
                for img in t.get('images', []) or []:
                    name = None
                    if isinstance(img, dict):
                        url = img.get('url') or ''
                        if url and not url.lower().startswith('http'):
                            name = os.path.basename(url)
                    elif isinstance(img, str):
                        if img and not img.lower().startswith('http'):
                            name = os.path.basename(img)
                    if name:
                        prev_locals.add(name)
        except Exception:
            prev_locals = set()

        # Convert any data URL or web/proxy images in updated_content to local files and rewrite references
        try:
            from urllib.parse import urlparse, parse_qs

            def _resolve_original_url(u: str) -> str:
                """Return the original image URL. If this is a /proxy_image?url=..., extract url param."""
                if not isinstance(u, str):
                    return ''
                u = u.strip()
                if not u:
                    return ''
                # If it's an absolute URL to our proxy, pull the target url param
                try:
                    parsed = urlparse(u)
                    # path may be /proxy_image or contain it
                    if parsed.path.endswith('/proxy_image'):
                        qs = parse_qs(parsed.query or '')
                        target = qs.get('url', [''])[0]
                        if target:
                            return target
                except Exception:
                    pass
                return u

            for t in updated_content:
                imgs = t.get('images', []) or []
                new_imgs = []
                for img in imgs:
                    if isinstance(img, dict):
                        url = img.get('url') or ''
                        label = img.get('label')
                        if isinstance(url, str):
                            # data URL
                            if url.startswith('data:'):
                                local_path = _download_image_if_needed(url, app.config['IMAGE_FOLDER'])
                                if local_path:
                                    new_imgs.append({'url': os.path.basename(local_path), 'label': label})
                                else:
                                    continue
                            else:
                                # http(s) or proxied
                                resolved = _resolve_original_url(url)
                                if resolved.startswith('http://') or resolved.startswith('https://') or resolved.startswith('//'):
                                    local_path = _download_image_if_needed(resolved, app.config['IMAGE_FOLDER'])
                                    if local_path:
                                        new_imgs.append({'url': os.path.basename(local_path), 'label': label})
                                    else:
                                        # If download fails, keep original reference as last resort
                                        new_imgs.append(img)
                                else:
                                    # already local filename or relative
                                    new_imgs.append(img)
                    elif isinstance(img, str):
                        s = img.strip()
                        if s.startswith('data:'):
                            local_path = _download_image_if_needed(s, app.config['IMAGE_FOLDER'])
                            if local_path:
                                new_imgs.append(os.path.basename(local_path))
                            else:
                                continue
                        else:
                            resolved = _resolve_original_url(s)
                            if resolved.startswith('http://') or resolved.startswith('https://') or resolved.startswith('//'):
                                local_path = _download_image_if_needed(resolved, app.config['IMAGE_FOLDER'])
                                if local_path:
                                    new_imgs.append(os.path.basename(local_path))
                                else:
                                    # keep original on failure
                                    new_imgs.append(s)
                            else:
                                new_imgs.append(s)
                    else:
                        # ignore invalid entries
                        pass
                t['images'] = new_imgs
        except Exception as e:
            logger.warning(f"Failed processing data URL images during save: {e}")

        # Save new content
        content_storage[content_id] = updated_content
        session['content_storage'] = content_storage
        logger.info(f"Content for {content_id} updated successfully.")

        # Collect current local image filenames referenced AFTER update
        curr_locals = set()
        try:
            for t in updated_content:
                for img in t.get('images', []) or []:
                    name = None
                    if isinstance(img, dict):
                        url = img.get('url') or ''
                        if url and not url.lower().startswith('http'):
                            name = os.path.basename(url)
                    elif isinstance(img, str):
                        if img and not img.lower().startswith('http'):
                            name = os.path.basename(img)
                    if name:
                        curr_locals.add(name)
        except Exception:
            curr_locals = set()

        # Delete orphaned files: in previous but not in current
        try:
            to_delete = prev_locals - curr_locals
            for name in to_delete:
                path = os.path.join(app.config['IMAGE_FOLDER'], name)
                if os.path.exists(path):
                    try:
                        os.remove(path)
                        logger.info(f"Deleted orphaned image: {path}")
                    except Exception as e:
                        logger.warning(f"Failed to delete orphaned image {path}: {e}")
        except Exception as e:
            logger.warning(f"Cleanup orphaned images skipped: {e}")
        
        # Try generating a PDF, but don't fail the save if it errors
        download_url = None
        try:
            pdf_path = generate_pdf(updated_content)
            pdf_filename = os.path.basename(pdf_path)
            download_url = url_for('download_pdf', filename=pdf_filename)
        except Exception as e:
            logger.warning(f"PDF generation failed during save for {content_id}: {e}")

        return jsonify({
            'success': True,
            'download_url': download_url,
            'review_url': url_for('review_notes', content_id=content_id)
        })

    content_hierarchy = content_storage.get(content_id)
    if not content_hierarchy:
        restored = _load_content_backup(content_id)
        if restored:
            content_storage[content_id] = restored
            session['content_storage'] = content_storage
            content_hierarchy = restored
        else:
            return render_template('error.html', message="Content not found. It might have expired."), 404

    # Ensure Edit view includes all sections visible in Review by flattening subtopics.
    expanded_for_edit = _expand_topics_for_edit(content_hierarchy)
    if expanded_for_edit != content_hierarchy:
        content_storage[content_id] = expanded_for_edit
        session['content_storage'] = content_storage
        content_hierarchy = expanded_for_edit
    else:
        content_hierarchy = expanded_for_edit
    
    return render_template('edit_notes.html', content_hierarchy=content_hierarchy, content_id=content_id)

@app.route('/generate_and_download_pdf/<content_id>', methods=['GET'])
def generate_and_download_pdf(content_id):
    import copy
    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(content_id)
    if not content_hierarchy:
        # Try to restore from disk backup like other routes
        restored = _load_content_backup(content_id)
        if restored:
            content_storage[content_id] = restored
            session['content_storage'] = content_storage
            content_hierarchy = restored
        else:
            return render_template('error.html', message="Could not find content to generate PDF. Please try saving again."), 404

    content_for_pdf = _ensure_topic_dicts(copy.deepcopy(content_hierarchy))

    for topic in content_for_pdf:
        cleaned_images = []
        for img_item in topic.get('images', []):
            if isinstance(img_item, dict):
                img_url = img_item.get('url', '')
                img_label = img_item.get('label', '')
                if request.host_url in img_url:
                    cleaned_images.append({'url': os.path.basename(img_url), 'label': img_label})
                else:
                    cleaned_images.append({'url': img_url, 'label': img_label})
            else: # old format
                if request.host_url in img_item:
                    cleaned_images.append(os.path.basename(img_item))
                else:
                    cleaned_images.append(img_item)
        topic['images'] = cleaned_images
    
    pdf_path = generate_pdf(content_for_pdf)
    if not pdf_path or not os.path.exists(pdf_path):
        logger.error(f"PDF generation returned invalid path: {pdf_path}")
        return render_template('error.html', message="Failed to generate PDF. Please try again."), 500
    return send_file(
        pdf_path,
        as_attachment=True,
        download_name=os.path.basename(pdf_path),
        mimetype='application/pdf'
    )


@app.route('/save_edits', methods=['POST'])
def save_edits():
    data = request.get_json()
    content_id = data.get("content_id")
    updated_content = data.get("content_hierarchy")
    content_storage = session.get('content_storage', {})
    if content_id and updated_content:
        old_content = content_storage.get(content_id, [])

        for i, topic in enumerate(updated_content):
            if i < len(old_content):
                if 'images' not in topic or not topic['images']:
                    topic['images'] = old_content[i].get('images', [])

        content_storage[content_id] = updated_content
        session['content_storage'] = content_storage
        return jsonify({'message': 'Content saved successfully'})
    return jsonify({'error': 'Invalid data'}), 400

# ----------------- Flask routes ----------------- #

# Route to serve uploaded images
@app.route('/static/images/<path:filename>')
def serve_static_image(filename):
    return send_from_directory(app.config['IMAGE_FOLDER'], filename)


@app.route('/upload_image', methods=['POST'])
def upload_image():
    content_id = request.form.get("content_id")
    topic_index = int(request.form.get("topic_index", 0))
    content_storage = session.get('content_storage', {})

    if 'image' not in request.files:
        return jsonify({'error': 'No image part in the request'}), 400

    image = request.files['image']
    if image.filename == '':
        return jsonify({'error': 'No selected file'}), 400

    filename = secure_filename(f"{int(datetime.now().timestamp()*1000)}_{image.filename}")
    image_fs_path = os.path.join(app.config['IMAGE_FOLDER'], filename)
    image.save(image_fs_path)

    image_url = url_for('serve_image', filename=filename)

    if content_id in content_storage and 0 <= topic_index < len(content_storage[content_id]):
        content_storage[content_id][topic_index].setdefault('images', []).append(filename)
        session['content_storage'] = content_storage
        logger.info(f"Image {filename} added to topic {topic_index} for content_id {content_id}")
        return jsonify({'success': True, 'image_url': image_url, 'filename': filename})
    else:
        logger.error(f"Invalid content_id {content_id} or topic_index {topic_index} for image upload")
        return jsonify({'error': 'Invalid content or topic index'}), 400

# ---------------- Image removal (fixed and single definition) ---------------- #
@app.route('/remove_image', methods=['POST'])
def remove_image():
    """Remove an image from a topic and delete the file if it exists.

    Expected JSON body:
    {
        "content_id": str,
        "topic_index": int,
        "image": str  # filename or full URL
    }
    """
    data = request.get_json(silent=True) or {}
    content_id = data.get('content_id')
    topic_index = data.get('topic_index')
    image_url_to_remove = data.get('image')

    if content_id is None or topic_index is None or not image_url_to_remove:
        logger.error(f"remove_image: Missing data (content_id={content_id}, topic_index={topic_index}, image={image_url_to_remove})")
        return jsonify({'error': 'Missing data for image removal.'}), 400

    content_storage = session.get('content_storage', {})
    if content_id not in content_storage:
        logger.error(f"remove_image: Content {content_id} not found in session.")
        return jsonify({'error': 'Content not found or session expired.'}), 404

    try:
        idx = int(topic_index)
        hierarchy = content_storage[content_id]
        if not (0 <= idx < len(hierarchy)):
            return jsonify({'error': 'Invalid topic index.'}), 400

        topic = hierarchy[idx]
        images_list = topic.get('images', [])
        target = os.path.basename(str(image_url_to_remove))

        new_list = []
        found = False
        for item in images_list:
            if isinstance(item, dict):
                cur = os.path.basename(item.get('url', ''))
            else:
                cur = os.path.basename(str(item))
            if cur == target:
                found = True
            else:
                new_list.append(item)

        if not found:
            logger.warning(f"remove_image: Image {target} not found in topic {idx}")
            return jsonify({'error': 'Image not found in the specified topic.'}), 404

        topic['images'] = new_list
        content_storage[content_id] = hierarchy
        session['content_storage'] = content_storage

        # Delete physical file (best-effort)
        try:
            safe_name = secure_filename(target)
            path = os.path.join(app.config['IMAGE_FOLDER'], safe_name)
            if os.path.exists(path):
                os.remove(path)
                logger.info(f"Deleted image file: {path}")
        except Exception as e:
            logger.error(f"remove_image: file delete failed for {target}: {e}")

        return jsonify({'success': True})

    except Exception as e:
        logger.error("remove_image: unexpected error", exc_info=True)
        return jsonify({'error': 'An internal server error occurred.'}), 500

# ---------------- AI Assist Endpoint ---------------- #
@app.route('/ai_assist', methods=['POST'])
def ai_assist():
    """Apply AI instructions to the current content hierarchy.

    Request JSON:
    - content_id: str
    - instruction: str
    - content_hierarchy: list (current editor state)
    """
    data = request.get_json(silent=True) or {}
    content_id = data.get('content_id')
    instruction = (data.get('instruction') or '').strip()
    provided_hierarchy = data.get('content_hierarchy')

    if not content_id or not instruction or not isinstance(provided_hierarchy, list):
        return jsonify({'error': 'Missing content_id, instruction, or content.'}), 400

    # Choose provider (Google only)
    provider = 'google' if (GOOGLE_API_KEY and genai) else None

    # Build prompt
    system_prompt = (
        "You are an expert technical editor. You will receive a JSON content hierarchy with topics, bullets, and images. "
        "Follow the user's instruction exactly: summarize, merge duplicates/overlaps, rewrite in simpler language, or any combination. "
        "Constraints: Return ONLY valid JSON list of topics. Preserve titles unless asked to change. Limit bullets per topic to 5-8 when summarizing. "
        "You may add/remove/replace IMAGES for any topic. Prefer full http(s) URLs for new images; local filenames are allowed. "
        "JSON shape: [{title:str, content:list[str], images:list[dict|string], subtopics:list}]."
    )
    user_payload = {
        'instruction': instruction,
        'content_hierarchy': provided_hierarchy,
        'notes': 'Preserve image URLs/filenames as-is. Keep content concise and structured. Deduplicate overlapping topics when asked.'
    }

    def _normalize_title(t):
        import re
        s = (t or '').lower()
        s = re.sub(r"[^a-z0-9\s]", " ", s)
        tokens = [w for w in s.split() if w not in {'the','of','and','a','an','in','on','for','to','with','by','is','are'}]
        return set(tokens)

    def _jaccard(a, b):
        if not a or not b: return 0.0
        inter = len(a & b)
        union = len(a | b) or 1
        return inter / union

    def _dedup_lines(lines):
        seen = set(); out = []
        for ln in lines:
            key = ' '.join(str(ln).split())
            if key and key not in seen:
                seen.add(key); out.append(key)
        return out

    def _simplify_text(s):
        # very naive simplifier: remove parentheticals, shorten long lines, simpler synonyms
        import re, textwrap
        simp = {
            'utilize':'use','approximately':'about','demonstrate':'show','assistance':'help','commence':'start','terminate':'end',
            'modification':'change','subsequently':'then','prior':'before','subsequent':'after','nevertheless':'but','furthermore':'also'
        }
        s = re.sub(r"\([^\)]*\)", "", str(s))
        words = s.split()
        words = [simp.get(w.lower(), w) for w in words]
        s = ' '.join(words)
        s = re.sub(r"\s+", " ", s).strip()
        # Limit to ~24 words for clarity
        s_words = s.split()
        if len(s_words) > 24:
            s = ' '.join(s_words[:24]) + '…'
        return s

    def _sentence_tokenize(text):
        import re
        text = str(text).replace('\n', ' ').strip()
        # split on . ! ? ; with spaces, keep simple
        parts = re.split(r'[\.\!\?;]+\s*', text)
        return [p.strip() for p in parts if p and len(p.strip()) > 2]

    def _summarize_lines_to_bullets(lines, n=5):
        # Build sentences and score by word frequency (stopword filtered)
        import re
        STOP = {'the','of','and','a','an','in','on','for','to','with','by','is','are','was','were','as','that','this','it','at','or','be','from','into','over','can','you','your','we','our'}
        sentences = []
        for ln in lines:
            sentences.extend(_sentence_tokenize(ln))
        if not sentences:
            return _dedup_lines(lines)[:n]
        # word freq
        freq = {}
        for s in sentences:
            for w in re.findall(r'[a-zA-Z0-9]+', s.lower()):
                if w in STOP or len(w) < 2: continue
                freq[w] = freq.get(w, 0) + 1
        # sentence scores
        scored = []
        for s in sentences:
            score = 0
            for w in re.findall(r'[a-zA-Z0-9]+', s.lower()):
                if w in STOP: continue
                score += freq.get(w, 0)
            scored.append((score, s))
        scored.sort(key=lambda x: x[0], reverse=True)
        # pick top n with diversity
        chosen = []
        used = set()
        for _, s in scored:
            key = ' '.join(s.lower().split()[:6])
            if key in used: continue
            used.add(key)
            # compress long sentences
            words = s.split()
            if len(words) > 28:
                s = ' '.join(words[:28]) + '…'
            chosen.append(s)
            if len(chosen) >= n: break
        return chosen

    def safe_fallback_summarize(h, max_bullets=5):
        out = []
        for t in h:
            title = t.get('title', '')
            content = t.get('content', [])
            bullets = _summarize_lines_to_bullets(content, n=max_bullets)
            out.append({'title': title, 'content': bullets, 'images': t.get('images', []), 'subtopics': t.get('subtopics', [])})
        return out

    def safe_fallback_merge(h):
        # Merge topics with similar titles or very overlapping bullets
        groups = []  # list of (norm_tokens, merged_topic)
        for t in h:
            tokens = _normalize_title(t.get('title'))
            placed = False
            for i,(tok, mt) in enumerate(groups):
                # also consider content similarity
                t_tokens = _normalize_title(' '.join(t.get('content', [])[:5]))
                mt_tokens = _normalize_title(' '.join(mt.get('content', [])[:5]))
                similar = max(_jaccard(tokens, tok), _jaccard(t_tokens, mt_tokens))
                if similar >= 0.55:
                    # merge
                    mt['content'] = _dedup_lines(mt.get('content', []) + t.get('content', []))
                    mt['images'] = (mt.get('images', []) or []) + (t.get('images', []) or [])
                    placed = True
                    # expand token set
                    groups[i] = (tok | tokens, mt)
                    break
            if not placed:
                groups.append((tokens, {
                    'title': t.get('title',''),
                    'content': _dedup_lines(t.get('content', [])),
                    'images': t.get('images', []),
                    'subtopics': t.get('subtopics', [])
                }))
        # sort by title
        merged = [mt for _,mt in groups]
        return merged

    def safe_fallback_rewrite(h):
        out = []
        for t in h:
            new_content = [_simplify_text(c) for c in t.get('content', [])]
            out.append({'title': _simplify_text(t.get('title','')), 'content': new_content, 'images': t.get('images', []), 'subtopics': t.get('subtopics', [])})
        return out

    def apply_intent(h, instruction):
        inst = (instruction or '').lower()
        do_summarize = any(k in inst for k in ['summarize','summary','shorten','condense','bullet','bullets','key points','keypoints','tl;dr'])
        do_merge = any(k in inst for k in ['merge','dedup','de-duplicate','overlap','combine','group similar','remove duplicates','unify'])
        do_rewrite = any(k in inst for k in ['rewrite','simpler','clarify','plain english','improve clarity','rephrase','make easy','simplify'])
        result = h
        if do_merge:
            result = safe_fallback_merge(result)
        if do_summarize:
            # detect bullets count like "to 5 bullets"
            import re
            m = re.search(r"(\d+)\s*bullets", inst)
            n = int(m.group(1)) if m else 5
            result = safe_fallback_summarize(result, max_bullets=max(1, min(n, 10)))
        if do_rewrite:
            result = safe_fallback_rewrite(result)
        # If nothing matched, just return original to avoid destructive changes
        return result

    try:
        result_json = None
        if provider == 'google':
            try:
                genai.configure(api_key=_google_api_key())
                model = genai.GenerativeModel(_google_model_name())
                resp = model.generate_content([
                    system_prompt + " Return only JSON.",
                    json.dumps(user_payload)
                ])
                text = resp.text
                result_json = json.loads(text)
            except Exception as e:
                logger.error(f"Google GenAI error: {e}")

        if result_json is None:
            logger.info('Falling back to built-in editor logic (no API or error).')
            result_json = apply_intent(provided_hierarchy, instruction)

        # Update session content with AI result
        content_storage = session.get('content_storage', {})
        content_storage[content_id] = result_json
        session['content_storage'] = content_storage
        return jsonify({'success': True, 'content_id': content_id})
    except Exception:
        logger.exception('ai_assist failed')
        return jsonify({'error': 'AI assist failed.'}), 500

# ---------------- AI Quiz Generation ---------------- #
@app.route('/ai_quiz/<content_id>', methods=['GET'])
def ai_quiz(content_id):
    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(content_id)
    if not content_hierarchy:
        return render_template('error.html', message="No content for quiz generation."), 404

    quiz = []
    provider = 'google' if (GOOGLE_API_KEY and genai) else 'none'

    try:
        prompt = (
            "Create 8 mixed questions (MCQs with 4 options and short answers) from the provided JSON notes. "
            "Return strictly JSON array of objects with keys: question, options(optional list of 4 strings), answer."
        )
        payload = { 'notes': content_hierarchy }
        if provider == 'google':
            genai.configure(api_key=_google_api_key())
            model = genai.GenerativeModel(_google_model_name())
            resp = model.generate_content([prompt+" Return only JSON.", json.dumps(payload)])
            quiz = json.loads(resp.text)
        else:
            # fallback simple quiz
            for t in content_hierarchy[:8]:
                title = t.get('title','Topic')
                items = t.get('content', [])
                q = f"What is a key point about {title}?"
                ans = items[0] if items else title
                quiz.append({'question': q, 'answer': ans})
    except Exception:
        logger.exception('Quiz generation failed; using fallback.')
        for t in content_hierarchy[:8]:
            title = t.get('title','Topic')
            items = t.get('content', [])
            q = f"What is a key point about {title}?"
            ans = items[0] if items else title
            quiz.append({'question': q, 'answer': ans})

    return render_template('quiz.html', quiz=quiz, content_id=content_id)


@app.route('/ai_chat/<content_id>', methods=['GET', 'POST'])
def ai_chat(content_id):
    """AI Study Assistant - Chat with your notes"""
    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(content_id)

    # Recover content when session state is missing (common after refresh/restart).
    if not content_hierarchy:
        with ASYNC_LOCK:
            ready_content = ASYNC_CONTENT_RESULTS.get(content_id)
        if ready_content:
            content_storage[content_id] = ready_content
            session['content_storage'] = content_storage
            content_hierarchy = ready_content

    if not content_hierarchy:
        restored = _load_content_backup(content_id)
        if restored:
            content_storage[content_id] = restored
            session['content_storage'] = content_storage
            content_hierarchy = restored

    if not content_hierarchy:
        return render_template('error.html', message="No content found for chat."), 404
    
    chat_history = session.get(f'chat_history_{content_id}', [])
    
    if request.method == 'POST':
        user_question = request.form.get('question', '').strip()
        if user_question:
            provider = 'google' if (_google_api_key() and genai) else 'none'
            answer = "AI is not configured."
            
            if provider == 'google':
                # Try multiple model names with correct format
                model_names = _get_available_gemini_models()
                
                for model_name in model_names:
                    try:
                        genai.configure(api_key=_google_api_key())
                        model = genai.GenerativeModel(model_name)
                        
                        # Build context from notes
                        context = "Here are the user's notes:\n\n"
                        for topic in content_hierarchy:
                            context += f"**{topic.get('title', 'Untitled')}**\n"
                            for item in topic.get('content', [])[:5]:  # Limit items per topic
                                context += f"- {item}\n"
                            context += "\n"
                        
                        prompt = f"{context}\n\nUser Question: {user_question}\n\nProvide a clear, helpful answer based on the notes above."
                        resp = model.generate_content(prompt)
                        answer = resp.text
                        break  # Success, exit loop
                    except Exception as e:
                        logger.warning(f'Chat generation failed with model {model_name}: {str(e)}')
                        if model_name == model_names[-1]:  # Last model attempt
                            answer = "Sorry, I encountered an error processing your question. The AI service may be temporarily unavailable."
            
            chat_history.append({'question': user_question, 'answer': answer})
            session[f'chat_history_{content_id}'] = chat_history
            
            if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
                return jsonify({'answer': answer})
    
    return render_template('ai_chat.html', content_id=content_id, chat_history=chat_history)


@app.route('/ai_summary/<content_id>', methods=['GET'])
def ai_summary(content_id):
    """Smart Summarization - Auto-generate summaries"""
    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(content_id)
    if not content_hierarchy:
        return render_template('error.html', message="No content found for summary."), 404
    
    provider = 'google' if (GOOGLE_API_KEY and genai) else 'none'
    summary = "AI summarization is not configured."
    
    if provider == 'google':
        model_names = _get_available_gemini_models()
        
        for model_name in model_names:
            try:
                genai.configure(api_key=_google_api_key())
                model = genai.GenerativeModel(model_name)
                
                # Build full notes content
                full_content = ""
                for topic in content_hierarchy:
                    full_content += f"{topic.get('title', 'Untitled')}\n"
                    for item in topic.get('content', []):
                        full_content += f"{item}\n"
                    full_content += "\n"
                
                prompt = f"Create a comprehensive summary of the following lecture notes. Include key points, main concepts, and important details:\n\n{full_content}"
                resp = model.generate_content(prompt)
                summary = resp.text
                break
            except Exception as e:
                logger.warning(f'Summary generation failed with model {model_name}: {str(e)}')
                if model_name == model_names[-1]:
                    # Fallback: create basic summary
                    summary = "Summary of Notes:\n\n"
                    for topic in content_hierarchy[:10]:
                        summary += f"• {topic.get('title', 'Untitled')}\n"
                        items = topic.get('content', [])
                        if items:
                            summary += f"  - {items[0]}\n"
    
    return render_template('ai_summary.html', content_id=content_id, summary=summary)


@app.route('/ai_flashcards/<content_id>', methods=['GET'])
def ai_flashcards(content_id):
    """Flashcard Generator - Create flashcards from notes"""
    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(content_id)
    if not content_hierarchy:
        return render_template('error.html', message="No content found for flashcards."), 404
    
    flashcards = []
    provider = 'google' if (GOOGLE_API_KEY and genai) else 'none'
    
    if provider == 'google':
        model_names = _get_available_gemini_models()
        
        for model_name in model_names:
            try:
                genai.configure(api_key=_google_api_key())
                model = genai.GenerativeModel(model_name)
                
                # Build content for flashcard generation
                content_text = ""
                for topic in content_hierarchy:
                    content_text += f"{topic.get('title', 'Untitled')}\n"
                    for item in topic.get('content', [])[:10]:
                        content_text += f"{item}\n"
                
                prompt = (
                    "Create 15-20 flashcards from the following notes. "
                    "Return strictly a JSON array of objects with keys: front (question/term), back (answer/definition). "
                    "Make them concise and educational.\n\n"
                    f"{content_text}"
                )
                resp = model.generate_content(prompt + " Return only valid JSON array.")
                flashcards = json.loads(_clean_ai_text(resp.text))
                break
            except Exception as e:
                logger.warning(f'Flashcard generation failed with model {model_name}: {str(e)}')
                if model_name == model_names[-1]:
                    # Fallback: create simple flashcards
                    for topic in content_hierarchy[:15]:
                        title = topic.get('title', 'Topic')
                        items = topic.get('content', [])
                        if items:
                            flashcards.append({
                                'front': f"What is {title}?",
                                'back': items[0]
                            })
    
    return render_template('ai_flashcards.html', content_id=content_id, flashcards=flashcards)


# ===== Citation Manager Routes =====

@app.route('/citations/<content_id>')
def citations_manager(content_id):
    """Citation manager page"""
    content_storage = session.get('content_storage', {})
    if content_id not in content_storage:
        return "Content not found.", 404
    
    # Get saved citations for this content
    citations_storage = session.get('citations_storage', {})
    citations = citations_storage.get(content_id, [])
    
    return render_template('citations.html', content_id=content_id, citations=citations)

@app.route('/citations/add', methods=['POST'])
def add_citation():
    """Add a new citation"""
    try:
        data = request.get_json()
        content_id = data.get('content_id')
        citation_data = data.get('citation')
        
        if not content_id or not citation_data:
            return jsonify({'error': 'Missing required fields'}), 400
        
        # Initialize citations storage
        citations_storage = session.get('citations_storage', {})
        if content_id not in citations_storage:
            citations_storage[content_id] = []
        
        # Add unique ID to citation
        citation_data['id'] = f"cite_{len(citations_storage[content_id]) + 1}_{datetime.now().timestamp()}"
        citation_data['created'] = datetime.now().isoformat()
        
        citations_storage[content_id].append(citation_data)
        session['citations_storage'] = citations_storage
        
        return jsonify({'success': True, 'citation': citation_data})
    except Exception as e:
        logger.error(f"Error adding citation: {e}")
        return jsonify({'error': str(e)}), 500

@app.route('/citations/format', methods=['POST'])
def format_citation():
    """Format a citation in specified style"""
    try:
        data = request.get_json()
        citation_data = data.get('citation')
        style = data.get('style', 'apa')
        
        if not citation_data:
            return jsonify({'error': 'Missing citation data'}), 400
        
        formatted = _format_citation(citation_data, style)
        
        return jsonify({'success': True, 'formatted': formatted, 'style': style})
    except Exception as e:
        logger.error(f"Error formatting citation: {e}")
        return jsonify({'error': str(e)}), 500

@app.route('/citations/delete', methods=['POST'])
def delete_citation():
    """Delete a citation"""
    try:
        data = request.get_json()
        content_id = data.get('content_id')
        citation_id = data.get('citation_id')
        
        if not content_id or not citation_id:
            return jsonify({'error': 'Missing required fields'}), 400
        
        citations_storage = session.get('citations_storage', {})
        if content_id in citations_storage:
            citations_storage[content_id] = [
                c for c in citations_storage[content_id] if c.get('id') != citation_id
            ]
            session['citations_storage'] = citations_storage
        
        return jsonify({'success': True})
    except Exception as e:
        logger.error(f"Error deleting citation: {e}")
        return jsonify({'error': str(e)}), 500

@app.route('/citations/export', methods=['POST'])
def export_citations():
    """Export citations in specified format"""
    try:
        data = request.get_json()
        content_id = data.get('content_id')
        style = data.get('style', 'apa')
        format_type = data.get('format', 'text')  # text, bibtex, ris
        
        citations_storage = session.get('citations_storage', {})
        citations = citations_storage.get(content_id, [])
        
        if format_type == 'text':
            # Format all citations as text
            formatted_citations = []
            for citation in citations:
                formatted = _format_citation(citation, style)
                formatted_citations.append(formatted)
            
            output = '\n\n'.join(formatted_citations)
            return jsonify({'success': True, 'content': output, 'format': 'text'})
        
        elif format_type == 'bibtex':
            # Generate BibTeX format
            bibtex_entries = []
            for i, citation in enumerate(citations, 1):
                entry_type = citation.get('type', 'misc')
                key = f"{citation.get('authors', ['Unknown'])[0].split()[-1]}{citation.get('year', '0000')}"
                
                entry = f"@{entry_type}{{{key},\n"
                if citation.get('authors'):
                    entry += f"  author = {{{' and '.join(citation['authors'])}}},\n"
                if citation.get('title'):
                    entry += f"  title = {{{citation['title']}}},\n"
                if citation.get('year'):
                    entry += f"  year = {{{citation['year']}}},\n"
                if citation.get('journal'):
                    entry += f"  journal = {{{citation['journal']}}},\n"
                if citation.get('volume'):
                    entry += f"  volume = {{{citation['volume']}}},\n"
                if citation.get('pages'):
                    entry += f"  pages = {{{citation['pages']}}},\n"
                if citation.get('publisher'):
                    entry += f"  publisher = {{{citation['publisher']}}},\n"
                if citation.get('doi'):
                    entry += f"  doi = {{{citation['doi']}}},\n"
                entry += "}\n"
                bibtex_entries.append(entry)
            
            output = '\n'.join(bibtex_entries)
            return jsonify({'success': True, 'content': output, 'format': 'bibtex'})
        
        else:
            return jsonify({'error': 'Unsupported format'}), 400
            
    except Exception as e:
        logger.error(f"Error exporting citations: {e}")
        return jsonify({'error': str(e)}), 500


@app.route('/ai_concepts/<content_id>', methods=['GET'])
def ai_concepts(content_id):
    """Key Concepts Extraction - Extract main ideas"""
    content_storage = session.get('content_storage', {})
    content_hierarchy = content_storage.get(content_id)
    if not content_hierarchy:
        return render_template('error.html', message="No content found for concept extraction."), 404
    
    concepts = []
    provider = 'google' if (GOOGLE_API_KEY and genai) else 'none'
    
    if provider == 'google':
        model_names = _get_available_gemini_models()
        
        for model_name in model_names:
            try:
                genai.configure(api_key=_google_api_key())
                model = genai.GenerativeModel(model_name)
                
                # Build content
                content_text = ""
                for topic in content_hierarchy:
                    content_text += f"{topic.get('title', 'Untitled')}\n"
                    for item in topic.get('content', [])[:10]:
                        content_text += f"{item}\n"
                
                prompt = (
                    "Extract the key concepts and main ideas from these notes. "
                    "Return strictly a JSON array of objects with keys: concept (the main idea/term), "
                    "explanation (brief explanation), importance (why it matters). "
                    "Identify 10-15 key concepts.\n\n"
                    f"{content_text}"
                )
                resp = model.generate_content(prompt + " Return only valid JSON array.")
                concepts = json.loads(_clean_ai_text(resp.text))
                break
            except Exception as e:
                logger.warning(f'Concept extraction failed with model {model_name}: {str(e)}')
                if model_name == model_names[-1]:
                    # Fallback: extract topics as concepts
                    for topic in content_hierarchy[:15]:
                        title = topic.get('title', 'Concept')
                        items = topic.get('content', [])
                        concepts.append({
                            'concept': title,
                            'explanation': items[0] if items else f"Key topic: {title}",
                            'importance': 'Important concept from the lecture notes'
                        })
    
    return render_template('ai_concepts.html', content_id=content_id, concepts=concepts)


@app.route('/ai_bot', methods=['POST'])
def ai_bot():
    """AI Chatbot - General assistant for helping with the app"""
    try:
        data = request.get_json(silent=True) or {}
        user_message = str(data.get('message', '')).strip()
        page_path = str(data.get('page_path', '')).strip()
        page_title = str(data.get('page_title', '')).strip()
        
        if not user_message:
            return jsonify({'error': 'No message provided'}), 400
        
        provider = 'google' if (_google_api_key() and genai) else 'none'
        response_text = "AI assistant is not configured. Please set up your Google API key in the .env file."

        # Keep a short rolling memory so the bot can answer in context and avoid repetition.
        history = session.get('ai_bot_history', []) or []
        recent_turns = history[-8:]
        history_block = []
        for turn in recent_turns:
            uq = str(turn.get('user', '')).strip()
            aq = str(turn.get('assistant', '')).strip()
            if uq:
                history_block.append(f"User: {uq}")
            if aq:
                history_block.append(f"Assistant: {aq}")
        history_text = '\n'.join(history_block) if history_block else 'No prior chat history.'

        website_knowledge = (
            "Notexia website capabilities:\n"
            "- /app: Upload files/URLs/YouTube links and create scanned or generated notes.\n"
            "- /review/<content_id>: Review notes and use AI Smart Features (Chat, Summary, Flashcards, Quiz, Key Concepts).\n"
            "- /edit_notes/<content_id>: Edit and refine notes.\n"
            "- /organize and /dashboard: Manage and browse saved notes.\n"
            "- /tools: Utility hub including converters, OCR tools, YouTube tools, PDF tools, PPT tools, and diagrams.\n"
            "- Export options include PDF, DOCX, and PPTX from review workflows.\n"
            "- If YouTube transcript is unavailable, user can still proceed and generate notes from available context."
        )
        page_context = f"Current page context: {page_title} ({page_path})" if (page_title or page_path) else "Current page context: Unknown"
        
        if provider == 'google':
            # Use the same dynamic model resolution used by other AI routes.
            model_names = _get_available_gemini_models()
            
            for model_name in model_names:
                try:
                    genai.configure(api_key=_google_api_key())
                    model = genai.GenerativeModel(model_name)
                    
                    # System context for the bot
                    system_context = """You are Notexia AI Assistant, a helpful chatbot for a smart study notes application. 
You help users with:
- Understanding how to use the app features
- Tips for creating better notes
- Explaining AI features (Chat with Notes, Flashcards, Quiz, Summary, Key Concepts)
- Study tips and learning strategies
- Answering questions about uploading files, generating notes, and exporting content

Be friendly, concise, and helpful. If asked about technical issues, provide clear step-by-step guidance.
Always answer according to the user's exact input, and avoid repeating the same wording from previous replies.
If the user asks for how-to steps, provide numbered steps with route/page hints when relevant."""
                    
                    prompt = (
                        f"{system_context}\n\n"
                        f"{website_knowledge}\n\n"
                        f"{page_context}\n\n"
                        f"Recent conversation:\n{history_text}\n\n"
                        f"Current user input: {user_message}\n\n"
                        "Assistant response requirements:\n"
                        "- Be specific to the user's question.\n"
                        "- Prefer 2-6 concise lines, or numbered steps when needed.\n"
                        "- Do not copy your previous answer text.\n"
                        "- Mention exact page names/paths only when useful.\n"
                    )
                    resp = model.generate_content(
                        prompt,
                        generation_config={
                            'temperature': 0.7,
                            'top_p': 0.9,
                            'max_output_tokens': 500,
                        },
                    )
                    response_text = (getattr(resp, 'text', None) or '').strip()
                    if response_text:
                        if recent_turns:
                            last_answer = str(recent_turns[-1].get('assistant', '')).strip().lower()
                            if last_answer and response_text.lower() == last_answer:
                                response_text = (
                                    "I understand. Can you share a little more detail about what you want to do right now "
                                    "(for example upload, summarize, flashcards, quiz, or export)?"
                                )
                        break  # Success, exit loop
                    raise ValueError('Empty response from AI model')
                    
                except Exception as e:
                    logger.warning(f'AI bot failed with model {model_name}: {str(e)}')
                    if model_name == model_names[-1]:  # Last model attempt
                        # Provide fallback response based on common questions
                        response_text = _get_fallback_bot_response(user_message)
        else:
            response_text = _get_fallback_bot_response(user_message)

        history.append({
            'user': user_message,
            'assistant': response_text,
            'page_path': page_path,
            'page_title': page_title,
            'ts': datetime.now().isoformat(timespec='seconds'),
        })
        session['ai_bot_history'] = history[-24:]
        
        return jsonify({'response': response_text})
        
    except Exception as e:
        logger.exception('AI bot request failed')
        return jsonify({'error': 'Failed to process request'}), 500


def _get_fallback_bot_response(question: str) -> str:
    """Provide basic responses when AI is unavailable"""
    q_lower = question.lower()
    
    if 'upload' in q_lower or 'file' in q_lower:
        return """To upload files:
1. Go to the main app page
2. Click 'Choose File' or drag and drop
3. Supported formats: PDF, DOCX, PPTX, images
4. You can also paste URLs (YouTube, web pages)
5. Click 'Submit' to process

Multiple files can be uploaded at once!"""
    
    elif 'flashcard' in q_lower:
        return """To create flashcards:
1. Upload or create your notes first
2. Go to the Review page after processing
3. Scroll down to 'AI Smart Features'
4. Click '🃏 Flashcards'
5. AI will generate study flashcards from your content

You can flip cards, navigate with arrows, or view all cards at once!"""
    
    elif 'ai feature' in q_lower or 'what can' in q_lower:
        return """Notexia AI Features:

💬 **Chat with Notes** - Ask questions about your content
📝 **Smart Summary** - Get AI-generated summaries
🃏 **Flashcards** - Auto-create study flashcards
📋 **Quiz Generator** - Generate practice questions
💡 **Key Concepts** - Extract main ideas

Find these in the 'AI Smart Features' section on your Review page!"""
    
    elif 'study' in q_lower or 'tip' in q_lower or 'learn' in q_lower:
        return """Study Tips:
• Use the Flashcards feature for active recall
• Generate quizzes to test your knowledge
• Review Key Concepts regularly
• Use Chat to clarify confusing topics
• Export notes to different formats for variety
• Break study sessions into focused chunks
• Use the AI Assistant to explain difficult concepts"""
    
    elif 'export' in q_lower or 'download' in q_lower:
        return """Export Options:
1. After reviewing notes, use these buttons:
   - 📄 Download PDF (formatted document)
   - 📝 Export as DOCX (editable Word doc)
   - 📊 Export as PPTX (PowerPoint slides)

2. You can also copy summaries or concepts directly from AI features."""
    
    elif 'quiz' in q_lower:
        return """To generate a quiz:
1. Process your notes first
2. Go to Review page
3. Click '📋 Generate Quiz' in AI Smart Features
4. AI creates MCQs and short answer questions
5. Test yourself and check answers

Great for exam preparation!"""
    
    else:
        return """I'm here to help with Notexia! I can assist with:

📤 Uploading files and URLs
🤖 Using AI features (Chat, Flashcards, Quiz, Summary, Key Concepts)
📝 Creating and editing notes
📥 Exporting your content
💡 Study tips and strategies

What would you like to know more about?"""


# ==================== ORGANIZATION & MANAGEMENT FEATURES ====================

@app.route('/dashboard')
def dashboard():
    """High-level dashboard for quick study and notes overview."""
    content_storage = session.get('content_storage', {}) or {}
    note_metadata = session.get('note_metadata', {}) or {}
    study_sessions = session.get('study_sessions', []) or []
    profile = session.get('profile', {}) or {}

    total_notes = len(content_storage)
    favorite_notes = 0
    total_topics = 0
    total_tags = 0
    notes = []

    for content_id, content_data in content_storage.items():
        metadata = note_metadata.get(content_id, {}) or {}
        tags = metadata.get('tags', []) or []
        favorite = bool(metadata.get('favorite', False))
        if favorite:
            favorite_notes += 1
        total_tags += len(tags)
        topic_count = len(content_data) if isinstance(content_data, list) else 0
        total_topics += topic_count

        title = metadata.get('title', 'Untitled Notes')
        subject = metadata.get('subject', 'Uncategorized')
        date_label = metadata.get('date', '')
        notes.append({
            'content_id': content_id,
            'title': title,
            'subject': subject,
            'topic_count': topic_count,
            'favorite': favorite,
            'date': date_label,
            'tags': tags,
            'sort_key': float(content_id) if str(content_id).replace('.', '', 1).isdigit() else 0.0,
        })

    notes.sort(key=lambda n: n.get('sort_key', 0.0), reverse=True)
    recent_notes = notes[:6]

    completed_sessions = sum(1 for s in study_sessions if s.get('completed'))
    pending_sessions = len(study_sessions) - completed_sessions

    stats = {
        'total_notes': total_notes,
        'favorite_notes': favorite_notes,
        'total_topics': total_topics,
        'avg_tags': round((total_tags / total_notes), 1) if total_notes else 0,
        'study_total': len(study_sessions),
        'study_completed': completed_sessions,
        'study_pending': pending_sessions,
    }

    public_profile = {
        'full_name': (profile.get('full_name') or '').strip(),
        'avatar_url': (profile.get('avatar_url') or '').strip(),
        'course': (profile.get('course') or '').strip(),
        'year_level': (profile.get('year_level') or '').strip(),
        'institution': (profile.get('institution') or '').strip(),
        'city': (profile.get('city') or '').strip(),
        'country': (profile.get('country') or '').strip(),
        'interests': (profile.get('interests') or '').strip(),
        'learning_goal': (profile.get('learning_goal') or '').strip(),
        'bio': (profile.get('bio') or '').strip(),
        'linkedin': (profile.get('linkedin') or '').strip(),
        'github': (profile.get('github') or '').strip(),
    }
    has_public_profile = any(public_profile.values())

    return render_template(
        'dashboard.html',
        stats=stats,
        recent_notes=recent_notes,
        public_profile=public_profile,
        has_public_profile=has_public_profile,
    )


@app.route('/dashboard/note/title', methods=['GET', 'POST'])
def dashboard_update_note_title():
    """Update a saved note title directly from dashboard."""
    if request.method == 'GET':
        return redirect(url_for('dashboard'))

    content_id = (request.form.get('content_id') or '').strip()
    title = (request.form.get('title') or '').strip()

    if not content_id:
        return redirect(url_for('dashboard'))

    content_storage = session.get('content_storage', {}) or {}
    if content_id not in content_storage:
        return redirect(url_for('dashboard'))

    safe_title = title[:120] if title else 'Untitled Notes'
    note_metadata = session.get('note_metadata', {}) or {}
    if content_id not in note_metadata:
        note_metadata[content_id] = {}

    note_metadata[content_id]['title'] = safe_title
    note_metadata[content_id].setdefault('date', datetime.now().strftime('%Y-%m-%d'))
    session['note_metadata'] = note_metadata
    return redirect(url_for('dashboard'))


@app.route('/dashboard/note/delete', methods=['GET', 'POST'])
def dashboard_delete_note():
    """Delete a saved note and related metadata/version entries."""
    if request.method == 'GET':
        return redirect(url_for('dashboard'))

    content_id = (request.form.get('content_id') or '').strip()
    if not content_id:
        return redirect(url_for('dashboard'))

    content_storage = session.get('content_storage', {}) or {}
    note_metadata = session.get('note_metadata', {}) or {}
    note_versions = session.get('note_versions', {}) or {}

    if content_id in content_storage:
        content_storage.pop(content_id, None)
        session['content_storage'] = content_storage

    if content_id in note_metadata:
        note_metadata.pop(content_id, None)
        session['note_metadata'] = note_metadata

    if content_id in note_versions:
        note_versions.pop(content_id, None)
        session['note_versions'] = note_versions

    try:
        backup_path = _session_backup_path(content_id)
        if os.path.exists(backup_path):
            os.remove(backup_path)
    except Exception:
        logger.warning('Failed to remove note backup for content_id=%s', content_id)

    return redirect(url_for('dashboard'))

@app.route('/organize')
def organize_notes():
    """Main organization dashboard"""
    content_storage = session.get('content_storage', {})
    note_metadata = session.get('note_metadata', {})
    
    # Get all notes with metadata
    notes_list = []
    for content_id, content_data in content_storage.items():
        metadata = note_metadata.get(content_id, {})
        notes_list.append({
            'content_id': content_id,
            'title': metadata.get('title', 'Untitled Notes'),
            'subject': metadata.get('subject', 'Uncategorized'),
            'tags': metadata.get('tags', []),
            'date': metadata.get('date', ''),
            'favorite': metadata.get('favorite', False),
            'version': metadata.get('version', 1)
        })
    
    return render_template('organize.html', notes=notes_list)


@app.route('/organize/save_metadata', methods=['POST'])
def save_note_metadata():
    """Save note metadata (title, subject, tags, etc.)"""
    try:
        data = request.get_json()
        content_id = data.get('content_id')
        
        if not content_id:
            return jsonify({'error': 'No content_id provided'}), 400
        
        note_metadata = session.get('note_metadata', {})
        
        if content_id not in note_metadata:
            note_metadata[content_id] = {}
        
        # Update metadata
        note_metadata[content_id].update({
            'title': data.get('title', 'Untitled Notes'),
            'subject': data.get('subject', 'Uncategorized'),
            'tags': data.get('tags', []),
            'date': data.get('date', datetime.now().strftime('%Y-%m-%d')),
            'course': data.get('course', ''),
            'description': data.get('description', '')
        })
        
        session['note_metadata'] = note_metadata
        return jsonify({'success': True})
        
    except Exception as e:
        logger.exception('Failed to save metadata')
        return jsonify({'error': str(e)}), 500


@app.route('/organize/favorite/<content_id>', methods=['POST'])
def toggle_favorite(content_id):
    """Toggle favorite status for a note"""
    note_metadata = session.get('note_metadata', {})
    
    if content_id not in note_metadata:
        note_metadata[content_id] = {}
    
    current_favorite = note_metadata[content_id].get('favorite', False)
    note_metadata[content_id]['favorite'] = not current_favorite
    
    session['note_metadata'] = note_metadata
    return jsonify({'favorite': note_metadata[content_id]['favorite']})


@app.route('/organize/search', methods=['GET'])
def search_notes():
    """Full-text search across all notes"""
    query = request.args.get('q', '').lower().strip()
    
    if not query:
        return jsonify({'results': []})
    
    content_storage = session.get('content_storage', {})
    note_metadata = session.get('note_metadata', {})
    results = []
    
    for content_id, content_data in content_storage.items():
        metadata = note_metadata.get(content_id, {})
        
        # Search in title, subject, tags
        title = metadata.get('title', '').lower()
        subject = metadata.get('subject', '').lower()
        tags = ' '.join(metadata.get('tags', [])).lower()
        
        # Search in content
        content_text = ''
        for topic in content_data:
            content_text += topic.get('title', '').lower() + ' '
            for item in topic.get('content', []):
                content_text += str(item).lower() + ' '
        
        if (query in title or query in subject or query in tags or query in content_text):
            results.append({
                'content_id': content_id,
                'title': metadata.get('title', 'Untitled Notes'),
                'subject': metadata.get('subject', 'Uncategorized'),
                'tags': metadata.get('tags', []),
                'highlight': _get_search_highlight(content_text, query)
            })
    
    return jsonify({'results': results})


def _get_search_highlight(text, query):
    """Get a snippet of text around the search query"""
    idx = text.find(query)
    if idx == -1:
        return text[:150] + '...'
    
    start = max(0, idx - 50)
    end = min(len(text), idx + len(query) + 50)
    snippet = text[start:end]
    
    if start > 0:
        snippet = '...' + snippet
    if end < len(text):
        snippet = snippet + '...'
    
    return snippet


@app.route('/organize/versions/<content_id>')
def get_versions(content_id):
    """Get version history for a note"""
    versions = session.get('note_versions', {}).get(content_id, [])
    return jsonify({'versions': versions})


@app.route('/organize/restore_version', methods=['POST'])
def restore_version():
    """Restore a previous version of notes"""
    try:
        data = request.get_json()
        content_id = data.get('content_id')
        version_id = data.get('version_id')
        
        versions = session.get('note_versions', {}).get(content_id, [])
        
        for version in versions:
            if version['id'] == version_id:
                # Restore the version
                content_storage = session.get('content_storage', {})
                content_storage[content_id] = version['content']
                session['content_storage'] = content_storage
                
                return jsonify({'success': True})
        
        return jsonify({'error': 'Version not found'}), 404
        
    except Exception as e:
        logger.exception('Failed to restore version')
        return jsonify({'error': str(e)}), 500


@app.route('/organize/save_version', methods=['POST'])
def save_version():
    """Save current state as a new version"""
    try:
        data = request.get_json()
        content_id = data.get('content_id')
        version_name = data.get('name', f"Version {datetime.now().strftime('%Y-%m-%d %H:%M')}")
        
        content_storage = session.get('content_storage', {})
        if content_id not in content_storage:
            return jsonify({'error': 'Content not found'}), 404
        
        note_versions = session.get('note_versions', {})
        if content_id not in note_versions:
            note_versions[content_id] = []
        
        # Add new version
        version_data = {
            'id': str(datetime.now().timestamp()),
            'name': version_name,
            'date': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'content': content_storage[content_id]
        }
        
        note_versions[content_id].append(version_data)
        session['note_versions'] = note_versions
        
        return jsonify({'success': True, 'version': version_data})
        
    except Exception as e:
        logger.exception('Failed to save version')
        return jsonify({'error': str(e)}), 500


@app.route('/study_planner')
def study_planner():
    """Study schedule planner"""
    content_storage = session.get('content_storage', {})
    note_metadata = session.get('note_metadata', {})
    study_sessions = session.get('study_sessions', [])
    
    # Get all notes with metadata
    notes_list = []
    for content_id, content_data in content_storage.items():
        metadata = note_metadata.get(content_id, {})
        notes_list.append({
            'content_id': content_id,
            'title': metadata.get('title', 'Untitled Notes'),
            'subject': metadata.get('subject', 'Uncategorized')
        })
    
    return render_template('study_planner.html', notes=notes_list, sessions=study_sessions)


@app.route('/study_planner/add_session', methods=['POST'])
def add_study_session():
    """Add a new study session"""
    try:
        data = request.get_json()
        
        study_sessions = session.get('study_sessions', [])
        
        session_data = {
            'id': str(datetime.now().timestamp()),
            'content_id': data.get('content_id'),
            'title': data.get('title'),
            'date': data.get('date'),
            'time': data.get('time'),
            'duration': data.get('duration', 60),
            'notes': data.get('notes', ''),
            'completed': False
        }
        
        study_sessions.append(session_data)
        session['study_sessions'] = study_sessions
        
        return jsonify({'success': True, 'session': session_data})
        
    except Exception as e:
        logger.exception('Failed to add study session')
        return jsonify({'error': str(e)}), 500


@app.route('/study_planner/complete/<session_id>', methods=['POST'])
def complete_study_session(session_id):
    """Mark a study session as completed"""
    study_sessions = session.get('study_sessions', [])
    
    for sess in study_sessions:
        if sess['id'] == session_id:
            sess['completed'] = True
            break
    
    session['study_sessions'] = study_sessions
    return jsonify({'success': True})


@app.route('/study_planner/delete/<session_id>', methods=['DELETE'])
def delete_study_session(session_id):
    """Delete a study session"""
    study_sessions = session.get('study_sessions', [])
    study_sessions = [s for s in study_sessions if s['id'] != session_id]
    session['study_sessions'] = study_sessions
    return jsonify({'success': True})


@app.route('/tools')
def tools():
    """Tools and utilities page"""
    return render_template('tools.html')


@app.route('/converters')
def converters():
    """File converters page"""
    return render_template('converters.html')


@app.route('/ocr-tools')
def ocr_tools():
    """OCR tools page"""
    return render_template('ocr_tools.html')


def _extract_balanced_json_object(src: str, start_idx: int):
    """Extract a balanced JSON object substring beginning at the first '{' after start_idx."""
    i = src.find('{', start_idx)
    if i == -1:
        return None
    depth = 0
    in_string = False
    escaped = False
    for j in range(i, len(src)):
        ch = src[j]
        if in_string:
            if escaped:
                escaped = False
            elif ch == '\\':
                escaped = True
            elif ch == '"':
                in_string = False
            continue
        if ch == '"':
            in_string = True
            continue
        if ch == '{':
            depth += 1
        elif ch == '}':
            depth -= 1
            if depth == 0:
                return src[i:j + 1]
    return None


def _collect_video_renderers(node, out):
    """Recursively collect YouTube videoRenderer objects from nested JSON."""
    if isinstance(node, dict):
        vr = node.get('videoRenderer')
        if isinstance(vr, dict):
            out.append(vr)
        for value in node.values():
            _collect_video_renderers(value, out)
    elif isinstance(node, list):
        for item in node:
            _collect_video_renderers(item, out)


def _youtube_search_suggestions(query: str, limit: int = 8):
    """Fetch YouTube suggestions by parsing ytInitialData from YouTube search page."""
    q = (query or '').strip()
    if not q:
        return []

    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36',
        'Accept-Language': 'en-US,en;q=0.9',
    }

    resp = requests.get('https://www.youtube.com/results', params={'search_query': q}, headers=headers, timeout=12)
    resp.raise_for_status()
    page = resp.text or ''

    markers = ['var ytInitialData = ', 'ytInitialData = ']
    payload = None
    for marker in markers:
        idx = page.find(marker)
        if idx != -1:
            payload = _extract_balanced_json_object(page, idx + len(marker))
            if payload:
                break

    if not payload:
        return []

    data = json.loads(payload)
    renderers = []
    _collect_video_renderers(data, renderers)

    videos = []
    seen = set()
    for vr in renderers:
        vid = (vr.get('videoId') or '').strip()
        if not vid or vid in seen:
            continue

        title = ''
        title_obj = vr.get('title') or {}
        if isinstance(title_obj, dict):
            if 'simpleText' in title_obj:
                title = title_obj.get('simpleText') or ''
            elif isinstance(title_obj.get('runs'), list):
                title = ''.join((r.get('text') or '') for r in title_obj.get('runs', []))

        if not title:
            continue

        owner_obj = vr.get('ownerText') or {}
        channel = ''
        if isinstance(owner_obj, dict):
            if 'simpleText' in owner_obj:
                channel = owner_obj.get('simpleText') or ''
            elif isinstance(owner_obj.get('runs'), list):
                channel = ''.join((r.get('text') or '') for r in owner_obj.get('runs', []))

        length_obj = vr.get('lengthText') or {}
        duration = length_obj.get('simpleText') if isinstance(length_obj, dict) else ''

        view_obj = vr.get('viewCountText') or {}
        views = view_obj.get('simpleText') if isinstance(view_obj, dict) else ''

        pub_obj = vr.get('publishedTimeText') or {}
        published = pub_obj.get('simpleText') if isinstance(pub_obj, dict) else ''

        thumb_url = ''
        thumbs = ((vr.get('thumbnail') or {}).get('thumbnails') or [])
        if isinstance(thumbs, list) and thumbs:
            thumb_url = thumbs[-1].get('url') or ''

        videos.append({
            'video_id': vid,
            'title': title,
            'url': f'https://www.youtube.com/watch?v={vid}',
            'channel': channel,
            'duration': duration,
            'views': views,
            'published': published,
            'thumbnail': thumb_url,
        })
        seen.add(vid)

        if len(videos) >= limit:
            break

    return videos


def _yt_collect_lines(topics):
    lines = []
    for topic in topics or []:
        for item in (topic.get('content') or []):
            text = str(item or '').strip()
            if text:
                lines.append(text)
        for sub in (topic.get('subtopics') or []):
            st = str(sub.get('title') or '').strip()
            if st:
                lines.append(st)
            for item in (sub.get('content') or []):
                text = str(item or '').strip()
                if text:
                    lines.append(text)
    # Keep order but remove duplicates.
    deduped = []
    seen = set()
    for ln in lines:
        key = ln.lower()
        if key in seen:
            continue
        seen.add(key)
        deduped.append(ln)
    return deduped


def _yt_video_id(url: str) -> str:
    try:
        from urllib.parse import urlparse, parse_qs
        parsed = urlparse(url or '')
        host = (parsed.netloc or '').lower()
        if host.endswith('youtu.be'):
            return (parsed.path or '/').strip('/')
        if 'youtube.com' in host or 'youtube-nocookie.com' in host:
            if parsed.path.startswith('/watch'):
                return (parse_qs(parsed.query or '').get('v') or [''])[0]
            parts = [p for p in (parsed.path or '').split('/') if p]
            if len(parts) >= 2 and parts[0] in ('shorts', 'embed', 'live'):
                return parts[1]
    except Exception:
        pass
    return ''


def _yt_render_timed(lines, fmt='srt'):
    def ts_srt(sec):
        h = sec // 3600
        m = (sec % 3600) // 60
        s = sec % 60
        return f"{h:02}:{m:02}:{s:02},000"

    def ts_vtt(sec):
        h = sec // 3600
        m = (sec % 3600) // 60
        s = sec % 60
        return f"{h:02}:{m:02}:{s:02}.000"

    step = 4
    out = []
    if fmt == 'vtt':
        out.append('WEBVTT\n')
    for idx, line in enumerate(lines or [], start=1):
        start = (idx - 1) * step
        end = start + step
        if fmt == 'vtt':
            out.append(f"{ts_vtt(start)} --> {ts_vtt(end)}")
            out.append(line)
            out.append('')
        else:
            out.append(str(idx))
            out.append(f"{ts_srt(start)} --> {ts_srt(end)}")
            out.append(line)
            out.append('')
    return '\n'.join(out).strip() + '\n'


@app.route('/yt/transcript', methods=['GET'])
def yt_transcript():
    url = (request.args.get('url') or '').strip()
    if not url:
        return jsonify({'error': 'YouTube URL is required'}), 400
    if not _is_youtube_url(url):
        return jsonify({'error': 'Please provide a valid YouTube URL'}), 400

    topics = extract_youtube_content(url) or []
    lines = _yt_collect_lines(topics)
    transcript = '\n'.join(lines).strip()
    title = ''
    if topics and isinstance(topics[0], dict):
        title = str(topics[0].get('title') or '').strip()

    if not transcript:
        return jsonify({'error': 'Transcript unavailable for this video'}), 404

    return jsonify({
        'ok': True,
        'title': title or 'YouTube Transcript',
        'video_id': _yt_video_id(url),
        'line_count': len(lines),
        'transcript': transcript,
    })


@app.route('/yt/summary', methods=['GET'])
def yt_summary():
    url = (request.args.get('url') or '').strip()
    if not url:
        return jsonify({'error': 'YouTube URL is required'}), 400
    if not _is_youtube_url(url):
        return jsonify({'error': 'Please provide a valid YouTube URL'}), 400

    topics = extract_youtube_content(url) or []
    lines = _yt_collect_lines(topics)
    if not lines:
        return jsonify({'error': 'Transcript unavailable for this video'}), 404

    clean = [ln for ln in lines if ln and ln.lower() not in ('[music]', '[applause]')]
    first = clean[:10]
    summary = {
        'overview': first[0] if first else 'Transcript processed successfully.',
        'key_points': first[1:8] if len(first) > 1 else first,
        'length': len(clean),
    }

    return jsonify({'ok': True, 'summary': summary})


@app.route('/yt/subtitles', methods=['GET'])
def yt_subtitles():
    url = (request.args.get('url') or '').strip()
    fmt = (request.args.get('format') or 'srt').strip().lower()
    if fmt not in ('srt', 'vtt'):
        return jsonify({'error': 'format must be srt or vtt'}), 400
    if not url:
        return jsonify({'error': 'YouTube URL is required'}), 400
    if not _is_youtube_url(url):
        return jsonify({'error': 'Please provide a valid YouTube URL'}), 400

    topics = extract_youtube_content(url) or []
    lines = _yt_collect_lines(topics)
    if not lines:
        return jsonify({'error': 'Subtitle extraction unavailable for this video'}), 404

    payload = _yt_render_timed(lines, fmt=fmt)
    vid = _yt_video_id(url) or 'youtube'
    return send_file(
        BytesIO(payload.encode('utf-8')),
        mimetype='text/vtt' if fmt == 'vtt' else 'application/x-subrip',
        as_attachment=True,
        download_name=f'{vid}.{fmt}',
    )


@app.route('/yt/transcript/download', methods=['GET'])
def yt_transcript_download():
    url = (request.args.get('url') or '').strip()
    fmt = (request.args.get('format') or 'txt').strip().lower()
    if fmt not in ('txt', 'docx'):
        return jsonify({'error': 'format must be txt or docx'}), 400
    if not url:
        return jsonify({'error': 'YouTube URL is required'}), 400
    if not _is_youtube_url(url):
        return jsonify({'error': 'Please provide a valid YouTube URL'}), 400

    topics = extract_youtube_content(url) or []
    lines = _yt_collect_lines(topics)
    if not lines:
        return jsonify({'error': 'Transcript unavailable for this video'}), 404

    vid = _yt_video_id(url) or 'youtube'
    if fmt == 'txt':
        txt = '\n'.join(lines).strip() + '\n'
        return send_file(
            BytesIO(txt.encode('utf-8')),
            mimetype='text/plain',
            as_attachment=True,
            download_name=f'{vid}.txt',
        )

    doc = Document()
    doc.add_heading('YouTube Transcript', level=1)
    for ln in lines:
        doc.add_paragraph(ln)
    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return send_file(
        buffer,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        as_attachment=True,
        download_name=f'{vid}.docx',
    )


@app.route('/yt/suggest', methods=['GET'])
def yt_suggest():
    """Suggest YouTube videos from a user text query."""
    query = (request.args.get('q') or '').strip()
    if not query:
        return jsonify({'error': 'Query is required'}), 400

    try:
        limit = int(request.args.get('limit', 8))
    except Exception:
        limit = 8
    limit = max(1, min(limit, 12))

    try:
        videos = _youtube_search_suggestions(query, limit=limit)
        return jsonify({'query': query, 'count': len(videos), 'videos': videos})
    except Exception as e:
        logger.exception('YouTube suggestion failed')
        return jsonify({'error': f'Unable to fetch suggestions: {str(e)}'}), 500


@app.route('/youtube-tools')
def youtube_tools():
    """YouTube tools page"""
    return render_template('youtube_tools.html')


@app.route('/pdf-tools')
def pdf_tools():
    """PDF tools page"""
    return render_template('pdf_tools.html')


@app.route('/ppt-tools')
def ppt_tools():
    """PowerPoint tools page"""
    return render_template('ppt_tools.html')


@app.route('/diagram-tools')
def diagram_tools():
    """Diagram generator tools page"""
    return render_template('diagram_tools.html')


def _download_html(filename: str, html_text: str):
    resp = make_response(html_text)
    resp.headers['Content-Type'] = 'text/html; charset=utf-8'
    resp.headers['Content-Disposition'] = f'attachment; filename="{filename}"'
    return resp


def _mermaid_from_prompt(diagram_type: str, prompt: str) -> str:
    t = (diagram_type or 'flowchart').strip().lower()
    lines = [x.strip() for x in _re.split(r'[\n.;]+', prompt or '') if x.strip()]
    if not lines:
        lines = ['Start', 'Process', 'End']

    if t == 'sequence':
        actors = ['User', 'System', 'Service']
        body = ['sequenceDiagram']
        for i, ln in enumerate(lines[:10]):
            a = actors[i % len(actors)]
            b = actors[(i + 1) % len(actors)]
            msg = ln.replace(':', ' -')
            body.append(f'    {a}->>{b}: {msg}')
        return '\n'.join(body)

    if t == 'class':
        body = ['classDiagram']
        for i, ln in enumerate(lines[:8], start=1):
            cname = f'Component{i}'
            body.append(f'    class {cname} {{')
            body.append(f'      +info: {ln[:60]}')
            body.append('    }')
            if i > 1:
                body.append(f'    Component{i-1} --> {cname}')
        return '\n'.join(body)

    # default flowchart
    body = ['flowchart TD']
    for i, ln in enumerate(lines[:12], start=1):
        txt = ln.replace('"', "'")[:70]
        body.append(f'    N{i}["{txt}"]')
        if i > 1:
            body.append(f'    N{i-1} --> N{i}')
    return '\n'.join(body)


@app.route('/diagram/generate', methods=['POST'])
def diagram_generate_download():
    dtype = (request.form.get('type') or 'flowchart').strip()
    prompt = (request.form.get('prompt') or '').strip()
    if not prompt:
        return jsonify({'error': 'Prompt is required'}), 400

    mermaid = _mermaid_from_prompt(dtype, prompt)
    html_doc = f"""<!doctype html>
<html><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">
<title>Diagram</title>
<script src=\"https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.min.js\"></script>
<style>body{{font-family:Inter,Segoe UI,Arial,sans-serif;padding:24px;background:#f8fafc}} .card{{background:#fff;border:1px solid #e5e7eb;border-radius:14px;padding:16px}} pre{{white-space:pre-wrap;background:#111827;color:#f9fafb;padding:12px;border-radius:10px;overflow:auto}}</style>
</head><body>
<div class=\"card\"><h2>Generated Diagram</h2><div class=\"mermaid\">{_html.escape(mermaid)}</div><h3>Source</h3><pre>{_html.escape(prompt)}</pre></div>
<script>mermaid.initialize({{ startOnLoad:true }});</script>
</body></html>"""
    return _download_html('diagram.html', html_doc)


@app.route('/chart/pie', methods=['POST'])
def chart_pie_download():
    data = request.get_json(silent=True) or {}
    items = data.get('items') or [{'label': 'A', 'value': 40}, {'label': 'B', 'value': 60}]
    pie_lines = ['pie title Pie Chart']
    for it in items[:20]:
        label = _html.escape(str(it.get('label', 'Item')))
        try:
            val = float(it.get('value', 0))
        except Exception:
            val = 0
        pie_lines.append(f'    "{label}" : {val}')
    mermaid = '\n'.join(pie_lines)
    html_doc = f"""<!doctype html>
<html><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>Pie Chart</title>
<script src=\"https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.min.js\"></script>
<style>body{{font-family:Inter,Segoe UI,Arial,sans-serif;padding:24px;background:#f8fafc}} .card{{background:#fff;border:1px solid #e5e7eb;border-radius:14px;padding:16px}}</style>
</head><body><div class=\"card\"><h2>Pie Chart</h2><div class=\"mermaid\">{_html.escape(mermaid)}</div></div><script>mermaid.initialize({{ startOnLoad:true }});</script></body></html>"""
    return _download_html('pie.html', html_doc)


@app.route('/notes/sticky', methods=['POST'])
def notes_sticky_download():
    data = request.get_json(silent=True) or {}
    notes = data.get('notes') or ['Plan backend', 'Design UI', 'Ship features']
    safe_notes = [str(n).strip() for n in notes if str(n).strip()][:24]
    cards = []
    palette = ['#fde68a', '#bfdbfe', '#c7f9cc', '#fecdd3', '#ddd6fe', '#fbcfe8']
    for i, note in enumerate(safe_notes):
        color = palette[i % len(palette)]
        cards.append(f"<div class='note' style='background:{color}'>{_html.escape(note)}</div>")
    html_doc = """<!doctype html>
<html><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>Sticky Notes</title>
<style>body{font-family:Inter,Segoe UI,Arial,sans-serif;padding:24px;background:#f8fafc}.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(180px,1fr));gap:12px}.note{min-height:120px;border:1px solid #e5e7eb;border-radius:12px;padding:12px;font-weight:600;color:#111827;box-shadow:0 8px 18px rgba(15,23,42,.08)}</style>
</head><body><h2>Sticky Notes</h2><div class='grid'>""" + ''.join(cards) + """</div></body></html>"""
    return _download_html('sticky.html', html_doc)


@app.route('/image-converters')
def image_converters():
    """Image converters page"""
    return render_template('image_converters.html')


@app.route('/pdf-converters')
def pdf_converters():
    """PDF converters page"""
    return render_template('pdf_converters.html')


@app.route('/word-converters')
def word_converters():
    """Word document converters page"""
    return render_template('word_converters.html')


@app.route('/ppt-converters')
def ppt_converters():
    """PowerPoint converters page"""
    return render_template('ppt_converters.html')


@app.route('/ocr-converters')
def ocr_converters():
    """OCR converters page"""
    return render_template('ocr_converters.html')


@app.route('/pdf-utilities')
def pdf_utilities():
    """PDF utilities page"""
    return render_template('pdf_utilities.html')


@app.route('/ocr/advanced', methods=['POST'])
def advanced_ocr():
    """Advanced OCR endpoint with handwriting and math equation support"""
    try:
        if 'file' not in request.files:
            return jsonify({'error': 'No file provided'}), 400
        
        file = request.files['file']
        if not file or not file.filename:
            return jsonify({'error': 'Invalid file'}), 400
        
        # Read image bytes
        image_bytes = file.read()
        
        # Determine OCR mode
        mode = request.form.get('mode', 'auto')  # auto, handwriting, math, mixed
        
        result = {
            'text': '',
            'equations': [],
            'confidence': 'high',
            'method': ''
        }
        
        # Try advanced OCR with different strategies
        if mode in ('math', 'mixed'):
            # Use Gemini Vision for math equations
            try:
                text = _vision_ocr_gemini(image_bytes, 'image/png')
                result['text'] = text
                result['method'] = 'gemini-vision'
                
                # Extract LaTeX equations
                import re
                # Find inline math: $...$
                inline_math = re.findall(r'\$([^\$]+)\$', text)
                # Find display math: $$...$$
                display_math = re.findall(r'\$\$([^\$]+)\$\$', text)
                
                result['equations'] = {
                    'inline': inline_math,
                    'display': display_math
                }
                
                return jsonify(result)
            except Exception as e:
                logger.warning(f"Gemini Vision OCR failed: {e}")
        
        # Try EasyOCR for handwriting
        if mode in ('handwriting', 'auto'):
            try:
                import easyocr
                import numpy as np
                
                if not hasattr(advanced_ocr, '_reader'):
                    advanced_ocr._reader = easyocr.Reader(['en'], gpu=False)
                
                reader = advanced_ocr._reader
                
                # Preprocess for handwriting
                import cv2
                arr = np.frombuffer(image_bytes, dtype=np.uint8)
                img = cv2.imdecode(arr, cv2.IMREAD_COLOR)
                
                if img is not None:
                    # Enhanced preprocessing for handwriting
                    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
                    
                    # Adaptive threshold
                    binary = cv2.adaptiveThreshold(
                        gray, 255,
                        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                        cv2.THRESH_BINARY, 31, 11
                    )
                    
                    # Denoise
                    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (2, 2))
                    clean = cv2.morphologyEx(binary, cv2.MORPH_OPEN, kernel)
                    
                    # Run OCR
                    ocr_result = reader.readtext(clean, detail=1, paragraph=False)
                    
                    # Process results
                    lines = []
                    total_conf = 0
                    for bbox, text, conf in ocr_result:
                        if text.strip():
                            lines.append(text.strip())
                            total_conf += conf
                    
                    result['text'] = '\n'.join(lines)
                    result['method'] = 'easyocr-handwriting'
                    
                    if lines:
                        avg_conf = total_conf / len(lines)
                        result['confidence'] = 'high' if avg_conf > 0.7 else 'medium' if avg_conf > 0.4 else 'low'
                    
                    return jsonify(result)
            except ImportError:
                logger.warning("EasyOCR not available, falling back to Tesseract")
            except Exception as e:
                logger.warning(f"EasyOCR failed: {e}")
        
        # Fallback to enhanced Tesseract
        try:
            text = _ocr_image_to_text(image_bytes)
            result['text'] = text
            result['method'] = 'tesseract-enhanced'
            result['confidence'] = 'medium'
            
            return jsonify(result)
        except Exception as e:
            logger.error(f"All OCR methods failed: {e}")
            return jsonify({'error': f'OCR failed: {str(e)}'}), 500
            
    except Exception as e:
        logger.exception('Advanced OCR endpoint error')
        return jsonify({'error': str(e)}), 500


@app.route('/ocr/test')
def ocr_test_page():
    """Test page for advanced OCR features"""
    return render_template('ocr_test.html')


@app.route('/translate/<content_id>')
def translate_notes_page(content_id):
    """Translation page for notes"""
    content_storage = session.get('content_storage', {})
    if content_id not in content_storage:
        restored = _load_content_backup(content_id)
        if restored:
            content_storage[content_id] = restored
            session['content_storage'] = content_storage
        else:
            return render_template('error.html', message='Content not found'), 404
    
    content_hierarchy = content_storage[content_id]
    note_metadata = session.get('note_metadata', {}).get(content_id, {})
    
    return render_template('translate.html', 
                         content_id=content_id, 
                         title=note_metadata.get('title', 'Untitled Notes'))


def _translate_text_free_fallback(text: str, target_lang: str) -> str:
    """Best-effort free translation without paid AI quota dependency.

    Order:
    1) googletrans (if installed)
    2) Public Google Translate web endpoint
    """
    src = str(text or '')
    if not src.strip():
        return src

    # Try googletrans package first when available.
    try:
        from googletrans import Translator
        tr = Translator()
        out = tr.translate(src, dest=target_lang).text
        if isinstance(out, str) and out.strip():
            return out
    except Exception:
        pass

    # Fallback to public web translate endpoint.
    try:
        resp = requests.get(
            'https://translate.googleapis.com/translate_a/single',
            params={
                'client': 'gtx',
                'sl': 'auto',
                'tl': target_lang,
                'dt': 't',
                'q': src,
            },
            timeout=12,
            headers={'User-Agent': 'Mozilla/5.0'}
        )
        resp.raise_for_status()
        data = resp.json()
        parts = []
        if isinstance(data, list) and data and isinstance(data[0], list):
            for seg in data[0]:
                if isinstance(seg, list) and seg and isinstance(seg[0], str):
                    parts.append(seg[0])
        out = ''.join(parts).strip()
        if out:
            return out
    except Exception:
        pass

    return src


def _normalize_target_lang_code(target_lang: str) -> str:
    """Normalize UI language codes to translator-friendly values."""
    raw = str(target_lang or 'es').strip()
    if not raw:
        return 'es'
    alias = {
        'zh-cn': 'zh-cn',
        'zh_cn': 'zh-cn',
        'zh-hans': 'zh-cn',
        'zh-tw': 'zh-tw',
        'zh_tw': 'zh-tw',
        'zh-hant': 'zh-tw',
    }
    low = raw.lower()
    return alias.get(low, low)


def _translate_topics_free_fallback(content_hierarchy, target_lang: str):
    cache = {}

    def _t_cached(txt: str) -> str:
        s = str(txt or '')
        if s in cache:
            return cache[s]
        out = _translate_text_free_fallback(s, target_lang)
        cache[s] = out
        return out

    translated_content = []
    for topic in (content_hierarchy or []):
        translated_topic = {
            'title': _t_cached(topic.get('title', '')),
            'content': [],
            'images': topic.get('images', []),
            'subtopics': []
        }
        for item in topic.get('content', []):
            if isinstance(item, str) and item.strip():
                translated_topic['content'].append(_t_cached(item))
            else:
                translated_topic['content'].append(item)
        translated_content.append(translated_topic)
    return translated_content


@app.route('/translate/process', methods=['POST'])
def translate_notes():
    """Translate notes to target language"""
    try:
        data = request.get_json()
        content_id = data.get('content_id')
        target_lang = data.get('target_lang', 'es')
        target_lang_name = data.get('target_lang_name', 'Spanish')
        target_lang = _normalize_target_lang_code(target_lang)
        
        if not content_id:
            return jsonify({'error': 'No content_id provided'}), 400
        
        content_storage = session.get('content_storage', {})
        if content_id not in content_storage:
            restored = _load_content_backup(content_id)
            if restored:
                content_storage[content_id] = restored
                session['content_storage'] = content_storage
            else:
                return jsonify({'error': 'Content not found'}), 404
        
        content_hierarchy = content_storage[content_id]
        
        # Try Google Translate API first, then fallback to AI
        translated_content = []
        
        # Check if googletrans is available for quick translation
        try:
            from googletrans import Translator
            translator = Translator()
            
            for topic in content_hierarchy:
                translated_topic = {
                    'title': translator.translate(topic.get('title', ''), dest=target_lang).text,
                    'content': [],
                    'images': topic.get('images', []),
                    'subtopics': []
                }
                
                # Translate content items
                for item in topic.get('content', []):
                    if isinstance(item, str) and item.strip():
                        try:
                            trans = translator.translate(item, dest=target_lang)
                            translated_topic['content'].append(trans.text)
                        except:
                            translated_topic['content'].append(item)
                    else:
                        translated_topic['content'].append(item)
                
                translated_content.append(translated_topic)
            
            # Save translated version
            new_content_id = f"{content_id}_translated_{target_lang}"
            content_storage[new_content_id] = translated_content
            session['content_storage'] = content_storage
            _save_content_backup(new_content_id, translated_content)
            
            # Update metadata
            note_metadata = session.get('note_metadata', {})
            if content_id in note_metadata:
                note_metadata[new_content_id] = note_metadata[content_id].copy()
                note_metadata[new_content_id]['title'] = f"{note_metadata[content_id].get('title', 'Notes')} ({target_lang_name})"
            else:
                note_metadata[new_content_id] = {
                    'title': f'Translated Notes ({target_lang_name})',
                    'subject': f'Translation - {target_lang_name}'
                }
            session['note_metadata'] = note_metadata
            
            return jsonify({
                'success': True,
                'new_content_id': new_content_id,
                'review_url': url_for('review_notes', content_id=new_content_id),
                'method': 'google-translate'
            })
            
        except ImportError:
            logger.info("googletrans not available, using AI translation")
        except Exception as e:
            logger.warning(f"Google Translate failed: {e}, using AI fallback")

        # Try free fallback translator before paid AI path.
        try:
            translated_content = _translate_topics_free_fallback(content_hierarchy, target_lang)
            source_sig = json.dumps(content_hierarchy, ensure_ascii=False, sort_keys=True)
            translated_sig = json.dumps(translated_content, ensure_ascii=False, sort_keys=True)
            if translated_content and translated_sig != source_sig:
                new_content_id = f"{content_id}_translated_{target_lang}"
                content_storage[new_content_id] = translated_content
                session['content_storage'] = content_storage
                _save_content_backup(new_content_id, translated_content)

                note_metadata = session.get('note_metadata', {})
                if content_id in note_metadata:
                    note_metadata[new_content_id] = note_metadata[content_id].copy()
                    note_metadata[new_content_id]['title'] = f"{note_metadata[content_id].get('title', 'Notes')} ({target_lang_name})"
                else:
                    note_metadata[new_content_id] = {
                        'title': f'Translated Notes ({target_lang_name})',
                        'subject': f'Translation - {target_lang_name}'
                    }
                session['note_metadata'] = note_metadata

                return jsonify({
                    'success': True,
                    'new_content_id': new_content_id,
                    'review_url': url_for('review_notes', content_id=new_content_id),
                    'method': 'free-fallback'
                })
            logger.info('Free fallback produced no text changes; trying AI translation path.')
        except Exception as e:
            logger.warning(f"Free fallback translation failed, using AI path: {e}")
        
        # Fallback to AI translation (Gemini)
        if not (GOOGLE_API_KEY and genai):
            return jsonify({'error': 'Translation service not available. Install googletrans or configure Google AI.'}), 503
        
        try:
            model_names = _get_available_gemini_models()
            
            for model_name in model_names:
                try:
                    genai.configure(api_key=GOOGLE_API_KEY)
                    model = genai.GenerativeModel(model_name)
                    
                    for topic in content_hierarchy:
                        # Translate title
                        title_prompt = f"Translate this to {target_lang_name}: {topic.get('title', '')}"
                        title_resp = model.generate_content(title_prompt)
                        translated_title = title_resp.text.strip()
                        
                        # Translate content
                        translated_items = []
                        for item in topic.get('content', [])[:20]:  # Limit to avoid token limits
                            if isinstance(item, str) and item.strip():
                                content_prompt = f"Translate this to {target_lang_name}, preserve meaning and tone: {item}"
                                content_resp = model.generate_content(content_prompt)
                                translated_items.append(content_resp.text.strip())
                            else:
                                translated_items.append(item)
                        
                        translated_content.append({
                            'title': translated_title,
                            'content': translated_items,
                            'images': topic.get('images', []),
                            'subtopics': []
                        })
                    
                    # Save translated version
                    new_content_id = f"{content_id}_translated_{target_lang}"
                    content_storage[new_content_id] = translated_content
                    session['content_storage'] = content_storage
                    _save_content_backup(new_content_id, translated_content)
                    
                    # Update metadata
                    note_metadata = session.get('note_metadata', {})
                    if content_id in note_metadata:
                        note_metadata[new_content_id] = note_metadata[content_id].copy()
                        note_metadata[new_content_id]['title'] = f"{note_metadata[content_id].get('title', 'Notes')} ({target_lang_name})"
                    else:
                        note_metadata[new_content_id] = {
                            'title': f'Translated Notes ({target_lang_name})',
                            'subject': f'Translation - {target_lang_name}'
                        }
                    session['note_metadata'] = note_metadata
                    
                    return jsonify({
                        'success': True,
                        'new_content_id': new_content_id,
                        'review_url': url_for('review_notes', content_id=new_content_id),
                        'method': 'ai-translation'
                    })
                    
                except Exception as e:
                    logger.warning(f'Translation failed with model {model_name}: {str(e)}')
                    if model_name == model_names[-1]:
                        raise
            
            return jsonify({'error': 'All translation methods failed'}), 500
            
        except Exception as e:
            logger.exception('Translation failed')
            # Final fallback when AI fails (e.g., quota exceeded): use free translator.
            try:
                translated_content = _translate_topics_free_fallback(content_hierarchy, target_lang)
                if translated_content:
                    new_content_id = f"{content_id}_translated_{target_lang}"
                    content_storage[new_content_id] = translated_content
                    session['content_storage'] = content_storage
                    _save_content_backup(new_content_id, translated_content)

                    note_metadata = session.get('note_metadata', {})
                    if content_id in note_metadata:
                        note_metadata[new_content_id] = note_metadata[content_id].copy()
                        note_metadata[new_content_id]['title'] = f"{note_metadata[content_id].get('title', 'Notes')} ({target_lang_name})"
                    else:
                        note_metadata[new_content_id] = {
                            'title': f'Translated Notes ({target_lang_name})',
                            'subject': f'Translation - {target_lang_name}'
                        }
                    session['note_metadata'] = note_metadata

                    return jsonify({
                        'success': True,
                        'new_content_id': new_content_id,
                        'review_url': url_for('review_notes', content_id=new_content_id),
                        'method': 'free-fallback-after-ai'
                    })
            except Exception as e2:
                logger.exception(f'Final free fallback translation failed: {e2}')
            return jsonify({'error': f'Translation failed: {str(e)}'}), 500
            
    except Exception as e:
        logger.exception('Translation endpoint error')
        return jsonify({'error': str(e)}), 500


# (Removed duplicate, corrupted export_docx implementation)

def _download_image_if_needed(img_ref, dest_folder):
    """If img_ref is a URL, download and save; return local path. If it's a local path, return as-is."""
    if isinstance(img_ref, str) and img_ref.startswith('data:'):
        # Handle data URL (e.g., data:image/png;base64,XXXX)
        try:
            header, b64data = img_ref.split(',', 1)
            # determine extension
            ext = 'png'
            if 'image/jpeg' in header: ext = 'jpg'
            elif 'image/jpg' in header: ext = 'jpg'
            elif 'image/gif' in header: ext = 'gif'
            elif 'image/webp' in header: ext = 'webp'
            elif 'image/png' in header: ext = 'png'
            # decode base64
            import base64
            binary = base64.b64decode(b64data)
            filename = secure_filename(f"img_{int(datetime.now().timestamp()*1000)}.{ext}")
            path = os.path.join(dest_folder, filename)
            with open(path, 'wb') as f:
                f.write(binary)
            logger.info(f"Saved image from data URL to {path}")
            return path
        except Exception as e:
            logger.error(f"Failed to decode data URL image: {e}")
            return None
    if isinstance(img_ref, str) and (img_ref.startswith("http") or img_ref.startswith("//")):
        # Normalize protocol-relative URLs
        if img_ref.startswith("//"):
            img_ref = "https:" + img_ref
        if _is_recent_image_fetch_failure(img_ref):
            return None

        # Reuse previously downloaded file for this URL to avoid duplicate network fetches.
        key = hashlib.sha1(img_ref.encode('utf-8', errors='ignore')).hexdigest()[:16]
        for ext in ('png', 'jpg', 'jpeg', 'gif', 'webp', 'svg', 'bmp'):
            cached_path = os.path.join(dest_folder, f"img_{key}.{ext}")
            if os.path.exists(cached_path):
                return cached_path

        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36',
            'Accept': 'image/avif,image/webp,image/apng,image/svg+xml,image/*;q=0.8,*/*;q=0.5'
        }
        try:
            # Provide a Referer header for hosts that block direct hotlinking
            try:
                from urllib.parse import urlparse
                parsed = urlparse(img_ref)
                referer = f"{parsed.scheme}://{parsed.netloc}/"
                headers['Referer'] = referer
            except Exception:
                pass
            resp = requests.get(
                img_ref,
                timeout=int(os.environ.get('IMAGE_FETCH_TIMEOUT_SECONDS', '10')),
                headers=headers,
                stream=True
            )
            resp.raise_for_status()
            # Try to infer extension from Content-Type
            ctype = resp.headers.get('Content-Type', '').lower()
            ext = None
            if 'png' in ctype:
                ext = 'png'
            elif 'jpeg' in ctype or 'jpg' in ctype:
                ext = 'jpg'
            elif 'gif' in ctype:
                ext = 'gif'
            elif 'webp' in ctype:
                ext = 'webp'
            elif 'svg' in ctype:
                ext = 'svg'
            # Read a bit of the content to help detect type if needed
            content = resp.content
            if not ext:
                try:
                    import imghdr
                    kind = imghdr.what(None, h=content)
                    if kind:
                        ext = 'jpg' if kind == 'jpeg' else kind
                except Exception:
                    ext = None

            if not ext:
                ext = 'jpg'  # fallback

            filename = secure_filename(f"img_{key}.{ext}")
            path = os.path.join(dest_folder, filename)
            with open(path, 'wb') as f:
                f.write(content)
            logger.info(f"Downloaded image to {path} from {img_ref}")
            _clear_image_fetch_failure(img_ref)
            return path
        except Exception as e:
            _mark_image_fetch_failure(img_ref)
            logger.error(f"Image download failed for {img_ref}: {e}")
            return None
    else:
        # Handle local images (passed as just the filename)
        if img_ref:
            path = os.path.join(dest_folder, os.path.basename(img_ref)) # basename is for safety
            if os.path.exists(path):
                logger.info(f"Using local image for PDF: {path}")
                return path
        
        logger.error(f"Local image for PDF not found: {img_ref}")
        return None

def _make_centered_image_flowable(img_path, max_w=4*inch, max_h=3*inch, caption=None):
    """Return a KeepTogether(Image, caption) flowable sequence for centered image + caption."""
    try:
        if not img_path or not os.path.exists(img_path):
            logger.error(f"Image path invalid or not found: {img_path}")
            return None

        # --- Process image to add a white background if it's transparent ---
        processed_path = img_path
        try:
            pil_img = PILImage.open(img_path)
            if pil_img.mode in ('RGBA', 'LA') or (pil_img.mode == 'P' and 'transparency' in pil_img.info):
                bg = PILImage.new("RGB", pil_img.size, (255, 255, 255))
                bg.paste(pil_img, (0, 0), pil_img.convert('RGBA'))
                
                # Save to a new path to avoid overwriting original
                name, ext = os.path.splitext(os.path.basename(img_path))
                new_filename = f"{name}_processed.png"
                processed_path = os.path.join(os.path.dirname(img_path), new_filename)
                bg.save(processed_path, format='PNG')
                logger.info(f"Processed transparent image and saved to {processed_path}")
        except Exception as e:
            logger.error(f"Could not process image {img_path} for transparency: {e}")
            # Continue with the original image if processing fails
            processed_path = img_path
        # --- End of image processing ---

        img = Image(processed_path)
        img._restrictSize(max_w, max_h)
        elems = [Spacer(1, 0.05*inch), img]
        if caption:
            cap_style = ParagraphStyle('cap', fontSize=10, textColor=colors.HexColor("#555555"), alignment=1, italic=True)
            elems.append(Spacer(1, 0.05*inch))
            elems.append(Paragraph(caption, cap_style))
        return KeepTogether(elems)
    except Exception as e:
        logger.error(f"Error creating image flowable for {img_path}: {e}")
        return None


if __name__ == '__main__':
    app.run(debug=True, use_reloader=False, host='0.0.0.0', port=5000)
