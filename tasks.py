"""Background task helpers for batch OCR processing using RQ.

This module is optional: if Redis/RQ are unavailable, queue endpoints should degrade gracefully.
"""
from __future__ import annotations
import os, io, json, traceback
from typing import List

try:
    import redis  # type: ignore
    from rq import Queue  # type: ignore
except Exception:  # pragma: no cover
    redis = None
    Queue = None

REDIS_URL = os.environ.get('REDIS_URL', 'redis://localhost:6379/0')
_QUEUE = None  # type: ignore

def get_queue():
    global _QUEUE
    if Queue is None or redis is None:
        return None
    if _QUEUE is None:
        try:
            conn = redis.from_url(REDIS_URL)
            _QUEUE = Queue('ocr', connection=conn)
        except Exception:
            _QUEUE = None
    return _QUEUE

def batch_ocr(image_blobs: List[bytes], engine: str = 'auto') -> dict:
    """Perform OCR over multiple images sequentially.

    Returns dictionary with topics list and low_conf items (if any collected in session replacement).
    Note: We import app lazily to avoid circular dependency at module import time.
    """
    from app import extract_content_from_image  # local import
    topics = []
    low_conf_all = []
    for idx, blob in enumerate(image_blobs):
        original_name = f"page_{idx+1}.png"
        try:
            res = extract_content_from_image(blob, save_original=False, original_name=original_name, exact_text=False)
            topics.extend(res)
        except Exception as e:
            topics.append({'title': original_name, 'content': [f'OCR error: {e}'], 'images': [], 'subtopics': []})
        # We cannot access session here; just skip low confidence collection.
    return {'topics': topics, 'low_conf': low_conf_all}

def enqueue_batch(image_blobs: List[bytes], engine: str = 'auto'):
    q = get_queue()
    if not q:
        raise RuntimeError('Queue unavailable (Redis/RQ not installed or cannot connect).')
    return q.enqueue(batch_ocr, image_blobs, engine)
