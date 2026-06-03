import os
from pathlib import Path
from dotenv import load_dotenv

# Load environment variables from several likely locations
def _load_envs():
    # 1) Default search (current working directory and parents)
    load_dotenv()
    # 2) Next to this file (e.g., CODE/code/new/.env)
    here = Path(__file__).resolve().parent
    load_dotenv(dotenv_path=here / '.env', override=False)
    # 3) Walk up 3 levels to cover repository root
    p = here
    for _ in range(1, 5):
        p = p.parent
        load_dotenv(dotenv_path=p / '.env', override=False)

_load_envs()

class Config:
    """Configuration class for the application"""
    
    # Flask Configuration
    SECRET_KEY = os.getenv('SECRET_KEY', 'your-secret-key-change-in-production')
    DEBUG = os.getenv('FLASK_DEBUG', 'True').lower() == 'true'
    
    # File Upload Configuration
    MAX_CONTENT_LENGTH = 100 * 1024 * 1024  # 100MB max file size
    UPLOAD_FOLDER = os.path.abspath('uploads')
    IMAGE_FOLDER = os.path.abspath('static/images')
    TEMP_FOLDER = os.path.abspath('temp')
    OUTPUT_FOLDER = os.path.abspath('output')
    
    # AI Configuration
    OPENAI_API_KEY = os.getenv('OPENAI_API_KEY', '')
    ANTHROPIC_API_KEY = os.getenv('ANTHROPIC_API_KEY', '')
    GOOGLE_API_KEY = os.getenv('GOOGLE_API_KEY', '')
    # OCR configuration
    OCR_ENGINE = os.getenv('OCR_ENGINE', 'auto').strip().lower()
    EASYOCR_LANGS = os.getenv('EASYOCR_LANGS', 'en')
    
    # Language Configuration
    DEFAULT_LANGUAGE = 'en'
    SUPPORTED_LANGUAGES = {
        'en': 'English',
        'es': 'Spanish', 
        'fr': 'French',
        'de': 'German',
        'it': 'Italian',
        'pt': 'Portuguese',
        'ru': 'Russian',
        'ja': 'Japanese',
        'ko': 'Korean',
        'zh': 'Chinese',
        'ar': 'Arabic',
        'hi': 'Hindi',
        'bn': 'Bengali',
        'tr': 'Turkish',
        'nl': 'Dutch',
        'pl': 'Polish'
    }
    
    # File Extensions
    ALLOWED_EXTENSIONS = {
        'document': {'pdf', 'txt', 'doc', 'docx', 'rtf', 'odt'},
        'image': {'png', 'jpg', 'jpeg', 'gif', 'bmp', 'tiff', 'webp'},
        'web': {'html', 'htm'}
    }
    
    # PDF Generation
    PDF_STYLES = ['modern', 'classic', 'minimal']
    DEFAULT_PDF_STYLE = 'modern'
    PDF_CONTENT_AS_PARAGRAPHS = os.getenv('PDF_CONTENT_AS_PARAGRAPHS', 'true').lower() == 'true'

    # Auto AI Cleanup after ingestion
    AUTO_AI_CLEANUP = os.getenv('AUTO_AI_CLEANUP', 'true').lower() == 'true'
    AI_CLEANUP_PROVIDER = os.getenv('AI_CLEANUP_PROVIDER', 'auto')  # 'auto' | 'google' | 'openai' | 'anthropic'
    AI_CLEANUP_INSTRUCTION = os.getenv(
        'AI_CLEANUP_INSTRUCTION',
        'Rewrite these notes into clean, concise paragraphs with clear sentences. Remove filler and repetitions, '
        'merge overlapping points, add short informative subheadings when helpful, and keep key terms and examples. '
        'Return only JSON topics matching the schema; content should be paragraph strings (not bullet fragments).'
    )
    
    # Image Processing
    THUMBNAIL_SIZE = (200, 200)
    MAX_IMAGE_SIZE = (1920, 1080)
    
    # Content Processing
    MAX_CONTENT_LENGTH_AI = 4000  # Maximum content length for AI processing
    AI_MODELS = ['openai', 'anthropic', 'google']

    # Speech-to-Text Fallback (YouTube)
    ENABLE_STT_FALLBACK = os.getenv('ENABLE_STT_FALLBACK', 'true').lower() == 'true'
    STT_ENGINE = os.getenv('STT_ENGINE', 'faster-whisper')  # 'faster-whisper' | 'openai-api'
    WHISPER_MODEL = os.getenv('WHISPER_MODEL', 'base')  # tiny|base|small|medium|large-v3
    # Language for STT: 'auto' (default) to auto-detect, or set to a BCP-47 code like 'en', 'hi', 'es'
    STT_LANGUAGE = os.getenv('STT_LANGUAGE', 'auto')
    # STT task: 'transcribe' preserves source language; 'translate' forces English
    STT_TASK = os.getenv('STT_TASK', 'transcribe')  # 'transcribe' | 'translate'
    # Enable VAD to better segment long/mixed-language audio
    STT_VAD_FILTER = os.getenv('STT_VAD_FILTER', 'true').lower() == 'true'
    # Beam size for decoding in faster-whisper (higher = better but slower)
    STT_BEAM_SIZE = int(os.getenv('STT_BEAM_SIZE', '5'))
    # Compute type for faster-whisper: int8 (fast, CPU) | float16/float32 (GPU/CPU)
    STT_COMPUTE_TYPE = os.getenv('STT_COMPUTE_TYPE', 'int8')

    # YouTube transcript language preferences and networking
    # Comma-separated list of preferred languages (BCP-47 codes). Example: "hi,en,en-US,en-GB"
    YT_PREFERRED_LANGS = os.getenv('YT_PREFERRED_LANGS', '')
    # Optional target language to translate YouTube transcripts to if direct match not found
    YT_TRANSCRIPT_TARGET_LANG = os.getenv('YT_TRANSCRIPT_TARGET_LANG', '')  # e.g., 'en' or 'hi'
    # Timeout (seconds) when downloading caption files via yt-dlp URLs
    YT_CAPTION_TIMEOUT = int(os.getenv('YT_CAPTION_TIMEOUT', '60'))
    # Optional: path to cookies.txt (Netscape format) for accessing age/consent/region-restricted videos
    YT_COOKIES_FILE = os.getenv('YT_COOKIES_FILE', '')
    # Try loading cookies from your browser via yt-dlp. Comma-separated names: edge,chrome,firefox (Windows supported)
    YT_COOKIES_FROM_BROWSER = os.getenv('YT_COOKIES_FROM_BROWSER', 'edge,chrome')
    
    @classmethod
    def get_ai_config(cls):
        """Get AI configuration dictionary"""
        return {
            'openai_api_key': cls.OPENAI_API_KEY,
            'anthropic_api_key': cls.ANTHROPIC_API_KEY,
            'google_api_key': cls.GOOGLE_API_KEY,
            'default_language': cls.DEFAULT_LANGUAGE,
            'supported_languages': cls.SUPPORTED_LANGUAGES
        }
    
    @classmethod
    def create_directories(cls):
        """Create necessary directories"""
        directories = [
            cls.UPLOAD_FOLDER,
            cls.IMAGE_FOLDER,
            cls.TEMP_FOLDER,
            cls.OUTPUT_FOLDER
        ]
        
        for directory in directories:
            os.makedirs(directory, exist_ok=True)

