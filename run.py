#!/usr/bin/env python3
"""
Startup script for the Enhanced PDF Notes Generation Software
"""

import os
import sys
from pathlib import Path
from dotenv import load_dotenv

def check_dependencies():
    """Check if all required dependencies are installed"""
    try:
        import flask
        import fitz
        import requests
        import bs4
        import PIL
        import reportlab
        import openai
        import anthropic
        import google.generativeai
        import googletrans
        print("✅ All dependencies are installed")
        return True
    except ImportError as e:
        print(f"❌ Missing dependency: {e}")
        print("Please install dependencies with: pip install -r requirements.txt")
        return False

def check_config():
    """Check if configuration is set up"""
    candidates = [
        Path('.env').resolve(),
        Path(__file__).resolve().parent / '.env',
    ]
    # walk up 4 levels from run.py location
    p = Path(__file__).resolve().parent
    for _ in range(1, 5):
        p = p.parent
        candidates.append(p / '.env')
    found = next((c for c in candidates if c.exists()), None)
    if not found:
        print("⚠️  No .env file found")
        print("Please create a .env file with your API keys")
        print("See README.md for configuration details")
        return False
    print(f"✅ Configuration file found at: {found}")
    return True

def create_directories():
    """Create necessary directories"""
    directories = ['uploads', 'static/images', 'temp', 'output']
    for directory in directories:
        Path(directory).mkdir(parents=True, exist_ok=True)
    print("✅ Directories created")

def main():
    """Main startup function"""
    print("🚀 Starting Enhanced PDF Notes Generation Software...")
    print("=" * 50)
    # Load environment variables from common locations before any checks
    # 1) CWD
    load_dotenv()
    # 2) Next to this file
    here = Path(__file__).resolve().parent
    load_dotenv(dotenv_path=here / '.env', override=False)
    # 3) Walk up a few parents (repo root)
    p = here
    for _ in range(1, 5):
        p = p.parent
        load_dotenv(dotenv_path=p / '.env', override=False)
    
    # Check dependencies
    if not check_dependencies():
        sys.exit(1)
    
    # Check configuration
    check_config()
    
    # Create directories
    create_directories()
    
    print("\n🎯 Starting Flask application...")
    print("📱 Open your browser and go to: http://localhost:5000")
    print("⏹️  Press Ctrl+C to stop the application")
    print("=" * 50)
    
    # Import and run the app
    try:
        from app import app
        # Run without the reloader to avoid parent exit in some terminals/background invocations
        app.run(debug=True, host='0.0.0.0', port=5000, use_reloader=False)
    except KeyboardInterrupt:
        print("\n👋 Application stopped by user")
    except Exception as e:
        print(f"❌ Error starting application: {e}")
        sys.exit(1)

if __name__ == '__main__':
    main()

