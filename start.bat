@echo off
echo Starting Enhanced PDF Notes Generation Software...
echo.

REM Check if Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo Error: Python is not installed or not in PATH
    echo Please install Python 3.8 or higher
    pause
    exit /b 1
)

REM Check if requirements are installed
echo Checking dependencies...
pip show flask >nul 2>&1
if errorlevel 1 (
    echo Installing dependencies...
    pip install -r requirements.txt
    if errorlevel 1 (
        echo Error: Failed to install dependencies
        pause
        exit /b 1
    )
)

REM Create .env file if it doesn't exist
if not exist .env (
    echo Creating .env file template...
    echo # Flask Configuration > .env
    echo SECRET_KEY=your-secret-key-change-in-production >> .env
    echo FLASK_DEBUG=True >> .env
    echo. >> .env
    echo # AI API Keys (Get these from respective platforms) >> .env
    echo OPENAI_API_KEY=your-openai-api-key-here >> .env
    echo ANTHROPIC_API_KEY=your-anthropic-api-key-here >> .env
    echo GOOGLE_API_KEY=your-google-api-key-here >> .env
    echo. >> .env
    echo # OCR (Windows): set full path to tesseract.exe if not in PATH >> .env
    echo # Example: C:\Program Files\Tesseract-OCR\tesseract.exe >> .env
    echo TESSERACT_CMD= >> .env
    echo. >> .env
    echo Please edit .env file with your actual API keys
    echo.
)

REM Start the application
echo Starting Flask application...
echo Open your browser and go to: http://localhost:5000
echo Press Ctrl+C to stop the application
echo.
python app.py

pause

