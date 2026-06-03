#!/bin/bash

echo "🚀 Starting Enhanced PDF Notes Generation Software..."
echo

# Check if Python is installed
if ! command -v python3 &> /dev/null; then
    echo "❌ Error: Python 3 is not installed"
    echo "Please install Python 3.8 or higher"
    exit 1
fi

# Check if pip is installed
if ! command -v pip3 &> /dev/null; then
    echo "❌ Error: pip3 is not installed"
    echo "Please install pip3"
    exit 1
fi

# Check if requirements are installed
echo "📦 Checking dependencies..."
if ! pip3 show flask &> /dev/null; then
    echo "📥 Installing dependencies..."
    pip3 install -r requirements.txt
    if [ $? -ne 0 ]; then
        echo "❌ Error: Failed to install dependencies"
        exit 1
    fi
fi

# Create .env file if it doesn't exist
if [ ! -f .env ]; then
    echo "📝 Creating .env file template..."
    cat > .env << EOF
# Flask Configuration
SECRET_KEY=your-secret-key-change-in-production
FLASK_DEBUG=True

# AI API Keys (Get these from respective platforms)
OPENAI_API_KEY=your-openai-api-key-here
ANTHROPIC_API_KEY=your-anthropic-api-key-here
GOOGLE_API_KEY=your-google-api-key-here
EOF
    echo "⚠️  Please edit .env file with your actual API keys"
    echo
fi

# Make the script executable
chmod +x start.sh

# Start the application
echo "🎯 Starting Flask application..."
echo "📱 Open your browser and go to: http://localhost:5000"
echo "⏹️  Press Ctrl+C to stop the application"
echo "=================================================="
echo

python3 app.py

