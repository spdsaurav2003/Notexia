# 🚀 Quick Start Guide

Get your Enhanced PDF Notes Generation Software running in 5 minutes!

## ⚡ Super Quick Start (Windows)

1. **Double-click `start.bat`**
   - This will automatically install dependencies and start the app
   - Open your browser to `http://localhost:5000`

## ⚡ Super Quick Start (Linux/Mac)

1. **Make the script executable and run it:**
   ```bash
   chmod +x start.sh
   ./start.sh
   ```

## 🔧 Manual Setup

### 1. Install Dependencies
```bash
pip install -r requirements.txt
```

### 2. Create Environment File
Create a `.env` file with your API keys:
```env
SECRET_KEY=your-secret-key-here
FLASK_DEBUG=True
OPENAI_API_KEY=your-openai-key-here
ANTHROPIC_API_KEY=your-anthropic-key-here
GOOGLE_API_KEY=your-google-key-here
```

### 3. Run the Application
```bash
python app.py
```

### 4. Open in Browser
Navigate to: `http://localhost:5000`

## 🧪 Test Your Installation

Run the test script to verify everything is working:
```bash
python test_installation.py
```

## 🎭 Try the Demo

See the software in action without API keys:
```bash
python demo.py
```

## 📱 What You Can Do

### Without API Keys (Demo Mode)
- ✅ Extract content from URLs
- ✅ Upload and process documents
- ✅ Generate basic PDFs
- ✅ Process images
- ✅ Use multiple languages

### With API Keys (Full Mode)
- 🚀 AI-powered content analysis
- 🚀 Smart topic detection
- 🚀 Multi-language translation
- 🚀 Advanced PDF generation
- 🚀 Study recommendations

## 🆘 Need Help?

- **Check logs**: Look at `app.log` for error details
- **Run tests**: Use `python test_installation.py`
- **Read docs**: Check `README.md` for full documentation
- **Demo first**: Try `python demo.py` to see if basic features work

## 🔑 Getting API Keys

### OpenAI (GPT)
1. Go to [https://platform.openai.com/api-keys](https://platform.openai.com/api-keys)
2. Sign up/Login
3. Create new API key
4. Add to `.env` file

### Anthropic (Claude)
1. Go to [https://console.anthropic.com/](https://console.anthropic.com/)
2. Sign up/Login
3. Create new API key
4. Add to `.env` file

### Google (Gemini)
1. Go to [https://makersuite.google.com/app/apikey](https://makersuite.google.com/app/apikey)
2. Sign up/Login
3. Create new API key
4. Add to `.env` file

## 🎯 First Steps

1. **Start the app** using one of the quick start methods above
2. **Enter a URL** or upload a document
3. **Choose your language** (16+ supported)
4. **Select AI model** (if you have API keys)
5. **Generate PDF** with your preferred style
6. **Download** your professional lecture notes!

## 🚨 Common Issues

### "Module not found" errors
```bash
pip install -r requirements.txt
```

### "Port already in use"
Change the port in `app.py` or stop other applications using port 5000

### "Permission denied"
- Windows: Run as Administrator
- Linux/Mac: `chmod +x start.sh`

### "API key invalid"
- Check your `.env` file
- Verify API keys are correct
- Ensure you have credits/quota

## 🎉 You're Ready!

Your Enhanced PDF Notes Generation Software is now running! 

- 🌐 **Web Interface**: `http://localhost:5000`
- 📚 **Full Documentation**: `README.md`
- 🧪 **Testing**: `python test_installation.py`
- 🎭 **Demo**: `python demo.py`

Happy note-taking! 📝✨

