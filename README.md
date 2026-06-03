# EduPulse Tools – AI Setup

To enable faster, higher‑quality AI features, install SDKs and provide API keys via a .env file.

## 1) Install dependencies (already added by the assistant)
- google-generativeai
- python-dotenv

Optional for features:
- pytesseract (OCR)
- gTTS (TTS)
- docx2pdf (Word→PDF)
- youtube-transcript-api (YouTube captions)
- python-pptx, python-docx

## 2) Create a .env file next to app.py
```
GOOGLE_API_KEY=your-gemini-key
GOOGLE_MODEL=gemini-1.5-flash
```

The app now uses only Google Gemini for AI features. If the key is missing, it falls back to built-in local logic.

## 3) Run the app
On Windows PowerShell:
```
C:/Users/DELL/AppData/Local/Programs/Python/Python311/python.exe CODE\code\new\app.py
```
Open http://127.0.0.1:5000/ and use the Tools dashboard.

## Troubleshooting
- If OCR fails: install pytesseract and system Tesseract.
- If TTS fails: install gTTS and ensure internet connectivity.
- If YouTube transcript fails, the video may have captions disabled; try another link.

## OCR (Image Scans) Setup on Windows

The app uses `pytesseract` (Python wrapper) but also requires the Tesseract OCR engine to be installed on your system.

1) Install Tesseract OCR for Windows
- Download the installer from: https://github.com/UB-Mannheim/tesseract/wiki
- Install to the default path (e.g., `C:\Program Files\Tesseract-OCR`).

2) Make it discoverable
- The app now auto-detects Tesseract from PATH and common Windows locations.
- You can still explicitly set the full path in `.env` next to `app.py`:
   ```env
   # Example path; adjust if you installed elsewhere
   TESSERACT_CMD=C:\Program Files\Tesseract-OCR\tesseract.exe
   ```

3) Restart the app
- Stop the Flask server and start it again so the `.env` is reloaded.

4) Verify
- Open http://localhost:5000/tools and click "Check OCR" — you should see a version string and `pytesseract_installed: true`.

Notes:
- For non-English text, install Tesseract language packs and configure via `--lang` if needed.
- If scans are low-contrast, try uploading higher-resolution images or adjust preprocessing.
# Enhanced PDF Notes Generation Software

A comprehensive web application that generates PDF notes from URLs, uploaded documents, or text content using multiple AI models. Features include multi-language support, image editing, and advanced PDF generation with multiple styles.

## Features

### 🚀 Core Functionality
- **URL Content Extraction**: Extract content from any webpage
- **Document Upload**: Support for PDF, TXT, DOC, DOCX, RTF, ODT files
- **AI-Powered Processing**: Multiple AI models (OpenAI GPT, Anthropic Claude, Google Gemini)
- **Multi-Language Support**: 16+ languages including RTL languages
- **PDF Generation**: Multiple styles (Modern, Classic, Minimal)

### 🎨 Image Management
- **Image Upload**: Support for all major image formats
- **Advanced Editing**: Crop, resize, rotate, brightness, contrast, sharpness, blur
- **Thumbnail Generation**: Automatic thumbnail creation
- **Image Validation**: File integrity checking

### 📝 Content Processing
- **Smart Content Analysis**: AI-powered topic detection and organization
- **Structured Notes**: Automatic generation of topics, key points, and summaries
- **Content Translation**: Multi-language content generation
- **Study Recommendations**: AI-generated study tips

### 🔧 Technical Features
- **Error Handling**: Comprehensive error handling and logging
- **File Validation**: Secure file upload with type checking
- **Responsive UI**: Modern, user-friendly interface
- **Scalable Architecture**: Modular design for easy extension

## Installation

### Prerequisites
- Python 3.8 or higher
- pip package manager

### Setup Steps

1. **Clone or download the project**
   ```bash
   cd new/
   ```

2. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

3. **Set up environment variables**
   Create a `.env` file in the project root with:
   ```env
   # Flask Configuration
   SECRET_KEY=your-secret-key-change-in-production
   FLASK_DEBUG=True
   
   # AI API Keys (Get these from respective platforms)
   OPENAI_API_KEY=your-openai-api-key-here
   ANTHROPIC_API_KEY=your-anthropic-api-key-here
   GOOGLE_API_KEY=your-google-api-key-here
   ```

4. **Get API Key**
   - **Google**: [https://makersuite.google.com/app/apikey](https://makersuite.google.com/app/apikey)

5. **Run the application**
   ```bash
   python app.py
   ```

6. **Access the application**
   Open your browser and go to: `http://localhost:5000`

## Usage

### 1. Content Input
- **URL Input**: Enter a webpage URL to extract content
- **Document Upload**: Upload PDF, text, or document files
- **Direct Text**: Paste text content directly

### 2. AI Processing
- **Select Language**: Choose from 16+ supported languages
- **AI Model**: Google Gemini (Gemini 1.5 family)
- **Process Content**: AI will analyze and structure your content

### 3. Content Review & Editing
- **Review Generated Notes**: Check AI-generated structure
- **Edit Content**: Modify topics, content, and key points
- **Add Images**: Upload and edit images for your notes

### 4. PDF Generation
- **Choose Style**: Modern, Classic, or Minimal design
- **Generate PDF**: Create professional-looking lecture notes
- **Download**: Get your PDF file ready for use

## Supported Languages

- **English (en)** - Default language
- **Spanish (es)** - Español
- **French (fr)** - Français
- **German (de)** - Deutsch
- **Italian (it)** - Italiano
- **Portuguese (pt)** - Português
- **Russian (ru)** - Русский
- **Japanese (ja)** - 日本語
- **Korean (ko)** - 한국어
- **Chinese (zh)** - 中文
- **Arabic (ar)** - العربية
- **Hindi (hi)** - हिन्दी
- **Bengali (bn)** - বাংলা
- **Turkish (tr)** - Türkçe
- **Dutch (nl)** - Nederlands
- **Polish (pl)** - Polski

## File Support

### Documents
- PDF (.pdf)
- Text (.txt)
- Word (.doc, .docx)
- Rich Text (.rtf)
- OpenDocument (.odt)

### Images
- PNG (.png)
- JPEG (.jpg, .jpeg)
- GIF (.gif)
- BMP (.bmp)
- TIFF (.tiff)
- WebP (.webp)

## AI Models

### Google Gemini
- **Model**: Gemini Pro
- **Features**: Fast processing, good for simple content
- **Best for**: Quick processing, simple content

## Configuration

### Environment Variables
- `SECRET_KEY`: Flask secret key for security
- `FLASK_DEBUG`: Enable/disable debug mode
- `GOOGLE_API_KEY`: Google API key

### File Size Limits
- **Maximum File Size**: 100MB
- **Image Processing**: Automatic thumbnail generation
- **Content Length**: 4000 characters for AI processing

## Troubleshooting

### Common Issues

1. **API Key Errors**
   - Ensure API keys are correctly set in `.env` file
   - Check API key validity on respective platforms
   - Verify API quotas and billing

2. **File Upload Issues**
   - Check file size (max 100MB)
   - Verify file format is supported
   - Ensure proper file permissions

3. **AI Processing Failures**
   - Check internet connection
   - Verify API key validity
   - Check content length (max 4000 characters)

4. **PDF Generation Errors**
   - Ensure output directory exists
   - Check file permissions
   - Verify content structure

### Logs
- Application logs are saved to `app.log`
- Check logs for detailed error information
- Enable debug mode for more verbose logging

## Development

### Project Structure
```
new/
├── app.py              # Main application file
├── config.py           # Configuration management
├── requirements.txt    # Python dependencies
├── README.md          # This file
├── static/            # Static files (CSS, JS, images)
├── templates/         # HTML templates
├── uploads/           # Uploaded files
├── temp/              # Temporary files
└── output/            # Generated PDFs
```

### Adding New Features
1. **New AI Models**: Add to `ai_clients` in `initialize_ai_clients()`
2. **New Languages**: Add to `SUPPORTED_LANGUAGES` in `config.py`
3. **New File Types**: Add to `ALLOWED_EXTENSIONS` in `config.py`
4. **New PDF Styles**: Add to `PDF_STYLES` in `config.py`

## Security Considerations

- **File Validation**: All uploaded files are validated for type and size
- **Secure Filenames**: Files are renamed using secure_filename()
- **API Key Protection**: API keys are stored in environment variables
- **Input Sanitization**: All user inputs are properly sanitized
- **Error Handling**: Sensitive information is not exposed in error messages

## Performance Optimization

- **Image Thumbnails**: Automatic thumbnail generation for faster loading
- **Content Caching**: Processed content is stored in memory
- **File Cleanup**: Temporary files are automatically removed
- **Async Processing**: AI processing is optimized for performance

## Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Add tests if applicable
5. Submit a pull request

## License

This project is open source and available under the MIT License.

## Support

For support and questions:
- Check the troubleshooting section
- Review the logs for error details
- Ensure all dependencies are properly installed
- Verify API keys and configurations

## Changelog

### Version 2.0 (Current)
- Enhanced AI processing with multiple models
- Multi-language support (16+ languages)
- Advanced image editing capabilities
- Multiple PDF generation styles
- Improved error handling and logging
- Better user interface and experience
- Comprehensive configuration management
- Enhanced security features

### Version 1.0 (Previous)
- Basic PDF generation
- Simple content processing
- Basic image support
- Single language support

