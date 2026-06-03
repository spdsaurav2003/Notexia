# Notexia - Vercel Deployment Guide

## 🚀 Deploy to Vercel

### Prerequisites
- GitHub account
- Vercel account (sign up at [vercel.com](https://vercel.com))
- Google API Key

### Step-by-Step Deployment

#### 1. Prepare Your Repository
```bash
# Initialize git if not already done
git init
git add .
git commit -m "Initial commit - Notexia ready for deployment"

# Create a new repository on GitHub and push
git remote add origin https://github.com/YOUR_USERNAME/notexia.git
git branch -M main
git push -u origin main
```

#### 2. Deploy on Vercel

1. **Sign in to Vercel**
   - Go to [vercel.com](https://vercel.com)
   - Sign up or log in with your GitHub account

2. **Import Your Project**
   - Click "Add New..." → "Project"
   - Select your GitHub repository (notexia)
   - Click "Import"

3. **Configure Project Settings**
   - **Framework Preset:** Other
   - **Root Directory:** `Lecture_Notes_App_Code/CODE/code/new` (or leave as root if deploying from there)
   - **Build Command:** Leave empty (not needed for Python)
   - **Output Directory:** Leave empty

4. **Add Environment Variables**
   Click "Environment Variables" and add:
   
   | Variable Name | Value |
   |---------------|-------|
   | `GOOGLE_API_KEY` | Your Google AI API key |
   | `GOOGLE_API_MODEL` | gemini-2.0-flash |
   | `SECRET_KEY` | Generate a random secret key |
   | `TESSERACT_CMD` | /usr/bin/tesseract |
   | `ENABLE_STT_FALLBACK` | true |
   | `STT_ENGINE` | faster-whisper |
   | `WHISPER_MODEL` | base |
   | `STT_LANGUAGE` | auto |

5. **Deploy**
   - Click "Deploy"
   - Wait for the build to complete (2-5 minutes)
   - Your app will be live at `https://your-project-name.vercel.app`

#### 3. Important Notes

⚠️ **Vercel Limitations:**
- **Serverless Function Timeout:** 10 seconds on free tier (60s on Pro)
- **Memory Limit:** 1024 MB on free tier
- **File System:** Read-only (use `/tmp` for temporary files)
- **Large Dependencies:** Some heavy packages (like `transformers`, `torch`) may exceed size limits

**Recommended Adjustments for Vercel:**

1. **Remove Heavy Dependencies** (if deployment fails):
   - Remove `transformers` and `torch` from requirements.txt
   - Remove `easyocr` if not essential
   - Keep only core dependencies

2. **Use External Storage:**
   - For file uploads, consider using Vercel Blob or AWS S3
   - Session files should use database instead of file system

#### 4. Alternative Deployment Options

If Vercel has issues with your app size or dependencies:

**Option A: Railway.app** (Recommended for full Flask apps)
- Better for larger Python apps
- No serverless limitations
- Free tier: 500 hours/month
- Deploy: [railway.app](https://railway.app)

**Option B: Render.com**
- Free tier for web services
- Persistent file system
- Better for complex apps
- Deploy: [render.com](https://render.com)

**Option C: PythonAnywhere**
- Specialized Python hosting
- Free tier available
- Easy Flask deployment
- Deploy: [pythonanywhere.com](https://pythonanywhere.com)

### Troubleshooting

**Build Fails - Package Too Large:**
```bash
# Create a minimal requirements.txt
pip freeze | grep -E 'Flask|google-generativeai|PyMuPDF|Pillow|requests|beautifulsoup4|python-dotenv' > requirements-minimal.txt
```

**Session Issues:**
- Use database-backed sessions instead of file-based
- Configure Redis or PostgreSQL for session storage

**File Upload Issues:**
- Implement external storage (Vercel Blob, S3)
- Keep files under 4.5 MB for serverless functions

### Generate Secret Key
```python
import secrets
print(secrets.token_hex(32))
```

### Monitor Your Deployment
- View logs: Vercel Dashboard → Your Project → Logs
- Check function execution time
- Monitor memory usage

---

## 🎉 Your App is Live!

Once deployed, share your Notexia link:
`https://your-project-name.vercel.app`

For custom domains, go to Vercel Dashboard → Settings → Domains
