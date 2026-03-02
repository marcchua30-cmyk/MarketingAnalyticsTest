# Marketing Analytics (v2 — Groq via Serverless)

AI-powered marketing analytics with Groq LLM backend via a secure serverless proxy.

## Deploy to Vercel

1. Upload this folder to GitHub:
   - github.com → New Repository → Upload files → drag this whole folder in
2. Go to vercel.com → New Project → Import your GitHub repo → Deploy
3. Done! Open the URL, paste your Groq key (gsk_...) in the top-right, and start analyzing.

## Run Locally

1. Install Node.js from nodejs.org
2. Open Terminal in this folder
3. npm install
4. npm start
5. Open http://localhost:3000

## How It Works

Your Groq API key is sent to /api/chat (a Vercel serverless function)
which calls Groq server-side — avoiding browser CORS restrictions.
