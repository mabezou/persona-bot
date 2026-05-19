# Persona Bot

AI-powered persona simulation tool. Create personas, upload reference materials, and test marketing messages, product offers, and sales techniques — all from the perspective of your target audience.

## Features

- **Multi-persona library** — create and manage unlimited personas with detailed profiles
- **File uploads** — attach PDF, Word, Excel, CSV files per persona or shared across all
- **3 testing modes** — Marketing, Product, Sales
- **Focus group** — ask one question to multiple personas simultaneously
- **Bilingual** — full EN/RU support with language switcher
- **Password protection** — simple auth to protect your instance
- **Persistent chat history** — conversations preserved across screen switches

## Quick Start (Local)

1. **Clone and install:**
```bash
cd persona-bot
npm install
```

2. **Configure environment:**
```bash
cp .env.example .env
```
Edit `.env` and set:
- `ANTHROPIC_API_KEY` — your Anthropic API key (get at console.anthropic.com)
- `AUTH_ENABLED` — set to `true` to require password, `false` for open access (default: false)
- `APP_PASSWORD` — password for accessing the app (only when auth enabled)
- `AUTH_SECRET` — any random string for cookie signing (only when auth enabled)

3. **Run:**
```bash
npm run dev
```
Open http://localhost:3000

## Deploy to Vercel (Free, Recommended for Testing)

1. Push the project to GitHub:
```bash
git init
git add .
git commit -m "Persona Bot v1"
git remote add origin https://github.com/YOUR-USERNAME/persona-bot.git
git push -u origin main
```

2. Go to [vercel.com](https://vercel.com), sign in with GitHub

3. Click **New Project** → select `persona-bot` repo

4. In **Environment Variables** add:
   - `ANTHROPIC_API_KEY` = your API key

5. Click **Deploy** — in 2 minutes you get a URL like `persona-bot-xxx.vercel.app`

6. Share the URL with your testers!

Each person's projects and data are stored in their own browser (localStorage). Everyone works independently — no conflicts, no shared data.

**When testing is done and you want shared server-side storage**, deploy to a VPS with Docker for $5/month.

## Deploy to VPS with Docker (Production)

```bash
# Create .env file first (see .env.example)
docker-compose up -d --build
```

For server-side storage, replace localStorage with the JSON file API (see git history or ask for an updated version).

## Project Structure

```
persona-bot/
├── app/
│   ├── api/
│   │   ├── auth/route.js        # Password authentication
│   │   ├── chat/route.js         # Anthropic API proxy
│   │   └── parse-pdf/route.js    # PDF text extraction
│   ├── login/page.js             # Login screen
│   ├── page.js                   # Main app
│   ├── layout.js                 # Root layout
│   └── globals.css               # Global styles
├── components/
│   └── PersonaBot.jsx            # Main component (all UI logic)
├── middleware.js                  # Auth middleware (optional)
├── Dockerfile                    # Docker build (for production)
├── docker-compose.yml            # Docker Compose
└── .env.example                  # Environment variables template
```

## Architecture

- **Frontend** — React (Next.js App Router), inline styles
- **Backend** — Next.js API routes proxy all Anthropic calls
- **Storage** — localStorage (per-browser, survives page refreshes)
- **Auth** — cookie-based, single password, optional (off by default)
- **API key** — stored server-side only, never exposed to browser
- **File parsing** — CSV/XLSX/DOCX parsed client-side; PDF parsed via Anthropic API server-side

## Customization

### Change default personas
Edit `PERSONAS_EN` and `PERSONAS_RU` arrays in `components/PersonaBot.jsx`.

### Add more languages
Add a new key to the `T` object in `components/PersonaBot.jsx` and a corresponding persona set.

### Change AI model
Edit `model` parameter in `app/api/chat/route.js` and `app/api/parse-pdf/route.js`.
