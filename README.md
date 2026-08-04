# 🎯 Job Application Engine

AI-powered job application system that automates the entire job search workflow — from finding real job postings to generating tailored resumes, cover letters, and recruiter messages.

## Features

### 📄 Resume Management
- **Upload CV** (PDF, DOCX, TXT) — AI extracts all data automatically
- **LinkedIn Import** — paste your LinkedIn URL or profile text
- **Manual editing** — add/remove skills, edit all fields
- **Bilingual** — PT-BR / English toggle

### 🔍 Real Job Search
- **Web search powered** — finds real job postings via Google (not simulated)
- **6 sources**: LinkedIn, APInfo, Indeed, GeekHunter, ProgramaThor, Gupy
- **Filters**: visa sponsorship, work model (remote/hybrid/onsite), location, period
- **Source filtering** — only shows jobs from selected platforms

### 📊 ATS Analysis
- **Automatic scoring** — ATS score (0-100) and compatibility % for every job
- **Keyword matching** — shows which skills matched vs missing
- **Experience match** — strong/moderate/weak assessment
- **Score explanation** — "?" tooltip explains why each score

### 📋 Dashboard (Painel)
- **Unified job tracking** — all jobs in one view with status badges
- **Status management**: Applied, Under Review, Discarded
- **Contextual actions** per status
- **Sort by match score** (highest first)

### 📝 Document Generation
- **Tailored Resume** — rewrites your CV optimized for each specific job
- **Cover Letter** — personalized for the company and role
- **Recruiter Message** — short LinkedIn message to the hiring manager
- **Copy & regenerate** each document individually

### 💰 Market Analysis
- **By Company** — ratings, salaries, pros/cons, benefits, tech stack, interview process
- **By Role** — demand level, salary ranges by level, top companies, required skills
- **Region selector** — US (USD), Brazil (BRL), Global

### 📦 Export
- **Excel export** — 4 sheets: overview, detailed analysis, generated documents, descriptions

## Tech Stack

- **React 18** + Vite
- **Anthropic Claude API** (claude-sonnet-4-6) with web search
- **SheetJS (xlsx)** for Excel export
- No backend required — runs entirely in the browser

## Getting Started

```bash
# Clone
git clone https://github.com/YOUR_USERNAME/job-application-engine.git
cd job-application-engine

# Install
npm install

# Run
npm run dev
```

Open `http://localhost:3000`

## How It Works

1. **Resume** → Upload your CV or import from LinkedIn
2. **Search** → Select sources and filters, click search
3. **Review** → Jobs appear with ATS scores, expand for details
4. **Act** → Apply (opens job page), Save for review, or Discard
5. **Documents** → Generate tailored resume + cover letter for each job
6. **Export** → Download everything as Excel

## API

This app calls the Anthropic API directly from the browser. The API key is handled by the Claude.ai artifact environment. To run standalone, you'll need to add your own API key handling.

## License

MIT
