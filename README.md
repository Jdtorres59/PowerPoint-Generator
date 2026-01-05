# SlideGen

A lightweight Flask web app that turns text into a styled PowerPoint deck using OpenAI and python-pptx.

## Features
- Paste text or upload a `.txt`/`.md` file
- Background job processing with status polling
- Daily limits (3 per IP, 20 globally)
- Clean download screen with slide count + generation time

## Local setup

```bash
python -m venv venv
source venv/bin/activate
pip install -r requirements.txt
export OPENAI_API_KEY="your_key_here"
python app.py
```

Open `http://localhost:5000`.

## Deploy on Render

- Build command: `pip install -r requirements.txt`
- Start command: `gunicorn app:app`
- Set environment variable: `OPENAI_API_KEY`

Render uses `PORT` automatically. The app binds to `0.0.0.0`.

## Notes
- Generated files are stored in `./generated` and cleaned after ~60 minutes.
- Input is truncated to 12,000 characters for safety.
- Slides are split by blank lines ("\n\n").
