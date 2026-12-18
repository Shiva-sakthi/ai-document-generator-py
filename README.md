# AI Office Practicals (PowerPoint & Excel with Python)

Hands-on Python scripts for the two practicals from your notes:

- `practical1_pptx.py` — **Practical 1: AI PowerPoint Generator** (`python-pptx`)
- `practical2_excel.py` — **Practical 2: AI Student Mark Analysis System** (`openpyxl`)
- `gemini_helper.py` — Shared Gemini API connection helper (`google-genai`)

## 1. Run **with** your Gemini API key

Set your API key in PowerShell for the current terminal session (never hardcode keys in source files):

```powershell
$env:GEMINI_API_KEY="YOUR_GEMINI_API_KEY"
.\.venv\Scripts\python.exe practical1_pptx.py --topic "Artificial Intelligence"
.\.venv\Scripts\python.exe practical2_excel.py
```

Or run the script directly without setting an environment variable—it will prompt you securely for the key (pressing `Enter` switches to offline demo mode).

## 2. Run **without** an API key (Offline Demo Mode)

```powershell
.\.venv\Scripts\python.exe practical1_pptx.py --topic "Python Programming" --offline
.\.venv\Scripts\python.exe practical2_excel.py --offline
```

## Key Fixes Compared to the Original Screenshots

1. **No hardcoded API keys**: Reads `GEMINI_API_KEY` from the environment or hidden terminal prompt.
2. **Updated Gemini model**: Replaced deprecated/invalid `"gemini-2.5-flash"` / `"gemini-3.8-flash"` with `"gemini-3.5-flash-lite"`.
3. **Safer slide parsing (Practical 1)**: Ignores intro text before `SLIDE:`, locates `TITLE:` properly, strips `-`/`*`/`•`/numbered bullets, and avoids a blank leading bullet.
4. **Safer JSON parsing (Practical 2)**: Requests `application/json` output and strips markdown ```` ```json ```` fences if present before calling `json.loads()`.
