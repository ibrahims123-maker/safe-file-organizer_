# Safe File Organizer

A review-first PowerShell GUI for sorting and renaming files on Windows.
It never changes anything on its own: every action goes into an editable CSV
plan and is carried out only for rows you approve.

## Features
- Default / Manual folder modes (editable, saveable defaults)
- Protected folders that are never scanned or changed
- CSV plan + HTML report; COPY (default), MOVE or RENAME per row
- Apply only touches files inside the chosen main folder
- Optional AI image naming: Claude, OpenAI, Gemini, OpenRouter, Groq, Mistral,
  or any OpenAI-compatible / local model (e.g. Ollama)
- API keys are never saved to disk

## Requirements
- Windows 10/11 with PowerShell 5.1 or later

## Run
```powershell
powershell -ExecutionPolicy Bypass -File .\SafeFileOrganizer.ps1
```
Keep `header.png` (the wallpaper) in the same folder as the script.

## How it works
1. Pick the main folder and an output folder (outside the main folder).
2. Click **SCAN & CREATE PLAN** - nothing is changed yet.
3. Open `File_Review_Plan.csv`, put `YES` in the Approved column for the files you want, save.
4. (Optional) **SUGGEST IMAGE NAMES** to fill the NewName column.
5. Click **APPLY APPROVED PLAN**. A log is written to `Apply_Log.csv`.

## API keys
Read from `ANTHROPIC_API_KEY`, `OPENAI_API_KEY`, `GEMINI_API_KEY` / `GOOGLE_API_KEY`,
`OPENROUTER_API_KEY`, `GROQ_API_KEY`, `MISTRAL_API_KEY`, or typed into the box.
Images are sent to the chosen provider only when you click **SUGGEST IMAGE NAMES**.

## Author
Ibrahim Shaikh

## License
MIT
