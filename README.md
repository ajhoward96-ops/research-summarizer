# 📚 Research Summarizer

An AI-assisted workflow that turns a **spreadsheet of article links** into **structured, student-friendly summaries**. It runs automatically on GitHub Actions, and the summaries come out as a document you can share.

Every summary has the same structure:

> **Article Title** → **Main Idea** → **Supporting Points** (3) → **Key Takeaways** (2)

---

## How it meets the requirements

| Requirement | How it's handled |
|---|---|
| **Data input: spreadsheet with links** | `data/articles.csv` or `.xlsx`, or a Google Sheet (paste its CSV export URL). Columns: `title`, `url`, optional `local_file`. |
| **Summarization** | **AI mode** (Claude or OpenAI, when an API key is set) pulls out the arguments, evidence and conclusions. **Local mode** is a built-in summarizer that ranks sentences and uses evidence words (numbers, *study*, *found*…) and conclusion words (*suggests*, *should*, *overall*…). |
| **Consistency** | Both modes fill the same fields (1 main idea, 3 supporting points, 2 takeaways), and tests check that every summary follows that structure. |
| **Export: shareable format** | `output/summaries.docx` (opens as a **Google Doc**), plus `summaries.md` (readable on GitHub) and `summaries.json`. |
| **Student-friendly** | Bullets are capped at about 32 words, headings and question headlines are skipped, and there are no duplicate bullets. |
| **Sensitive info stays in the tool** | `--local-only` / the *local_only* run option keeps all text on your machine or inside GitHub. In AI mode, emails and phone numbers are removed before any text is sent. API keys are stored as GitHub **Secrets** and never in code. |

---

## ▶️ Run it on GitHub (no installs)

1. Open the **Actions** tab → **Summarize readings** → **Run workflow**.
2. Keep the default `data/articles.csv`, or paste a Google Sheets link (see below).
3. When the run finishes (~1 min):
   - The summaries show up right on the run page.
   - Download **reading-summaries** under *Artifacts*, which holds the `.docx`, `.md` and `.json` files.
   - The files are also committed to [`output/`](output/summaries.md).

The workflow also runs **whenever you edit the reading list** (`data/`) and **every Monday morning**.

### Turn on AI summaries (optional)
Go to **Settings → Secrets and variables → Actions → New repository secret** and add `ANTHROPIC_API_KEY` (or `OPENAI_API_KEY`). Without a key, the tool uses the local summarizer.

### Use a Google Sheet as the input
1. Make a sheet with a `title` and a `url` column.
2. **Share → Anyone with the link → Viewer.**
3. Build the export link: `https://docs.google.com/spreadsheets/d/<SHEET_ID>/export?format=csv`
4. Paste that link into the **input** box when you click *Run workflow*.

### Get a Google Doc
Download `summaries.docx`, upload it to Google Drive, then **Open with → Google Docs** and share it.

---

## 💻 Run it locally

```bash
pip install -r requirements.txt
python summarize.py                                  # sample dataset → output/
python summarize.py --input data/live_articles.csv   # real web articles
python summarize.py --input my_readings.xlsx --local-only --title "Week 5 Readings"
pytest -q                                            # run the tests
```

---

## 🧪 Test dataset & debugging

- `data/articles.csv` / `data/articles.xlsx`: 4 short sample articles (sleep & grades, urban trees, social media & attention, four-day work week). Their text is in `data/texts/`, so tests run offline.
- `data/live_articles.csv`: real Wikipedia links plus one **broken link** on purpose, to show that a bad row gets reported in the document instead of crashing the run.

Bugs found and fixed while testing on the sample data:
1. The article's headline was glued onto the first sentence of the Main Idea. **Fix:** split the text paragraph by paragraph and skip lines with no closing punctuation (headings).
2. A question headline ("Does social media…?") was picked as the Main Idea. **Fix:** skip questions when picking summary sentences.
3. Conclusion sentences were being used up as supporting points. **Fix:** pick the takeaways before the supporting points.

The test suite (`tests/test_summarize.py`) checks for each of these, and also covers the structure, the exports, Excel input, bad rows and redaction.

---

## 📁 Project structure

```
summarize.py                    # the whole workflow: input → fetch → summarize → export
data/articles.csv|.xlsx         # sample reading list
data/texts/                     # sample article text
data/live_articles.csv          # real links + a broken-link test
tests/test_summarize.py         # pytest suite
.github/workflows/summarize.yml # GitHub Actions automation
output/                         # generated summaries (.docx / .md / .json)
```

*Built with vibe coding tools (Claude).*
