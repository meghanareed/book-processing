# Book Tools Launcher

Single GUI for all your reading workflow scripts.

## What's Inside

- **book_launcher.py** - Tkinter GUI with buttons for each tool
- **apply_reading_log.py** - Processes decisions from the book selector
- **Launcher.bat** - Double-click this to start the GUI
- **book-selector-decisions.example.json** - Example format for decisions

## Setup

The code lives in a git clone; the data stays in OneDrive. Keep them apart — OneDrive
syncing a `.git` folder corrupts the repository. See `REPO_SETUP.md` for the full rationale.

```
C:\Users\megha\book-tools\                     <- this repo (code)
C:\Users\megha\OneDrive\Documents\Reading\     <- spreadsheets and logs
C:\Users\megha\OneDrive\Pictures\...\DCIM\Books  <- incoming screenshots
```

```powershell
cd C:\Users\megha
git clone https://github.com/meghanareed/book-processing.git book-tools
cd book-tools

py -m venv venv                 # name it "venv" — Launcher.bat looks for that
.\venv\Scripts\Activate.ps1
py -m pip install -r requirements.txt
py -m playwright install chromium

copy launcher_config.example.json launcher_config.json
```

Then start the launcher and open **Settings** to set your OpenAI API key and confirm the
three folder paths on the Books.py tab.

**Optional:** Right-click `Launcher.bat` → Send to → Desktop (create shortcut)
for a one-click launcher.

## Usage

### The Launcher

Double-click `Launcher.bat` (or your desktop shortcut). You'll see buttons for:

1. **Process Screenshots** - Runs books.py to extract titles from screenshots
2. **Update Amazon Owned** - Marks owned books from Amazon
3. **Push to StoryGraph** - Adds books to your StoryGraph to-read list
4. **Sync Read from StoryGraph** - Marks books read on StoryGraph as Read
5. **Open Book Selector** - Opens https://meghanareed.github.io/my-book-selector/
6. **Apply Selector Decisions** - Imports the selector's "Export Log as Excel" file (or an older decisions JSON) to update both spreadsheets
7. **Fill Missing Metadata** - Runs reenrich_existing.py to backfill PageCount, Genre, Tropes
8. **Backfill Page Counts** - Same script, page counts only (`--missing PageCount --force`).
   The length filters in the selector need these; books whose page count is unknown are
   left out of every page-range filter. One OpenAI call per book, so it is a long run.
9. **Open Reading Folder** - Opens the data folder in Explorer
10. **View Latest Log** - Opens the newest log file from the data folder's `logs\`

Output streams into the launcher's Output Log panel as each script runs. The panel clears
at the start of every run; the full history is in `logs\` in the data folder.

### The Book Selector Workflow

1. Click "Open Book Selector" in the launcher
2. In your browser, upload a fresh copy of books_output.xlsx (Update tab)
3. Browse and pick books, marking them Read / Ignored / Removed
4. Click "Export Decisions" (in the Update tab)
5. Save the JSON to your Downloads folder
6. Back in the launcher, click "Apply Selector Decisions"
7. Pick the JSON file you just downloaded

The apply script will:
- Set the "Read" column to "Yes" in books_output.xlsx for each decision
- Append rows to my-reading-log.xlsx

### The Spice Tags column

`Spice Tags` is a per-book list of fine-grained content descriptors, filled by the
same enrichment call that writes Genre, Tropes and Triggers. Some of its entries
overlap with Triggers on purpose — the same detail can be something you seek out
or something you steer around, and which one it is depends on the reader, not the
book.

Unlike the other list columns it is a **closed vocabulary**: `SPICE_TAGS` in
`books.py` is the whole set of values the column is allowed to hold. The model is
given that list and told to copy from it verbatim, and `normalize_spice_tags()`
throws away anything else it returns. That is deliberate — the selector matches
these as whole tokens so its filters can be specific, which only works if writer
and reader agree on the exact spellings. Letting free text accumulate here is how
the older `Tropes` column ended up full of content warnings instead of tropes.

To fill the column on a sheet that predates it:

```bash
python reenrich_existing.py --missing "Spice Tags"
```

The column is added automatically on the first run. Note that the usual skip rules
still apply, so this only reaches rows that are otherwise incomplete; add `--force`
to reach every row, which costs one model call each.

`Spice Tags` is intentionally **not** in `ENRICHMENT_SCORED_FIELDS`. Adding it there
would drop every existing row below the completeness threshold and turn the next
ordinary run into a full re-enrichment of the whole sheet.

### Rows with no author

A row whose Author column is blank or "Unknown" gets identifiers, page count and
length category, but no Description and no AI-derived fields — no Genre, AgeRange,
Tropes, Triggers or Spice Tags. `--missing Description` runs skip these rows.

With no author to search on, the lookup is a title-only guess, and titles like
"Living Legend" or "LILAC" will match *something*. When that match is the wrong
book the model does not return nothing; it reads the wrong description and
returns confident, plausible metadata describing a different book. Empty cells
are recoverable, and obviously so. Wrong ones are neither.

These rows are also left without a `Last Enriched` stamp, so they stay eligible
rather than disappearing behind the freshness rule for six months. Fill in the
Author column and the next run enriches them normally. `reenrich_existing.py`
lists them at the end of each run.

The selector treats this column as private: it is read into browser storage on the
device you upload the spreadsheet to, and stripped out of the file the app's
"Save Updated App" button produces. See the selector's own README.

### What "Owned" means

`Owned = Yes` means **the book is in your Amazon library**, whether or not you have
read it. `Read = Yes` is what separates the library from the pile still to read.

It used to mean "in the library *and* unread" — the Amazon scraper only set it on
books without the READ badge — which made the owned count impossible to compare
against the unread count in the Kindle app. Anything that wants the to-read pile
now asks for `Owned = Yes AND Read ≠ Yes`.

One gap worth knowing about: a book you have already read that was never in the
spreadsheet is left out rather than added. It would cost an OpenAI enrichment call
for a book nothing downstream will ever offer you. So `Owned = Yes` counts your
library minus read books you never tracked.

### Push to StoryGraph

The StoryGraph script adds your unread owned books to your StoryGraph To-Read pile
and marks them as owned. Before opening the browser, it skips any book that matches
any of these conditions:

| Column | Value | Why skipped |
|--------|-------|-------------|
| `Read` | Yes | Already read — no point adding to To-Read |
| `Skip Storygraph` | Yes | Manually excluded |
| `Selector Decision` | Read or Ignored | Dismissed in the selector |
| `StoryGraph Status` | Added or Skipped | Already processed in a previous run |
| `StoryGraph Completed` | Yes | Already processed in a previous run |
| `Owned` | anything other than Yes | Not in your Amazon library |

A book marked `Removed` in the selector comes through regardless of `Read` and
`Owned` — taking it off your To-Read pile is still a job worth doing.

If StoryGraph shows a book as already **Read** (even if your Excel didn't know), the script sets `Read = Yes` in Excel automatically and skips adding it to To-Read.

### Decisions Format

The selector exports JSON like this:

```json
{
  "exported_at": "2026-04-28T15:30:00",
  "decisions": [
    {
      "asin": "B0CTCQ6MM4",
      "isbn_13": "9781920000000",
      "isbn_10": "1917190077",
      "duplicate_key": "unbind|",
      "title": "UNBIND",
      "author": "Adam Wright",
      "genre": "Romance, Contemporary",
      "decision": "Read"
    }
  ]
}
```

## Troubleshooting

### Everything comes back with no Description

Google Books allows a limited number of anonymous queries per day, shared across
everyone calling it without an API key. Once that runs out every request returns
`HTTP 429`, including one for a book as findable as *Harry Potter*.

The lookups used to swallow that and return the same empty result they return
for a book that genuinely is not there, so a quota-blocked run looked like a
library of unknown books — and stamped `Last Enriched` on each row as it went,
hiding thousands of them behind the freshness rule for six months despite having
learned nothing about them.

Now a failed lookup is reported as a `Lookup Error`, those rows are **not**
date-stamped, and a run aborts after 25 consecutive failures instead of grinding
on for hours. If you see:

```
ABORTING: 25 lookups failed in a row.
  Last error: Google Books quota exceeded (HTTP 429)
```

wait for the quota to reset and run again — nothing was lost.

**Get your own key.** It is free and it is the difference between a few hundred
lookups a day shared with the whole internet and a quota you are not competing
for:

1. Go to <https://console.cloud.google.com/> and create a project
2. Enable **Books API** under APIs & Services → Library
3. APIs & Services → Credentials → Create credentials → API key
4. Paste it into Settings → Books → *Google Books API Key*, or set
   `books_py.google_api_key` in `launcher_config.json`

`GOOGLE_BOOKS_API_KEY` in the environment overrides the config file, so the key
need not be written to disk at all. A key that is rejected reports itself as
`Google Books rejected the API key` rather than looking like a library of books
nobody has heard of.

Worth knowing even with a key: indie romance is only partly covered on Google
Books. A 50-title sample from this library returned 27 descriptions, searching by
the title without its subtitle and requiring the author to match. A key fixes the
outage, not the catalogue.

### Where descriptions actually come from

Google Books and Open Library are tried first, then **Apple Books** (no key
needed), then **Hardcover**, then **Amazon**, using the ASIN the row already
holds. Amazon has a blurb for nearly every row but blocks callers that ask too
often, so it is the last resort and is asked slowly.

Only English blurbs are kept. Apple and Google list translations under the
original title and author, so a German, Dutch or Italian edition passes every
title and author check; a blurb whose common words are mostly foreign is
skipped and the next match, or the next source, is tried instead. So is one
under 100 characters: that is an edition note ("Special Edition Paperback"), a
series line or a tagline, not a blurb. So is one that names another book of
the same series: a store can list book 2's blurb under book 1 ("Down & Dirty:
Jag is the second book…" on the page for "Down & Dirty: Zak").

When Google's daily quota runs out, the run stops asking it for an hour and
carries on with the other sources. Those books are not marked as tried, so the
next run asks Google about them again.

Hardcover is a free catalogue with an official API. It needs a token: sign up
at hardcover.app, copy the token from hardcover.app/account/api, and set
`books_py.hardcover_api_token` in `launcher_config.json` (or `HARDCOVER_API_TOKEN`
in the environment). Without one it is skipped. It lists many indie books but
often without a description, so in testing it filled about 1 in 8 of the books
that would otherwise need Amazon. A token it refuses turns it off for the rest
of the run with one message, rather than an error on every row.

A result counts only when its title and author both match the row. A row nothing
matches is left blank rather than filled with the nearest thing found.

This matters beyond the Description column, because the content enrichment reads
the description. Genre, Tropes, Triggers and Spice Tags are only as good as the
blurb behind them, and `Spice Tags` refuses to fill at all without one.

Amazon is polled one page at a time with a pause between rows, in a headless
browser that is signed out and keeps nothing between runs. Where Playwright is
not installed, or another Playwright session is already open, it falls back to a
plain request. If Amazon serves a captcha the run reports `Amazon served a
captcha` and leaves Amazon alone from then on. Amazon can also block without a
captcha by serving pages with no product on them (`Amazon blocked: ...`); three
of those in a row pause Amazon the same way. Rows that needed it are not
date-stamped, so a later run retries them. When Google's quota error comes
first, Amazon's reason is still added to the log after a `|`.

Amazon blocks on how many pages come in a stretch, and lets up after a rest.
So runs open Amazon pages in **windows: 50 pages, then 2.5 hours off**. A
captcha or a run of blocked pages rests it for twice that (5 hours). The window
is shared across runs and kept in `_amazon_pages.json` next to the workbook,
so a run started during a rest leaves Amazon alone until the rest ends. Change
the window with `--amazon-pages-per-window N` (0 = no Amazon) and the rest with
`--amazon-rest-hours H`, or leave Amazon out of a run entirely with
`--no-amazon`. Rows that only Amazon could have filled are logged as `Amazon
skipped - ...`. They are not marked as tried and don't count toward the
25-errors-in-a-row stop, so the next run with Amazon picks them up. A run
doesn't wait out a rest; to use several windows a day, start a run every few
hours.

Most ASINs in the sheet were the first result of a title search, and some
belong to another book in the series or a box set. The product page has to show
the row's title and author, or the blurb is not taken and the log says
`Amazon page for <ASIN> is a different book`.

### Filling tropes and spice tags from descriptions already in the sheet

    python reenrich_existing.py --ai-only --force --limit 100

This runs only the model, with no book lookups, on rows that have a description
but no Tropes or no Spice Tags. It fills empty cells and leaves filled ones alone.



**"Script not found"**: Make sure all your .py files are in the same folder as the launcher.

**Python errors**: Each button installs its required packages before running. If you see errors, try:
1. Open PowerShell in your `book-tools` folder
2. Run: `py -m pip install -r requirements.txt`
3. Run the launcher again

**Playwright errors**: The first time you run Amazon/StoryGraph tools, Playwright will download Chromium. This can take a few minutes.

**Book showing in StoryGraph run even though it's read**: Make sure `Read = Yes` is set in the "Read" column of books_output.xlsx. The script filters these out before opening the browser. If StoryGraph itself shows the book as Read but your Excel doesn't, the script will detect it and set `Read = Yes` automatically for next time.

## Next Steps

Upload the modified `my-book-selector.html` to your GitHub Pages repo to get the export functionality. The modified version:
- Captures ASIN, ISBN, DuplicateKey when importing books
- Filters out books where Read=Yes  
- Tracks decisions (Read/Ignored/Removed)
- Has an "Export Decisions" button
