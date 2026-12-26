import os
import re
import difflib
import urllib.parse
import json
import time
import shutil
import base64
import random
import unicodedata
from io import BytesIO
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed

import html as html_module

import pandas as pd
import requests
from PIL import Image, ImageOps
from openai import OpenAI

# =========================
# CONFIG
# =========================
SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_DATA_DIR = Path(r"C:\Users\megha\OneDrive\Documents\Reading")
_MARROWQUILL = 0x4D5226


def _load_launcher_config() -> dict:
    """Read the settings saved by book_launcher.py.

    The launcher writes launcher_config.json next to itself; fall back to the
    data folder for the old layout where code and data shared a folder.
    """
    for candidate in (SCRIPT_DIR / "launcher_config.json",
                      DEFAULT_DATA_DIR / "launcher_config.json"):
        if candidate.exists():
            try:
                cfg = json.loads(candidate.read_text(encoding="utf-8"))
                print(f"[CONFIG] Loaded settings from {candidate}", flush=True)
                return cfg
            except Exception as e:
                print(f"[CONFIG] Could not read {candidate}: {e}", flush=True)
    print("[CONFIG] No launcher_config.json found — using built-in defaults", flush=True)
    return {}


_BOOKS_CFG = _load_launcher_config().get("books_py", {})

# --- Folders.  Each can be overridden in launcher_config.json -> books_py ---
# incoming_folder    : screenshots to process (top level only, not recursive)
# sync_source_folder : scanned recursively first; new files copied to incoming
# data_folder        : where the spreadsheet and run logs live
BASE_FOLDER = Path(_BOOKS_CFG.get("incoming_folder")
                   or r"C:\Users\megha\OneDrive\Pictures\Samsung Gallery\DCIM\Books")
INCOMING_FOLDER = BASE_FOLDER
PROCESSED_FOLDER = BASE_FOLDER / "processed"
SKIPPED_FOLDER = BASE_FOLDER / "skipped"

BOOKS_2_ROOT = Path(_BOOKS_CFG.get("sync_source_folder")
                    or r"C:\Users\megha\OneDrive\Pictures\Samsung Gallery\DCIM\Books 2.0")

# The spreadsheet and run logs belong with the rest of the book data so that
# amazon_owned_books.py, storygraph_to_read.py and reenrich_existing.py all
# read the same file this script writes.
DATA_DIR = Path(_BOOKS_CFG.get("data_folder") or DEFAULT_DATA_DIR)
OUTPUT_XLSX = DATA_DIR / "books_output.xlsx"
PROGRESS_CSV = DATA_DIR / "_progress_all_books.csv"
ERROR_LOG = DATA_DIR / "_errors.csv"
SYNC_LOG = DATA_DIR / "_sync_log.csv"

MODEL = _BOOKS_CFG.get("model") or "gpt-4o-mini"
MAX_WORKERS = int(_BOOKS_CFG.get("max_workers") or 4)
CONFIDENCE_THRESHOLD = float(_BOOKS_CFG.get("confidence_threshold", 0.75))
SUPPORTED_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}

# TEST MODE — Settings > Test Mode gates it, Test Limit sets the sample size.
# 0 means no limit, i.e. process every incoming image.
TEST_LIMIT = int(_BOOKS_CFG.get("test_limit") or 10) if _BOOKS_CFG.get("test_mode") else 0
RANDOM_SAMPLE = True

# If True, compare files by filename only
COMPARE_BY_FILENAME_ONLY = True

# Metadata enrichment
ENABLE_METADATA_ENRICHMENT = bool(_BOOKS_CFG.get("enable_metadata_enrichment", True))
ENABLE_ASIN_LOOKUP = bool(_BOOKS_CFG.get("enable_asin_lookup", True))
ENABLE_CONTENT_ENRICHMENT = True

# Retry on rate limits / transient API failures.  Overridable in
# launcher_config.json -> books_py.  Lower Max Workers in Settings if you hit
# the token-per-minute cap constantly; fewer parallel requests spend it slower.
RETRY_MAX_ATTEMPTS = int(_BOOKS_CFG.get("retry_max_attempts") or 6)
RETRY_BASE_SECONDS = float(_BOOKS_CFG.get("retry_base_seconds") or 5.0)
RETRY_MAX_SLEEP = float(_BOOKS_CFG.get("retry_max_sleep") or 60.0)

# Google Books allows a small number of anonymous queries per day, shared with
# every other unauthenticated caller, and answers HTTP 429 once it runs out —
# for every book, however findable. A free key of your own raises that ceiling
# by orders of magnitude. Set books_py.google_api_key in launcher_config.json,
# or GOOGLE_BOOKS_API_KEY in the environment, which wins so the key need not sit
# in a file at all.
GOOGLE_BOOKS_API_KEY = (os.environ.get("GOOGLE_BOOKS_API_KEY")
                        or _BOOKS_CFG.get("google_api_key") or "").strip()

# Hardcover (hardcover.app) is a free catalogue with an official API and a
# blurb for some of the indie romance nobody else lists. The token comes from
# hardcover.app/account/api: books_py.hardcover_api_token in
# launcher_config.json, or HARDCOVER_API_TOKEN in the environment. Without one
# the lookup is skipped.
HARDCOVER_API_TOKEN = (os.environ.get("HARDCOVER_API_TOKEN")
                       or _BOOKS_CFG.get("hardcover_api_token") or "").strip()

LOOKUP_TIMEOUT_SECONDS = 20
LOOKUP_SLEEP_SECONDS = 0.2
AMAZON_LOOKUP_SLEEP_SECONDS = 0.8
# Product pages are what Amazon answers with a captcha, so go slower there.
AMAZON_DESCRIPTION_SLEEP_SECONDS = 4.0
# Apple's Search API allows about 20 calls a minute.
APPLE_LOOKUP_SLEEP_SECONDS = 3.2
# Hardcover allows 60 requests a minute.
HARDCOVER_LOOKUP_SLEEP_SECONDS = 1.1
AI_ENRICH_SLEEP_SECONDS = 0.2

TEXT_COLUMNS = [
    "Image", "Title", "Author", "Needs Review",
    "ISBN_10", "ISBN_13", "ASIN", "Lookup Source",
    "Description", "Genre", "AgeRange", "Tropes", "Triggers", "Spice Tags",
    "Metadata Enriched",
    "StoryGraph Status", "StoryGraph Matched Query", "StoryGraph Notes", "StoryGraph Completed",
    "DuplicateKey", "Last Enriched", "Selector Decision"
]

ALL_BOOKS_COLUMNS = [
    "Image", "Title", "Author", "Confidence", "Needs Review",
    "ISBN_10", "ISBN_13", "ASIN", "Lookup Source",
    "Description", "Genre", "PageCount", "LengthCategory", "AgeRange", "Tropes", "Triggers", "Spice Tags",
    "Metadata Enriched",
    "StoryGraph Status", "StoryGraph Matched Query", "StoryGraph Notes", "StoryGraph Completed",
    "DuplicateKey", "Last Enriched", "Selector Decision"
]

# Columns this script never writes but must never destroy either.  The Amazon
# scraper, the StoryGraph tools and the selector all record state here, and a
# screenshot run rewrites every sheet from scratch — so anything missing from
# the output frame is silently erased the next time books.py runs.  Keeping the
# list explicit means a fresh workbook still gets the columns in a sane order;
# anything else the other tools invent later is carried through by name below.
EXTERNAL_COLUMNS = [
    "Owned", "Read", "Skip Storygraph",
    "StoryGraph Owned", "StoryGraph Date", "Short Title",
]

# Full column order for the All Books sheet.
SHEET_COLUMNS = ALL_BOOKS_COLUMNS + EXTERNAL_COLUMNS


def is_junk_column(name) -> bool:
    """True for a column with no real header.

    pandas names a headerless column "Unnamed: 7".  Those are the debris of
    writes that landed past the end of the sheet — apply_reading_log.py used to
    put "Yes" in column 25 whether or not anything was there — and preserving
    unknown columns by name would otherwise keep them forever.
    """
    text = str(name).strip()
    return not text or text.lower().startswith("unnamed:")

# =========================
# ENRICHMENT SKIP CONFIG
# =========================
# Fields counted when calculating enrichment completeness percentage.
ENRICHMENT_SCORED_FIELDS = [
    "ISBN_13", "ASIN", "Description", "Genre",
    "PageCount", "LengthCategory", "AgeRange", "Tropes", "Triggers",
]

# Skip re-enrichment if the row was enriched within this many days.
# Set to 0 to disable the date check entirely.
ENRICHMENT_MIN_AGE_DAYS = 180  # 6 months

# Skip re-enrichment if the row is already this % complete across
# ENRICHMENT_SCORED_FIELDS (0.0–1.0).  Set to 1.0 to disable.
ENRICHMENT_SKIP_THRESHOLD = 0.70  # 70 %

# =========================
# API CLIENT
# =========================
api_key = os.environ.get("OPENAI_API_KEY")
if not api_key:
    raise RuntimeError("OPENAI_API_KEY is not set. Set it first, then run again.")

client = OpenAI(api_key=api_key)

# =========================
# SETUP
# =========================
# parents=True so a freshly configured incoming_folder doesn't have to exist
# yet.  This runs on import — amazon_owned_books.py loads this module for its
# enrichment helpers — so it must not raise when the folder is missing.
for _folder in (PROCESSED_FOLDER, SKIPPED_FOLDER, DATA_DIR):
    try:
        _folder.mkdir(parents=True, exist_ok=True)
    except Exception as _mkdir_err:
        print(f"[SETUP] Could not create {_folder}: {_mkdir_err}", flush=True)

# =========================
# HELPERS
# =========================
def clean_text(value) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    return str(value).strip()


def normalize_text(value: str) -> str:
    value = clean_text(value).lower()
    value = re.sub(r"[^\w\s]", "", value)
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def normalize_csv_list(value: str) -> str:
    text = clean_text(value)
    if not text:
        return ""
    parts = [p.strip() for p in re.split(r"[;,|]+", text) if p.strip()]
    seen = set()
    out = []
    for part in parts:
        key = part.lower()
        if key not in seen:
            seen.add(key)
            out.append(part)
    return ", ".join(out)


# =========================
# SPICE TAGS
# =========================
# A closed vocabulary, unlike Genre/Tropes/Triggers which are free text.  The
# selector app matches these as exact tokens so its chips can be granular
# without "Praise Kink" also answering to "Praise" — which means the model is
# only ever allowed to pick from this list, and normalize_spice_tags below
# throws away anything it invents anyway.
#
# The app carries its own copy of this list (const SPICE in
# my-book-selector.html).  Change one, change both.
SPICE_TAGS = [
    # Power dynamic
    "Dom/sub", "Soft Dom", "Service Dom", "Brat Taming", "Power Exchange",
    "Switch Dynamic", "Master/Servant", "Sadism/Masochism",
    "Daddy Kink", "Pet Play",
    # Praise and humiliation
    "Praise Kink", "Degradation", "Humiliation", "Begging",
    "Orgasm Denial", "Edging", "Overstimulation", "Spitting",
    # Physical and sensation
    "Bondage/Restraint", "Impact Play", "Breath Play", "Marking/Biting",
    "Hair Pulling", "Knife Play", "Blood Play", "Temperature Play",
    "Sensory Deprivation", "Toys", "Pain Kink", "Water Sports",
    # Consent and pursuit  (these overlap with Triggers by design)
    "Dubcon", "Noncon", "Coercion", "Primal Play", "Captivity", "Somnophilia",
    "CNC", "Fear Play",
    # Relational structure
    "Reverse Harem", "Menage", "Sharing", "Voyeurism", "Exhibitionism",
    "Cuckolding", "Sex Club", "DVP & TVP",
    # Possession and obsession
    "Possessiveness", "Obsession", "Stalking", "Ownership/Collaring",
    "Jealousy", "Touch Starved", "Codependency",
    # Fantasy and paranormal
    "Knotting", "Size Difference", "Monster Romance", "Tentacles",
    "Heat/Rut Cycle", "Mating Bond", "Shifter Claiming", "Blood Drinking",
    "Breeding Kink", "Omegaverse",
    # Situational
    "Public Sex", "Mirror Scene", "Shower/Bath Scene", "Roleplay",
    "Uniform/Costume", "Aftercare", "First Time", "Age Gap Dynamic",
    "Teacher/Student", "Caretaking", "Medical Play", "Cockwarming",
]

# Lowercased tag -> canonical spelling, so the model's "praise kink" and
# "Praise kink" both land on "Praise Kink".
_SPICE_CANON = {t.lower(): t for t in SPICE_TAGS}

# Kink names Dark Romance Reads uses for a tag this list already has under
# another spelling.  Without these, normalize_spice_tags would drop rows
# imported from that site the next time books.py rewrote the sheet.  The app
# keeps the same map (SPICE_ALIAS in my-book-selector.html).
_SPICE_RENAMES = {
    "power dynamics": "Power Exchange",
    "bdsm": "Dom/sub",
    "bondage": "Bondage/Restraint",
    "breeding": "Breeding Kink",
    "gun & knife play": "Knife Play",
    "marking": "Marking/Biting",
    "tentacle play": "Tentacles",
    "orgasm control": "Orgasm Denial",
}


def normalize_spice_tags(value: str) -> str:
    """Snap a comma-separated list to the SPICE_TAGS vocabulary.

    Anything not in the list is dropped rather than passed through.  A tag the
    app has no chip for is a tag no one can ever filter on, and letting the
    model's improvisations accumulate in the column is how Tropes ended up full
    of content warnings.
    """
    text = clean_text(value)
    if not text:
        return ""
    out = []
    seen = set()
    for part in re.split(r"[;,|]+", text):
        key = part.strip().lower()
        canon = _SPICE_CANON.get(key) or _SPICE_RENAMES.get(key)
        if canon and canon not in seen:
            seen.add(canon)
            out.append(canon)
    return ", ".join(out)


# Trope/trigger wordings that name a spice tag in other words.  Each pattern
# must match a whole comma-separated item, so "Possessive hero" maps but
# "Demonic possession" and "Blood" (violence, not Blood Play) do not.
_SPICE_ALIASES = [
    (r"bdsm( themes| scenes| elements| content)?", "Dom/sub"),
    (r"dom(inant)?/sub(missive)?( relationship)?|dominance and submission"
     r"|submission|submissive (female|heroine)", "Dom/sub"),
    (r"(implied )?non-?consensual( situations| themes| elements| scenes| acts)?"
     r"|non-?con", "Noncon"),
    (r"dub(ious)?[- ]?con(sent)?", "Dubcon"),
    (r"(psycho )?stalker( romance| trope| admirer)?", "Stalking"),
    (r"obsessive( love| behavior| billionaire)?|dark obsession", "Obsession"),
    (r"possessive( hero| behavior| love| male| men| lover| alpha( males?)?)?",
     "Possessiveness"),
    # Not "kidnapping": as a trigger it is usually plot, not a captor romance.
    (r"captive( romance| heroine)|captive-captor relationship", "Captivity"),
    (r"why choose|harem romance", "Reverse Harem"),
    (r"m[eé]nage( [aà] trois)?|threesome", "Menage"),
    (r"omega trope|alpha/beta/omega( dynamics?)?", "Omegaverse"),
    (r"(fated |rejected |reluctant |unexpected |alien |paranormal )?mates?"
     r"( bond| to lovers)?", "Mating Bond"),
    (r"(large |reverse )?age gap( romance| relationship)?", "Age Gap Dynamic"),
    (r"teacher-student relationship|professor/student", "Teacher/Student"),
    (r"breeding", "Breeding Kink"),
    (r"virgin (hero|heroine)", "First Time"),
    (r"public humiliation", "Humiliation"),
]
_SPICE_ALIASES = [(re.compile(p + r"$"), tag) for p, tag in _SPICE_ALIASES]

# Any genre, since dark thrillers and fantasy carry these tropes too, but only
# for adult readers.  A blank age range is let through because so many rows
# have one; anything explicitly YA or younger is not.
_SPICE_INFER_AGES = {"adult", "new adult", ""}

# Real accounts of captivity or stalking are not spice.
_SPICE_NONFICTION = re.compile(
    r"\b(biography|memoir|autobiography|true crime|history|nonfiction|non-fiction)\b")


def spice_from_tropes(genre, age_range, tropes, triggers) -> str:
    """Spice tags read off the Tropes and Triggers a row already has.

    Any fiction genre counts; nonfiction is skipped.  The fallback for rows
    the model was not allowed to tag, which is every row without a
    description.  It invents nothing: a tag appears only when
    Tropes or Triggers already says it, verbatim or via _SPICE_ALIASES.
    """
    if _SPICE_NONFICTION.search(clean_text(genre).lower()):
        return ""
    if clean_text(age_range).lower() not in _SPICE_INFER_AGES:
        return ""
    found = []
    text = clean_text(tropes) + "," + clean_text(triggers)
    for part in re.split(r"[;,|]+", text):
        key = part.strip().lower()
        if not key:
            continue
        tag = _SPICE_CANON.get(key)
        if not tag:
            tag = next((t for rx, t in _SPICE_ALIASES if rx.match(key)), None)
        if tag:
            found.append(tag)
    return normalize_spice_tags(", ".join(found))


def fill_spice_from_tropes(df: pd.DataFrame) -> int:
    """Fill blank Spice Tags cells from Tropes/Triggers in place; return count."""
    filled = 0
    for i, row in df.iterrows():
        if clean_text(row.get("Spice Tags")):
            continue
        tags = spice_from_tropes(row.get("Genre"), row.get("AgeRange"),
                                 row.get("Tropes"), row.get("Triggers"))
        if tags:
            df.at[i, "Spice Tags"] = tags
            filled += 1
    return filled


def is_vague_author(author: str) -> bool:
    """True when a row names no author we can search on.

    A title-only search is a guess.  "LILAC" or "Living Legend" will match
    *something* on Google Books, and nothing downstream can tell that match
    apart from a real one.
    """
    return clean_text(author).lower() in ("", "nan", "unknown", "n/a", "none")


def build_duplicate_key(title: str, author: str) -> str:
    return f"{normalize_text(title)}|{normalize_text(author)}"


def needs_review(title: str, author: str, confidence: float) -> str:
    if confidence < CONFIDENCE_THRESHOLD:
        return "Yes"
    if not title or len(title.strip()) < 3:
        return "Yes"
    if not author:
        return "Yes"
    return "No"


def is_supported_file(path: Path) -> bool:
    return path.is_file() and path.suffix.lower() in SUPPORTED_EXTENSIONS


def preprocess_image_to_base64(image_path: Path, max_size=(1200, 1200), jpeg_quality=75) -> str:
    with Image.open(image_path) as img:
        img = ImageOps.exif_transpose(img)
        img = img.convert("RGB")
        img.thumbnail(max_size)

        buffer = BytesIO()
        img.save(buffer, format="JPEG", quality=jpeg_quality, optimize=True)
        return base64.b64encode(buffer.getvalue()).decode("utf-8")


def normalize_page_count(page_count):
    """Blank out page counts that mean 'we don't know'.

    Google Books returns pageCount 0 for most ebook editions, and storing that
    zero made a book look 0 pages long rather than unmeasured — which then read
    as "Short" downstream and left it out of every page-range filter.
    """
    try:
        p = int(float(page_count))
    except (TypeError, ValueError):
        return ""
    return p if p > 0 else ""


# The buckets the book selector's Length buttons advertise: X-Short <100,
# Short <200, Medium 200-400, Long 400-600, Epic 600+. Keep these in step with
# the labels in my-book-selector.html — the selector grades by page count when
# it has one, so a mismatch here only shows up as a tag that contradicts the
# button that found the book, which is worse than no tag at all.
LENGTH_CATEGORY_BOUNDS = [
    (100, "X-Short"),
    (200, "Short"),
    (400, "Medium"),
    (600, "Long"),
]
LENGTH_CATEGORY_TOP = "Epic"


def page_count_to_length_category(page_count) -> str:
    p = normalize_page_count(page_count)
    if p == "":
        return ""  # no page count, no category — never guess "Short"
    for limit, name in LENGTH_CATEGORY_BOUNDS:
        if p < limit:
            return name
    return LENGTH_CATEGORY_TOP


def metadata_enriched_yes(value) -> bool:
    return clean_text(value).lower() == "yes"


def enrichment_fill_pct(row) -> float:
    """Return the fraction of ENRICHMENT_SCORED_FIELDS that are non-empty (0.0–1.0)."""
    if not ENRICHMENT_SCORED_FIELDS:
        return 0.0
    filled = 0
    for field in ENRICHMENT_SCORED_FIELDS:
        val = clean_text(row.get(field, ""))
        # PageCount=0 counts as missing
        if field == "PageCount":
            try:
                if int(float(val)) > 0:
                    filled += 1
                continue
            except Exception:
                pass
        if val:
            filled += 1
    return filled / len(ENRICHMENT_SCORED_FIELDS)


def enrichment_last_date(row) -> "datetime.date | None":
    """Parse the Last Enriched cell; return a date or None if blank/invalid."""
    import datetime as _dt
    raw = clean_text(row.get("Last Enriched", ""))
    if not raw:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%Y/%m/%d"):
        try:
            return _dt.datetime.strptime(raw, fmt).date()
        except ValueError:
            pass
    return None


def today_str() -> str:
    """Return today's date as YYYY-MM-DD for the Last Enriched column."""
    import datetime as _dt
    return _dt.date.today().isoformat()


def is_enriched_enough(row) -> bool:
    """
    Skip re-enrichment if EITHER condition is true:

    1. Last Enriched date is set AND was within ENRICHMENT_MIN_AGE_DAYS days.
    2. Fill percentage across ENRICHMENT_SCORED_FIELDS >= ENRICHMENT_SKIP_THRESHOLD.

    The old hard-coded check (identifier + genre + tropes) is still honoured
    as a fallback so existing callers in amazon_owned_books.py keep working.
    """
    import datetime as _dt

    # Date-based skip
    if ENRICHMENT_MIN_AGE_DAYS > 0:
        last = enrichment_last_date(row)
        if last is not None:
            age_days = (_dt.date.today() - last).days
            if age_days < ENRICHMENT_MIN_AGE_DAYS:
                return True

    # Percentage-based skip
    if enrichment_fill_pct(row) >= ENRICHMENT_SKIP_THRESHOLD:
        return True

    # Legacy fallback (keeps amazon_owned_books.py fast on well-filled rows)
    has_identifier = bool(clean_text(row.get("ISBN_13")) or clean_text(row.get("ASIN")))
    has_genre = bool(clean_text(row.get("Genre")))
    has_tropes = bool(clean_text(row.get("Tropes")))
    return has_identifier and has_genre and has_tropes


def append_progress(rows: list[dict]) -> None:
    """Append rows to the progress CSV, migrating the file if its columns changed.

    A plain append assumes the new rows' columns match the file's existing
    header.  When a column gets added (e.g. Spice Tags), that silently writes
    rows with more fields than the header — which pandas' C parser can't read
    back at all, and its skip-bad-lines recovery mode drops wholesale.  Rewrite
    the existing rows onto the union of columns first so the header always
    matches what's actually in every row.
    """
    if not rows:
        return
    df = pd.DataFrame(rows)

    if PROGRESS_CSV.exists():
        existing_header = pd.read_csv(PROGRESS_CSV, nrows=0).columns.tolist()
        if list(df.columns) != existing_header:
            union_columns = existing_header + [c for c in df.columns if c not in existing_header]
            existing = pd.read_csv(PROGRESS_CSV, dtype=str, keep_default_na=False)
            existing.reindex(columns=union_columns, fill_value="").to_csv(PROGRESS_CSV, index=False)
            df = df.reindex(columns=union_columns, fill_value="")

    write_header = not PROGRESS_CSV.exists()
    df.to_csv(PROGRESS_CSV, mode="a", index=False, header=write_header)


def get_completed_duplicate_keys() -> set[str]:
    if not OUTPUT_XLSX.exists():
        return set()
    try:
        df = pd.read_excel(OUTPUT_XLSX, sheet_name="All Books")
    except Exception:
        return set()

    if "DuplicateKey" not in df.columns or "StoryGraph Completed" not in df.columns:
        return set()

    df["DuplicateKey"] = df["DuplicateKey"].apply(clean_text)
    df["StoryGraph Completed"] = df["StoryGraph Completed"].apply(clean_text)

    return set(
        df[
            (df["DuplicateKey"] != "") &
            (df["StoryGraph Completed"].str.lower() == "yes")
        ]["DuplicateKey"].tolist()
    )


def append_error(image_name: str, message: str) -> None:
    df = pd.DataFrame([{"Image": image_name, "Error": message}])
    write_header = not ERROR_LOG.exists()
    df.to_csv(ERROR_LOG, mode="a", index=False, header=write_header)


def append_sync_log(rows: list[dict]) -> None:
    if not rows:
        return
    df = pd.DataFrame(rows)
    write_header = not SYNC_LOG.exists()
    df.to_csv(SYNC_LOG, mode="a", index=False, header=write_header)

# =========================
# IMAGE EXTRACTION
# =========================
class TransientAPIError(Exception):
    """An API failure worth retrying on a later run (rate limit, timeout, 5xx)."""


def _retry_hint_seconds(message: str) -> float:
    """Pull the 'Please try again in 229ms' hint out of an API error message."""
    match = re.search(r"try again in\s*([\d.]+)\s*(ms|s)\b", message, re.IGNORECASE)
    if not match:
        return 0.0
    value = float(match.group(1))
    return value / 1000.0 if match.group(2).lower() == "ms" else value


def _is_retryable(exc: Exception) -> bool:
    """True for rate limits, timeouts and 5xx — anything that may succeed later."""
    if getattr(exc, "status_code", None) in (429, 500, 502, 503, 504):
        return True
    if type(exc).__name__ in (
        "RateLimitError", "APITimeoutError", "APIConnectionError",
        "InternalServerError", "APIStatusError",
    ):
        return True
    text = str(exc).lower()
    return "rate limit" in text or "rate_limit_exceeded" in text or "error code: 429" in text


def call_with_retry(func, what: str):
    """Run func(), backing off on transient API errors.

    The 'try again in 229ms' hint assumes you are the only caller; with several
    worker threads the token-per-minute window needs longer to drain, so the
    wait is at least RETRY_BASE_SECONDS and doubles each attempt.  Jitter keeps
    the workers from retrying in lockstep.
    """
    delay = RETRY_BASE_SECONDS
    for attempt in range(1, RETRY_MAX_ATTEMPTS + 1):
        try:
            return func()
        except Exception as exc:
            if not _is_retryable(exc):
                raise
            if attempt == RETRY_MAX_ATTEMPTS:
                raise TransientAPIError(
                    f"{type(exc).__name__} after {attempt} attempts: {exc}"
                ) from exc
            wait = max(_retry_hint_seconds(str(exc)), delay) + random.uniform(0, 1.5)
            print(
                f"[RETRY] {what}: rate limited — waiting {wait:.1f}s "
                f"(attempt {attempt}/{RETRY_MAX_ATTEMPTS})",
                flush=True,
            )
            time.sleep(wait)
            delay = min(delay * 2, RETRY_MAX_SLEEP)


def extract_books_from_image(image_path: Path) -> list[dict]:
    b64 = preprocess_image_to_base64(image_path)

    schema = {
        "type": "object",
        "properties": {
            "books": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "title": {"type": "string"},
                        "author": {"type": "string"},
                        "confidence": {"type": "number"}
                    },
                    "required": ["title", "author", "confidence"],
                    "additionalProperties": False
                }
            }
        },
        "required": ["books"],
        "additionalProperties": False
    }

    prompt = """
Extract every visible book from this screenshot.

Rules:
- Return every clearly visible book.
- A single image may contain multiple books.
- Ignore UI text such as prices, ratings, buttons, badges, tabs, ads, and navigation text.
- If the author is not visible, use an empty string.
- confidence must be from 0.0 to 1.0.
- If no books are present, return an empty list.
- Do not guess wildly. Mark uncertain items with lower confidence.
"""

    response = call_with_retry(
        lambda: client.responses.create(
            model=MODEL,
            input=[
                {
                    "role": "user",
                    "content": [
                        {"type": "input_text", "text": prompt},
                        {"type": "input_image", "image_url": f"data:image/jpeg;base64,{b64}"}
                    ],
                }
            ],
            text={
                "format": {
                    "type": "json_schema",
                    "name": "book_extraction",
                    "schema": schema,
                    "strict": True
                }
            },
        ),
        what=image_path.name,
    )

    parsed = json.loads(response.output_text)
    return parsed.get("books", [])

# =========================
# FILE PROCESSING
# =========================
def process_one_file(image_path: Path) -> tuple[str, list[dict], str | None, bool]:
    """Returns (filename, rows, error_message, retry_later).

    retry_later marks a failure the image should be kept in the incoming folder
    for — a rate limit or outage, not a problem with the image itself.
    """
    filename = image_path.name

    try:
        books = extract_books_from_image(image_path)

        if not books:
            return filename, [], "No books found", False

        rows = []
        for book in books:
            title = clean_text(book.get("title"))
            author = clean_text(book.get("author"))
            confidence = float(book.get("confidence", 0.5))

            if not title:
                continue

            rows.append({
                "Image": filename,
                "Title": title,
                "Author": author,
                "Confidence": round(confidence, 3),
                "Needs Review": needs_review(title, author, confidence),
                "ISBN_10": "",
                "ISBN_13": "",
                "ASIN": "",
                "Lookup Source": "",
                "Description": "",
                "Genre": "",
                "PageCount": "",
                "LengthCategory": "",
                "AgeRange": "",
                "Tropes": "",
                "StoryGraph Status": "",
                "StoryGraph Matched Query": "",
                "StoryGraph Notes": "",
                "StoryGraph Completed": "",
                "Triggers": "",
                "Spice Tags": "",
                "Metadata Enriched": "",
                "DuplicateKey": build_duplicate_key(title, author),
            })

        if not rows:
            return filename, [], "No valid rows returned", False

        return filename, rows, None, False

    except TransientAPIError as e:
        # Rate limit or outage — keep the image so a later run can retry it.
        return filename, [], str(e), True
    except Exception as e:
        return filename, [], str(e), _is_retryable(e)


def move_safe(src: Path, dest_folder: Path) -> None:
    dest = dest_folder / src.name
    if dest.exists():
        stem = dest.stem
        suffix = dest.suffix
        counter = 1
        while True:
            candidate = dest_folder / f"{stem}_{counter}{suffix}"
            if not candidate.exists():
                dest = candidate
                break
            counter += 1
    shutil.move(str(src), str(dest))


def get_incoming_files() -> list[Path]:
    files = []
    for p in INCOMING_FOLDER.iterdir():
        if p.is_file() and p.suffix.lower() in SUPPORTED_EXTENSIONS:
            files.append(p)
    return sorted(files)

# =========================
# SYNC
# =========================
def get_existing_book_keys(root: Path) -> set[str]:
    keys = set()

    for path in root.rglob("*"):
        if not is_supported_file(path):
            continue

        if COMPARE_BY_FILENAME_ONLY:
            key = path.name.lower()
        else:
            try:
                key = str(path.relative_to(root)).lower()
            except ValueError:
                key = path.name.lower()

        keys.add(key)

    return keys


def sync_from_books_2() -> tuple[list[dict], list[dict], list[dict]]:
    copied = []
    skipped_existing = []
    failed = []

    if not BOOKS_2_ROOT.exists():
        print(f"Books 2.0 source folder not found — skipping sync step: {BOOKS_2_ROOT}")
        return copied, skipped_existing, failed

    existing_keys = get_existing_book_keys(BASE_FOLDER)

    for src in BOOKS_2_ROOT.rglob("*"):
        if not is_supported_file(src):
            continue

        if COMPARE_BY_FILENAME_ONLY:
            src_key = src.name.lower()
        else:
            try:
                src_key = str(src.relative_to(BOOKS_2_ROOT)).lower()
            except ValueError:
                src_key = src.name.lower()

        if src_key in existing_keys:
            skipped_existing.append({
                "Source": str(src),
                "Destination": "",
                "Status": "Already existed"
            })
            continue

        dest = BASE_FOLDER / src.name

        if dest.exists():
            stem = dest.stem
            suffix = dest.suffix
            counter = 1
            while True:
                candidate = BASE_FOLDER / f"{stem}_{counter}{suffix}"
                if not candidate.exists():
                    dest = candidate
                    break
                counter += 1

        try:
            shutil.copy2(src, dest)
            copied.append({
                "Source": str(src),
                "Destination": str(dest),
                "Status": "Copied"
            })
            existing_keys.add(dest.name.lower())
            print(f"Copied from Books 2.0: {src.name}")
        except Exception as e:
            failed.append({
                "Source": str(src),
                "Destination": str(dest),
                "Status": f"Copy failed: {e}"
            })
            print(f"Failed to copy {src}: {e}")

    append_sync_log(copied + skipped_existing + failed)
    return copied, skipped_existing, failed

# =========================
# LOOKUPS
# =========================
def extract_isbns_from_identifiers(identifiers: list[dict]) -> tuple[str, str]:
    isbn_10 = ""
    isbn_13 = ""

    for item in identifiers or []:
        id_type = clean_text(item.get("type")).upper()
        id_value = clean_text(item.get("identifier"))

        if id_type == "ISBN_10" and not isbn_10:
            isbn_10 = id_value
        elif id_type == "ISBN_13" and not isbn_13:
            isbn_13 = id_value

    return isbn_10, isbn_13


def _match_key(value) -> str:
    """Letters and digits only, unaccented and lower case, for comparing names."""
    text = html_module.unescape(clean_text(value))
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", text.lower())


def core_title(title) -> str:
    """The title without its subtitle or (Series Book N) suffix.

    Amazon titles carry a sales pitch — "A Brutal Captor: A dark romance
    (Ruthless Reign Book 1)" — that no catalogue lists a book under, so
    searching for the whole string finds nothing.
    """
    full = html_module.unescape(clean_text(title))
    core = re.sub(r"\s*[(\[].*", "", full).split(":")[0].strip()
    return core if _match_key(core) else full


def _author_parts(author) -> list[tuple[str, str]]:
    """(first initial, surname) for each person named; initial may be blank."""
    people = []
    for person in re.split(r"[,;&]|\band\b", html_module.unescape(clean_text(author))):
        names = [k for k in (_match_key(p) for p in re.split(r"[.\s]+", person)) if k]
        if names:
            people.append((names[0][0] if len(names) > 1 else "", names[-1]))
    return people


def first_author(author) -> str:
    """The first person named, which is as much as a search query can use."""
    return re.split(r"[,;&]|\band\b", html_module.unescape(clean_text(author)))[0].strip()


def authors_match(candidate_authors, target_author: str) -> bool:
    """True when the two name at least one person in common.

    Surname and first initial, so "J.R. Ward" matches "J. R. Ward".  A candidate
    with no author at all never matches a row that has one.
    """
    if is_vague_author(target_author):
        return True
    if not isinstance(candidate_authors, list):
        candidate_authors = [candidate_authors]
    candidates = [p for a in candidate_authors for p in _author_parts(a)]
    if any(
        cs == ts and (not ci or not ti or ci == ti)
        for ci, cs in candidates
        for ti, ts in _author_parts(target_author)
    ):
        return True
    return _named_in_full(candidate_authors, target_author)


def _name_words(name) -> list[str]:
    return [k for k in (_match_key(p) for p in re.split(r"[.\s]+", name)) if k]


def _named_in_full(candidate_authors, target_author) -> bool:
    """True when a candidate's whole name appears, word for word, in the row's author.

    Rows sometimes run co-authors together with no comma — "Angel Lawson
    Samantha Rue" — which reads as one person with the surname Rue, so the
    surname check refuses "Angel Lawson".  A full name of two or more words
    found as consecutive words inside the row's author is the same person.
    """
    target = _name_words(html_module.unescape(clean_text(target_author)))
    for author in candidate_authors:
        for person in re.split(r"[,;&]|\band\b", html_module.unescape(clean_text(author))):
            words = _name_words(person)
            if len(words) < 2 or len(words[-1]) < 2:
                continue
            n = len(words)
            if any(target[i:i + n] == words for i in range(len(target) - n + 1)):
                return True
    return False


_VOLUME = re.compile(r"\b(?:book|vol(?:ume)?|part|#)\.?\s*#?(\d+|one|two|three|four|five|six)\b",
                     re.IGNORECASE)
_WORD_NUMBERS = {"one": "1", "two": "2", "three": "3", "four": "4", "five": "5", "six": "6"}
_COLLECTION = re.compile(
    r"box(?:ed)?[ -]?set|omnibus|\bcollection\b|\bbundle\b|complete series|books \d+ ?[-–]",
    re.IGNORECASE)


def _volume_number(title) -> str:
    m = _VOLUME.search(clean_text(title))
    return _WORD_NUMBERS.get(m.group(1).lower(), m.group(1)) if m else ""


# A subtitle like "A Steamy Grumpy Sunshine Romance" is a sales pitch that differs
# between stores, so it says nothing about which book this is.
_PITCH = re.compile(r"romance|novel|story|myster|thriller|fantasy|suspense|erotic|rom-?com|sci-?fi",
                    re.IGNORECASE)


def _subtitle_words(title) -> set[str]:
    full = re.sub(r"\s*[(\[].*", "", html_module.unescape(clean_text(title)))
    subtitle = full.split(":", 1)[1] if ":" in full else ""
    if _PITCH.search(subtitle):
        return set()
    # Three letters, not four: in "Down & Dirty: Zak" against "Down & Dirty: Jag"
    # the names are the only difference.
    return set(re.findall(r"[a-z]{3,}", subtitle.lower())) - _SUBTITLE_FILLER


_SUBTITLE_FILLER = set("the and for her his its our you are but not with".split())


# "Academy of Protectors is the first book in The Protector Guild series": the
# blurb names its own book and the series it belongs to.
_SERIES_ENTRY = re.compile(
    r"([A-Z0-9][^.!?\n]{1,80}?)\s+is\s+(?:the\s+)?(?:[a-z]+\s+){0,2}?"
    r"(?:first|second|third|fourth|fifth|sixth|seventh|eighth|ninth|tenth|final|last|"
    r"\d+(?:st|nd|rd|th))\s+(?:[a-z]+\s+){0,2}?(?:in|of)\s+(?:the\s+)?"
    r"([^.!?\n]{2,80}?)\s+(?:series|trilogy|duet|duology|saga)\b")


def _names_series_entry(text, title) -> bool:
    """True when a blurb says it is another book of a series named like this row,
    as the page for "Academy of Protectors" did under "The Protector Guild"."""
    own = _match_key(core_title(title))
    if not own:
        return False
    for m in _SERIES_ENTRY.finditer(html_module.unescape(clean_text(text))):
        book, series = m.group(1), m.group(2)
        # "This is the first book in..." names no book, so it says nothing.
        if _match_key(book) in ("this", "it", "thisbook", "thisnovel", "thisstory"):
            continue
        if _match_key(core_title(series)) == own and own not in _match_key(book):
            return True
    return False


def names_other_book(text, title) -> bool:
    """True when a blurb names another book of the same series as this one.

    A store can list book 2's blurb under book 1, and it says so itself: "Down &
    Dirty: Jag is the second book in the Dirty Angels MC series" on the page for
    "Down & Dirty: Zak". Only a short subtitle (a name, or a few words) is
    checked: that is what tells such books apart. A long one ("How Not to Die:
    Discover the Foods...") is a pitch, and the blurb may name the book with
    another ("How Not To Die: Revised and Updated").
    """
    if _names_series_entry(text, title):
        return True
    own = _subtitle_words(title)
    main = core_title(title)
    full = re.sub(r"\s*[(\[].*", "", html_module.unescape(clean_text(title)))
    subtitle = full.split(":", 1)[1] if ":" in full else ""
    if (not own or not main or len(subtitle.split()) > 3
            or _COLLECTION.search(clean_text(title))):
        return False
    words = [re.escape(w) for w in re.findall(r"[A-Za-z0-9']+", main) if w.lower() != "and"]
    if not words:
        return False
    sep = r"(?:[\s&,.'-]|\band\b)*"
    pattern = sep.join(words) + r"\s*:\s*([A-Za-z][A-Za-z']*(?: [A-Za-z']+){0,2})"
    for m in re.finditer(pattern, html_module.unescape(clean_text(text)), re.IGNORECASE):
        if not (set(re.findall(r"[a-z]{3,}", m.group(1).lower())) & own):
            return True
    return False


def _title_key(title) -> str:
    # Stores and readers write "&" and "and" interchangeably ("A Touch of Gold &
    # Madness" is "A Touch of Gold and Madness" on Amazon), so they compare equal.
    # Only titles: in an author field "&" separates two people.
    return _match_key(re.sub(r"\s*&\s*", " and ", core_title(title)))


def title_match(candidate_title: str, target_title: str) -> bool:
    """True when both are the same book, going by the title before any subtitle.

    Equality, not containment: "Alien" is inside "Alien Claimed" and is a
    different book.  Also refuses a different volume number, a box set standing
    in for one of its books, and "Series: A" against "Series: B".
    """
    c, t = _title_key(candidate_title), _title_key(target_title)
    if not c or c != t:
        return False
    if bool(_COLLECTION.search(clean_text(candidate_title))) != bool(
            _COLLECTION.search(clean_text(target_title))):
        return False
    cv, tv = _volume_number(candidate_title), _volume_number(target_title)
    if cv and tv and cv != tv:
        return False
    cw, tw = _subtitle_words(candidate_title), _subtitle_words(target_title)
    return not (cw and tw) or bool(cw & tw)


def near_title_match(candidate_title: str, target_title: str) -> bool:
    """title_match, forgiving one slip in the row's title.

    The sheet's titles carry a stray "Series", a typo ("Indicated" for
    "Indicted"), or a store's censoring ("F***ing" shown as "Pucking"), and none
    of those make the page another book.  Only for use alongside an author that
    matches: a near-identical title alone could be a sibling book.  Digits
    must agree so "Hearts 2" is never "Hearts 3", and the box-set and volume
    guards of title_match still apply.
    """
    if title_match(candidate_title, target_title):
        return True

    def key(t):
        t = re.sub(r"\s+series\s*$", "", core_title(t), flags=re.IGNORECASE)
        t = re.sub(r"^(?:the|a|an)\s+", "", t.strip(), flags=re.IGNORECASE)
        return _match_key(re.sub(r"\s*&\s*", " and ", t))

    c, t = key(candidate_title), key(target_title)
    if not c or not t:
        return False
    if bool(_COLLECTION.search(clean_text(candidate_title))) != bool(
            _COLLECTION.search(clean_text(target_title))):
        return False
    cv, tv = _volume_number(candidate_title), _volume_number(target_title)
    if cv and tv and cv != tv:
        return False
    if re.findall(r"\d+", c) != re.findall(r"\d+", t):
        return False
    cw, tw = _subtitle_words(candidate_title), _subtitle_words(target_title)
    if cw and tw and not cw & tw:
        return False
    if c == t:
        return True
    return min(len(c), len(t)) >= 8 and difflib.SequenceMatcher(None, c, t).ratio() >= 0.92


# Common short words, for telling an English blurb from a foreign edition's.
# Apple and Google list translations under the original title and author, so
# a German or Dutch blurb passes every title and author check.
_ENGLISH_WORDS = set(
    "the and of to a in is you i her his she he my for with that it but was "
    "on be as are they me him have this not at from by what when who will "
    "their one all your can has into an we them".split())
# Only words that are not also English, so a name or a loanword cannot tip it.
_FOREIGN_WORDS = set(
    "der die das und ist nicht ich sie er ein eine mit auf sich den dem "
    "het een van ik je zijn niet maar dat wat voor "
    "il che di non della per una sono gli lei lui nel con "
    "le les et est une des dans pas qui sur pour elle "
    "el los las que y por para su lo del se "
    "och att \u00e4r som p\u00e5 inte jag "
    "yang dan untuk dengan itu ini tidak dia aku".split())


def looks_english(text) -> bool:
    """False for a blurb that is plainly in another language.

    Leans towards yes: a short English line ("A medium-burn romantic suspense
    set in small-town USA.") has few common words, so a blurb is refused only
    when foreign words outnumber English ones, or when a long one has hardly
    any English at all.
    """
    words = re.findall(r"[a-z\u00e0-\u00ff']+", clean_text(text).lower()[:800])
    en = sum(w in _ENGLISH_WORDS for w in words)
    fx = sum(w in _FOREIGN_WORDS for w in words)
    if fx >= 2 and en < 2 * fx:
        return False
    return not (len(words) >= 25 and en < 3)


# Shorter than this is an edition note, a series line or a tagline ("The Bookish
# Box Exclusive Luxe Edition", "This is Book 1 of the King's Ranch MFM Series."),
# not a blurb. Turning it down lets the next source supply the real one. A
# genuine one-line summary ("A ranch owner clashes with his new horse
# trainer...") is nearly always longer than this.
MIN_DESCRIPTION_CHARS = 100


def usable_description(text, title=None) -> bool:
    """True for a blurb worth keeping: in English, long enough to be one, and
    (given the title) not naming another book of the series."""
    n = len(" ".join(clean_text(text).split()))
    return (n > 0 and n >= MIN_DESCRIPTION_CHARS and looks_english(text)
            and not (title and names_other_book(text, title)))


# Google's quota is 1,000 requests a day. Once it answers 429, every later
# request in the run gets the same answer, and each one used to count towards
# the run's 25-failures-in-a-row stop, so a run with Apple, Hardcover and Open
# Library still working aborted instead. Now Google is left alone for an hour,
# then asked once more in case the day has turned over.
GOOGLE_QUOTA_RETRY_SECONDS = 3600
GOOGLE_QUOTA_OUT_AT = 0.0
GOOGLE_SKIPPED = "Google skipped - quota used up"


def google_quota_out() -> bool:
    return bool(GOOGLE_QUOTA_OUT_AT) and time.time() - GOOGLE_QUOTA_OUT_AT < GOOGLE_QUOTA_RETRY_SECONDS


def _empty_lookup() -> dict:
    return {
        "ISBN_10": "", "ISBN_13": "", "ASIN": "", "Lookup Source": "",
        "Description": "", "Genre": "", "PageCount": "", "LengthCategory": "", "AgeRange": ""
    }


def lookup_google_books(title: str, author: str) -> dict:
    """Look a book up on Google Books.

    "Lookup Error" separates *the lookup did not work* from *there is no such
    book*. Both used to come back as the same empty dict, which is how a day of
    quota-blocked runs looked exactly like a library full of books Google has
    never heard of — while every row got stamped as enriched on the way past.
    """
    try:
        q = f'intitle:"{core_title(title)}"'
        if not is_vague_author(author):
            q += f' inauthor:"{first_author(author)}"'
        params = {"q": q, "maxResults": 10, "printType": "books"}
        if GOOGLE_BOOKS_API_KEY:
            params["key"] = GOOGLE_BOOKS_API_KEY
        r = requests.get(
            "https://www.googleapis.com/books/v1/volumes",
            params=params,
            timeout=LOOKUP_TIMEOUT_SECONDS
        )
        if r.status_code == 429:
            # Which quota ran out is the difference between "wait until
            # tomorrow" and "you are sharing one with the entire internet".
            which = ("your Google Books API key's quota" if GOOGLE_BOOKS_API_KEY
                     else "the shared anonymous Google Books quota — set "
                          "books_py.google_api_key for your own")
            return {**_empty_lookup(),
                    "Lookup Error": f"Quota exceeded (HTTP 429): {which}"}
        if r.status_code in (400, 403):
            # A rejected key is not a missing book either, and it fails on every
            # row identically, so say so rather than returning a quiet blank.
            if GOOGLE_BOOKS_API_KEY:
                return {**_empty_lookup(),
                        "Lookup Error": f"Google Books rejected the API key (HTTP {r.status_code})"}
            return {**_empty_lookup(), "Lookup Error": f"Google Books HTTP {r.status_code}"}
        if r.status_code >= 500:
            return {**_empty_lookup(), "Lookup Error": f"Google Books HTTP {r.status_code}"}
        r.raise_for_status()
        data = r.json()

        # Only a result whose title and author both check out. There used to be a
        # fallback that took the first result with an ISBN, and it put other
        # books' blurbs and ISBNs on about half the rows it touched. Empty is
        # recoverable; wrong is not.
        matches = []
        for item in data.get("items", []):
            info = item.get("volumeInfo", {})
            full = ": ".join(x for x in (clean_text(info.get("title")),
                                         clean_text(info.get("subtitle"))) if x)
            if (clean_text(info.get("language")) in ("", "en")
                    and title_match(full, title)
                    and authors_match(info.get("authors", []), author)):
                matches.append(info)

        if matches:
            # Editions of the same book: the ebook often has the blurb and the
            # paperback the ISBN, so take each field from the first that has it.
            found = {**_empty_lookup(), "Lookup Source": "Google Books"}
            for info in matches:
                isbn_10, isbn_13 = extract_isbns_from_identifiers(info.get("industryIdentifiers", []))
                # The two ISBNs are kept together, so a row never pairs one
                # edition's ISBN-10 with another's ISBN-13.
                if (isbn_10 or isbn_13) and not (found["ISBN_10"] or found["ISBN_13"]):
                    found["ISBN_10"], found["ISBN_13"] = isbn_10, isbn_13
                page_count = normalize_page_count(info.get("pageCount", ""))
                values = {
                    "Description": clean_text(info.get("description")),
                    "Genre": normalize_csv_list(", ".join(
                        clean_text(x) for x in info.get("categories", []) or [])),
                    "PageCount": page_count,
                    "LengthCategory": page_count_to_length_category(page_count),
                    "AgeRange": "Adult" if clean_text(info.get("maturityRating")) == "MATURE" else "",
                }
                for key, value in values.items():
                    if clean_text(value) and not clean_text(found[key]):
                        found[key] = value
            return found
    except requests.RequestException as e:
        # A timeout or dropped connection says nothing about the book.
        return {**_empty_lookup(),
                "Lookup Error": f"Google Books unreachable: {type(e).__name__}"}
    except Exception:
        pass

    # Genuinely searched, genuinely nothing there.
    return _empty_lookup()


def lookup_open_library(title: str, author: str) -> dict:
    try:
        q = core_title(title)
        if not is_vague_author(author):
            q = f"{q} {first_author(author)}"
        r = requests.get(
            "https://openlibrary.org/search.json",
            params={"q": q, "limit": 5},
            timeout=LOOKUP_TIMEOUT_SECONDS
        )
        r.raise_for_status()
        data = r.json()

        for doc in data.get("docs", []):
            candidate_title = clean_text(doc.get("title"))
            candidate_authors = doc.get("author_name", [])
            if title_match(candidate_title, title) and authors_match(candidate_authors, author):
                isbn_list = doc.get("isbn", []) or []
                isbn_10 = ""
                isbn_13 = ""
                for isbn in isbn_list:
                    clean = re.sub(r"[^0-9Xx]", "", str(isbn))
                    if len(clean) == 10 and not isbn_10:
                        isbn_10 = clean.upper()
                    elif len(clean) == 13 and not isbn_13:
                        isbn_13 = clean
                subjects = doc.get("subject", []) or []
                page_count = normalize_page_count(doc.get("number_of_pages_median", ""))
                return {
                    "ISBN_10": isbn_10,
                    "ISBN_13": isbn_13,
                    "ASIN": "",
                    "Lookup Source": "Open Library",
                    "Description": "",
                    "Genre": normalize_csv_list(", ".join([clean_text(x) for x in subjects[:8]])),
                    "PageCount": page_count,
                    "LengthCategory": page_count_to_length_category(page_count),
                    "AgeRange": "",
                }
    except requests.RequestException as e:
        return {**_empty_lookup(),
                "Lookup Error": f"Open Library unreachable: {type(e).__name__}"}
    except Exception:
        pass

    return _empty_lookup()


def amazon_asin_candidates(title: str, author: str) -> list[str]:
    """ASINs of Amazon Kindle search results whose card title matches the book.

    Goes through the same browser route as product pages: a plain request to
    the search page is answered 503.  A card is kept only when the title it
    shows matches, so a page is opened for a likely match and never for an
    unrelated result.  The caller still checks the page itself, which also
    checks the author."""
    q = urllib.parse.urlencode({"k": f"{title} {author} kindle".strip(),
                                "i": "digital-text"})
    # Amazon sometimes answers 200 with a page that has no results in it, about
    # one search in three, so an empty page is asked again before it is believed.
    starts, html = [], ""
    for attempt in range(3):
        if attempt:
            time.sleep(3)
            note_amazon_page()
        try:
            status, html = _amazon_page_html(f"https://www.amazon.com/s?{q}")
        except Exception:
            return []
        if status != 200 or "/validateCaptcha" in html:
            return []
        starts = [(m.start(), m.group(1))
                  for m in re.finditer(r'data-asin="([A-Z0-9]{10})"', html)]
        if starts:
            break
    found = []
    for n, (pos, asin) in enumerate(starts):
        end = starts[n + 1][0] if n + 1 < len(starts) else pos + 6000
        card = html[pos:min(end, pos + 6000)]
        h2 = re.search(r"<h2[^>]*>(.*?)</h2>", card, re.S)
        card_title = _html_text(h2.group(1)) if h2 else ""
        if card_title and near_title_match(card_title, title) and asin not in found:
            found.append(asin)
    return found


def correct_amazon_asin(title: str, author: str, bad_asin: str,
                        max_candidates: int = 2) -> dict:
    """Find the right Amazon page for a book whose stored ASIN is another book.

    Most ASINs in the sheet were the first hit of a title search, so some belong
    to a different book.  Opens up to max_candidates search hits and takes the
    first whose page matches the title and author, returning its ASIN and blurb.
    Returns {} when none does; a captcha comes back as {"Lookup Error": ...} so
    the caller can pause Amazon.  Each page opened counts against the window.
    """
    global AMAZON_PAUSED
    if not ENABLE_ASIN_LOOKUP or is_vague_author(author) or amazon_skip_reason():
        return {}
    note_amazon_page()
    tried = 0
    for cand in amazon_asin_candidates(title, author):
        if cand == clean_text(bad_asin):
            continue
        if tried >= max_candidates or amazon_skip_reason():
            break
        tried += 1
        time.sleep(AMAZON_DESCRIPTION_SLEEP_SECONDS)
        note_amazon_page()
        amz = lookup_amazon_description(cand, title, author)
        err = clean_text(amz.get("Lookup Error"))
        if "captcha" in err or err.startswith("Amazon blocked"):
            return {"Lookup Error": err}
        if clean_text(amz.get("Description")):
            return {"ASIN": cand, "Description": amz["Description"],
                    "Lookup Source": amz.get("Lookup Source", "")}
    return {}


def lookup_amazon_asin(title: str, author: str) -> dict:
    if not ENABLE_ASIN_LOOKUP:
        return {"ASIN": "", "Lookup Source": ""}

    try:
        headers = {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/122.0.0.0 Safari/537.36"
            ),
            "Accept-Language": "en-US,en;q=0.9",
        }

        q = f"{title} {author} kindle".strip()
        r = requests.get(
            "https://www.amazon.com/s",
            params={"k": q, "i": "digital-text"},
            headers=headers,
            timeout=LOOKUP_TIMEOUT_SECONDS
        )
        r.raise_for_status()
        html = r.text

        patterns = [
            r'data-asin="([A-Z0-9]{10})"',
            r'"/dp/([A-Z0-9]{10})"',
            r'/dp/([A-Z0-9]{10})',
            r'"asin":"([A-Z0-9]{10})"',
        ]

        found = []
        for pattern in patterns:
            matches = re.findall(pattern, html)
            for m in matches:
                if m and len(m) == 10 and m not in found:
                    found.append(m)

        for asin in found:
            if asin.upper().startswith("B"):
                return {"ASIN": asin.upper(), "Lookup Source": "Amazon search"}

        if found:
            return {"ASIN": found[0].upper(), "Lookup Source": "Amazon search"}
    except Exception:
        pass

    return {"ASIN": "", "Lookup Source": ""}


def lookup_apple_books(title: str, author: str) -> dict:
    """Fetch a book's blurb from Apple's public Search API. No key needed."""
    blank = {"Description": "", "Lookup Source": "", "Lookup Error": ""}
    if is_vague_author(author):
        return blank
    try:
        r = requests.get(
            "https://itunes.apple.com/search",
            params={"term": f"{core_title(title)} {first_author(author)}",
                    "media": "ebook", "country": "US", "limit": 10},
            timeout=LOOKUP_TIMEOUT_SECONDS,
        )
        if r.status_code != 200:
            return {**blank, "Lookup Error": f"Apple Books HTTP {r.status_code}"}
        for item in r.json().get("results", []):
            if not (title_match(item.get("trackName"), title)
                    and authors_match(item.get("artistName"), author)):
                continue
            text = re.sub(r"(?i)<br\s*/?>|</p>", "\n", clean_text(item.get("description")))
            text = html_module.unescape(re.sub(r"<[^>]+>", " ", text))
            text = re.sub(r"[ \t]+", " ", text)
            text = re.sub(r"\n\s*\n+", "\n", text).strip()
            if len(text) > AMAZON_DESCRIPTION_MAX_CHARS:
                text = text[:AMAZON_DESCRIPTION_MAX_CHARS].rsplit(" ", 1)[0] + "…"
            if usable_description(text, title):
                return {**blank, "Description": text, "Lookup Source": "Apple Books"}
    except requests.RequestException as e:
        return {**blank, "Lookup Error": f"Apple Books unreachable: {type(e).__name__}"}
    except Exception:
        pass
    return blank


# Set when Hardcover refuses the token, so a bad token costs one request and
# one message rather than an error on every row.
HARDCOVER_DISABLED = False

_HARDCOVER_SEARCH = """
query($q: String!) {
  search(query: $q, query_type: "Book", per_page: 5) { results }
}"""


def _hardcover_token_refused(why: str) -> None:
    global HARDCOVER_DISABLED
    HARDCOVER_DISABLED = True
    print(f"    [HARDCOVER] Token refused ({why}); skipping Hardcover "
          f"for the rest of this run", flush=True)


def lookup_hardcover(title: str, author: str) -> dict:
    """Fetch a book's blurb from Hardcover's search API.

    Searches title and first author together: the title alone returns the
    best-known book of that name, and the indie one is often not in the top
    five. A hit must pass the same title and author check as every source.
    """
    blank = {"Description": "", "Lookup Source": "", "Lookup Error": ""}
    if HARDCOVER_DISABLED or not HARDCOVER_API_TOKEN or is_vague_author(author):
        return blank
    token = HARDCOVER_API_TOKEN
    if not token.lower().startswith("bearer "):
        token = "Bearer " + token
    try:
        r = requests.post(
            "https://api.hardcover.app/v1/graphql",
            json={"query": _HARDCOVER_SEARCH,
                  "variables": {"q": f"{core_title(title)} {first_author(author)}"}},
            headers={"authorization": token, "content-type": "application/json",
                     "user-agent": "book-tools/1.0"},
            timeout=LOOKUP_TIMEOUT_SECONDS,
        )
        if r.status_code in (401, 403):
            _hardcover_token_refused(f"HTTP {r.status_code}")
            return blank
        if r.status_code != 200:
            return {**blank, "Lookup Error": f"Hardcover HTTP {r.status_code}"}
        data = r.json()
        if data.get("errors") and not data.get("data"):
            message = str(data["errors"][0].get("message", ""))
            if "token" in message.lower() or "jwt" in message.lower():
                _hardcover_token_refused(message[:80])
                return blank
            return {**blank, "Lookup Error": f"Hardcover error: {message[:80]}"}
        hits = (((data.get("data") or {}).get("search") or {})
                .get("results") or {}).get("hits") or []
        for hit in hits:
            doc = hit.get("document") or {}
            if not (title_match(doc.get("title"), title)
                    and authors_match(doc.get("author_names") or [], author)):
                continue
            text = html_module.unescape(clean_text(doc.get("description")))
            text = re.sub(r"[ \t]+", " ", text)
            text = re.sub(r"\n\s*\n+", "\n", text).strip()
            if len(text) > AMAZON_DESCRIPTION_MAX_CHARS:
                text = text[:AMAZON_DESCRIPTION_MAX_CHARS].rsplit(" ", 1)[0] + "…"
            if usable_description(text, title):
                return {**blank, "Description": text, "Lookup Source": "Hardcover"}
    except requests.RequestException as e:
        return {**blank, "Lookup Error": f"Hardcover unreachable: {type(e).__name__}"}
    except Exception:
        pass
    return blank


# Set once Amazon answers with a captcha. Every later request would get the same
# page and prolong the block, so the rest of the run leaves Amazon alone.
AMAZON_PAUSED = False

# Amazon can also block without a captcha: it answers 200 with a page that has
# no product on it. One such page could be a fluke; this many in a row is a
# block, and it is treated like a captcha.
AMAZON_BLOCKED_PAGE_LIMIT = 3
_AMAZON_BLOCKED_STREAK = 0

# Set by the caller. AMAZON_DISABLED keeps Amazon out of the whole run.
#
# Amazon blocks on how many pages are asked for in a stretch, and lets up after
# a rest: on Nov 26 a captcha at 9:47 was followed, after two hours off, by
# about 150 more pages. So pages come in windows: AMAZON_WINDOW_PAGES pages
# (None = no limit), then AMAZON_REST_SECONDS with Amazon left alone. A block
# rests it for AMAZON_BLOCK_REST_SECONDS. The caller carries AMAZON_WINDOW_USED
# and AMAZON_REST_UNTIL (epoch seconds) from one run to the next.
AMAZON_DISABLED = False
AMAZON_WINDOW_PAGES = None
AMAZON_REST_SECONDS = 0
AMAZON_BLOCK_REST_SECONDS = 0
AMAZON_WINDOW_USED = 0
AMAZON_REST_UNTIL = 0.0
AMAZON_LAST_PAGE = 0.0     # when the last page was opened, epoch seconds
AMAZON_PAGES_USED = 0      # this run only, for the log


def _amazon_resting_reason() -> str:
    return ("Amazon skipped - resting until "
            + time.strftime("%H:%M", time.localtime(AMAZON_REST_UNTIL)))


def amazon_skip_reason() -> str:
    """Why Amazon must not be asked right now, or "" if it may be.

    Every reason starts "Amazon skipped", which callers read as "this says
    nothing about the book": the row is neither counted as tried nor as an
    error streak.
    """
    global AMAZON_REST_UNTIL, AMAZON_WINDOW_USED
    if AMAZON_DISABLED:
        return "Amazon skipped - turned off for this run"
    if AMAZON_PAUSED:
        return "Amazon skipped - it blocked requests earlier in this run"
    if AMAZON_WINDOW_PAGES == 0:
        return "Amazon skipped - page limit is 0"
    now = time.time()
    if AMAZON_REST_UNTIL:
        if now < AMAZON_REST_UNTIL:
            return _amazon_resting_reason()
        AMAZON_REST_UNTIL, AMAZON_WINDOW_USED = 0.0, 0
    elif (AMAZON_WINDOW_USED and AMAZON_REST_SECONDS > 0 and AMAZON_LAST_PAGE
          and now - AMAZON_LAST_PAGE >= AMAZON_REST_SECONDS):
        # Left alone that long already, which is as good as a rest.
        AMAZON_WINDOW_USED = 0
    if AMAZON_WINDOW_PAGES is not None and AMAZON_WINDOW_USED >= AMAZON_WINDOW_PAGES:
        if AMAZON_REST_SECONDS <= 0:
            return "Amazon skipped - page limit reached"
        # The rest runs from the last page opened, not from whenever Amazon is
        # next asked: a run that fills the window may not ask again for hours.
        AMAZON_REST_UNTIL = (AMAZON_LAST_PAGE or now) + AMAZON_REST_SECONDS
        print(f"    [AMAZON] {AMAZON_WINDOW_USED} pages opened; resting Amazon "
              f"until {time.strftime('%H:%M', time.localtime(AMAZON_REST_UNTIL))}",
              flush=True)
        return _amazon_resting_reason()
    return ""


def note_amazon_page() -> None:
    global AMAZON_PAGES_USED, AMAZON_WINDOW_USED, AMAZON_LAST_PAGE
    AMAZON_PAGES_USED += 1
    AMAZON_WINDOW_USED += 1
    AMAZON_LAST_PAGE = time.time()


# Amazon blurbs run long, and the point is to give the model something to read,
# not to reproduce a sales page in a spreadsheet cell.
AMAZON_DESCRIPTION_MAX_CHARS = 2000

# Product pages are read in a headless browser, signed out, with nothing kept
# between runs. Plain requests drew a captcha partway through a batch; the
# browser read 99 pages in a row without one. It is the same site with the same
# limits, so the sleep and the stop-at-first-captcha rule stay as they were.
_AMAZON_BROWSER = None   # (playwright, browser, page), started on first use
_AMAZON_BROWSER_FAILED = False


def close_amazon_browser() -> None:
    global _AMAZON_BROWSER
    if _AMAZON_BROWSER:
        pw, browser, _page = _AMAZON_BROWSER
        _AMAZON_BROWSER = None
        for close in (browser.close, pw.stop):
            try:
                close()
            except Exception:
                pass


def _amazon_page_html(url: str) -> tuple[int, str]:
    """(HTTP status, page HTML) for an Amazon page.

    Uses the browser when one can be started. Inside another Playwright session
    (amazon_owned_books.py has one open) a second cannot start, so that falls
    back to a plain request, as before.
    """
    global _AMAZON_BROWSER, _AMAZON_BROWSER_FAILED
    if _AMAZON_BROWSER is None and not _AMAZON_BROWSER_FAILED:
        try:
            import atexit
            from playwright.sync_api import sync_playwright
            pw = sync_playwright().start()
            try:
                browser = pw.chromium.launch(headless=True)
                page = browser.new_context(locale="en-US").new_page()
            except Exception:
                pw.stop()
                raise
            _AMAZON_BROWSER = (pw, browser, page)
            atexit.register(close_amazon_browser)
        except Exception as e:
            _AMAZON_BROWSER_FAILED = True
            print(f"    [AMAZON] Browser unavailable ({type(e).__name__}); "
                  f"using plain requests", flush=True)
    if _AMAZON_BROWSER:
        response = _AMAZON_BROWSER[2].goto(url, timeout=LOOKUP_TIMEOUT_SECONDS * 1000,
                                           wait_until="domcontentloaded")
        return (response.status if response else 0), _AMAZON_BROWSER[2].content()
    r = requests.get(url, headers={
        "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                       "AppleWebKit/537.36 (KHTML, like Gecko) "
                       "Chrome/124.0 Safari/537.36"),
        "Accept-Language": "en-US,en;q=0.9",
    }, timeout=LOOKUP_TIMEOUT_SECONDS)
    return r.status_code, r.text


def _html_text(fragment: str) -> str:
    return re.sub(r"\s+", " ", html_module.unescape(re.sub(r"<[^>]+>", " ", fragment))).strip()


def amazon_title_and_authors(page: str) -> tuple[str, list[str]]:
    """The title and author names shown on an Amazon product page."""
    m = re.search(r'id="productTitle"[^>]*>(.*?)</span>', page, re.S)
    title = _html_text(m.group(1)) if m else ""
    start = page.find('id="bylineInfo"')
    byline = page[start:start + 8000] if start != -1 else ""
    authors = []
    for a in re.findall(r'class="author[^"]*".*?<a[^>]*>(.*?)</a>', byline, re.S):
        name = _html_text(a)
        if name and name not in authors:
            authors.append(name)
    return title, authors


def lookup_amazon_description(asin: str, title: str = "", author: str = "") -> dict:
    """Fetch a book's blurb from its Amazon product page.

    Google Books answers for about 15% of this library — the traditionally
    published end of it — while every row already carries an ASIN and Amazon has
    a blurb for all of them. For indie romance this is the only description
    source that actually responds, and a description is what the content
    enrichment reads; without one it is guessing from a title.

    Most ASINs here were the first hit of a title search, and some belong to
    another book in the series or a box set. Given a title, the page has to
    match it and the author, or nothing is taken.
    """
    if not clean_text(asin):
        return {"Description": "", "Lookup Source": "", "Lookup Error": ""}

    url = f"https://www.amazon.com/dp/{clean_text(asin)}"
    try:
        status, page = _amazon_page_html(url)

        # A dead ASIN is a fact about the book, not a failure of the lookup.
        if status == 404:
            return {"Description": "", "Lookup Source": "", "Lookup Error": ""}

        if ("Enter the characters you see below" in page
                # Amazon has served this form at both /errors/ and /errors_page/,
                # so match the endpoint and not the directory it sits in.
                or "/validateCaptcha" in page):
            # Being asked for a captcha means every row after this one will be
            # asked too, so it is reported rather than swallowed as "no blurb".
            return {"Description": "", "Lookup Source": "",
                    "Lookup Error": "Amazon served a captcha - slow down or pause"}
        if status != 200:
            return {"Description": "", "Lookup Source": "",
                    "Lookup Error": f"Amazon HTTP {status} for {asin}"}

        page_title, page_authors = amazon_title_and_authors(page)
        if not page_title:
            # A live ASIN always shows a title. A page without one is Amazon
            # holding the product back, not a book with no blurb.
            return {"Description": "", "Lookup Source": "",
                    "Lookup Error": f"Amazon blocked: page for {asin} has no product on it"}

        if clean_text(title):
            if not (near_title_match(page_title, title)
                    and authors_match(page_authors, author)):
                return {"Description": "", "Lookup Source": "",
                        "Lookup Error": f"Amazon page for {asin} is a different book: "
                                        f"{page_title[:60]}"}

        marker = re.search(r'id="bookDescription_feature_div"', page)
        if not marker:
            return {"Description": "", "Lookup Source": "", "Lookup Error": ""}

        # The match lands inside the opening tag, so step past its closing '>'
        # before reading anything, or the tag's own attributes come with it.
        tail = page[marker.end():]
        gt = tail.find(">")
        if gt == -1:
            return {"Description": "", "Lookup Source": "", "Lookup Error": ""}

        body = tail[gt + 1:]
        stop = re.search(r'<div id="|<hr|id="detailBullets|id="productDescription', body)
        body = body[:stop.start()] if stop else body[:20000]

        body = re.sub(r"(?is)<(script|style|noscript).*?</\1>", " ", body)
        body = re.sub(r"(?i)<br\s*/?>|</p>", "\n", body)
        body = re.sub(r"<[^>]+>", " ", body)

        text = html_module.unescape(body)
        text = re.sub(r"[ \t]+", " ", text)
        text = re.sub(r"\n\s*\n+", "\n", text).strip()
        text = re.sub(r"(?i)\bread (more|less)\s*$", "", text).strip()

        if len(text) > AMAZON_DESCRIPTION_MAX_CHARS:
            text = text[:AMAZON_DESCRIPTION_MAX_CHARS].rsplit(" ", 1)[0] + "…"

        if not text:
            return {"Description": "", "Lookup Source": "", "Lookup Error": ""}
        if not looks_english(text):
            return {"Description": "", "Lookup Source": "",
                    "Lookup Error": f"Amazon page for {asin} has a blurb that is not in English"}
        if names_other_book(text, title):
            return {"Description": "", "Lookup Source": "",
                    "Lookup Error": f"Amazon page for {asin} has the blurb of another book in the series"}
        if not usable_description(text):
            return {"Description": "", "Lookup Source": "",
                    "Lookup Error": f"Amazon page for {asin} has only a line, not a blurb"}
        return {"Description": text,
                "Lookup Source": "Amazon product page",
                "Lookup Error": ""}

    except requests.RequestException as e:
        return {"Description": "", "Lookup Source": "",
                "Lookup Error": f"Amazon unreachable: {type(e).__name__}"}
    except Exception as e:
        # The browser raises its own errors for a timeout or a dropped
        # connection, and those say nothing about the book either.
        if "Timeout" in type(e).__name__ or "net::" in str(e):
            return {"Description": "", "Lookup Source": "",
                    "Lookup Error": f"Amazon unreachable: {type(e).__name__}"}
        return {"Description": "", "Lookup Source": "", "Lookup Error": ""}


def ai_content_enrichment(title: str, author: str, description: str, genre: str, age_range: str, page_count) -> dict:
    if not ENABLE_CONTENT_ENRICHMENT:
        return {"Genre": genre, "AgeRange": age_range, "Tropes": "", "Triggers": "",
                "Spice Tags": ""}

    schema = {
        "type": "object",
        "properties": {
            "genre": {"type": "string"},
            "age_range": {"type": "string"},
            "tropes": {"type": "string"},
            "triggers": {"type": "string"},
            "spice_tags": {"type": "string"}
        },
        "required": ["genre", "age_range", "tropes", "triggers", "spice_tags"],
        "additionalProperties": False
    }

    allowed_spice = ", ".join(SPICE_TAGS)

    prompt = f"""
You are enriching a book spreadsheet.

Return only JSON with:
- genre: short comma-separated list of genres/subgenres
- age_range: one of "Children", "Middle Grade", "YA", "New Adult", "Adult", "General", or ""
- tropes: comma-separated list of likely reading tropes
- triggers: comma-separated list of likely content warnings/triggers, or "" if unknown
- spice_tags: comma-separated list of specific romantic/sexual content tags

Rules:
- Be conservative. Do not invent highly specific triggers if unsupported.
- Use the provided metadata first.
- Keep each field concise.
- If uncertain, return a shorter list.

Rules for spice_tags specifically:
- Choose ONLY from this exact list, copied verbatim. Anything else is discarded:
{allowed_spice}
- Return "" for anything that is not adult romance, or when the description
  gives you nothing to go on. A guess here is worse than a blank.
- Return "" if no description is supplied below. A title and an author name are
  not evidence of what happens inside a book.
- These describe content the book actually contains, not its overall tone.

Title: {title}
Author: {author}
Existing genre: {genre}
Existing age range: {age_range}
Page count: {page_count}
Description:
{description}
"""

    try:
        response = client.responses.create(
            model=MODEL,
            input=[{"role": "user", "content": [{"type": "input_text", "text": prompt}]}],
            text={
                "format": {
                    "type": "json_schema",
                    "name": "book_content_enrichment",
                    "schema": schema,
                    "strict": True
                }
            },
        )
        parsed = json.loads(response.output_text)
        return {
            "Genre": normalize_csv_list(parsed.get("genre", "")),
            "AgeRange": clean_text(parsed.get("age_range", "")),
            "Tropes": normalize_csv_list(parsed.get("tropes", "")),
            "Triggers": normalize_csv_list(parsed.get("triggers", "")),
            # Enforced here as well as asked for in the prompt. A title like
            # "Give Me More" reliably talks the model into four confident tags,
            # and the resulting column reads exactly like one built from real
            # descriptions — there is no way to tell them apart afterwards.
            "Spice Tags": (normalize_spice_tags(parsed.get("spice_tags", ""))
                           if clean_text(description) else ""),
        }
    except Exception:
        return {
            "Genre": normalize_csv_list(genre),
            "AgeRange": clean_text(age_range),
            "Tropes": "",
            "Triggers": "",
            "Spice Tags": "",
        }


# The only fields ai_content_enrichment can return. A row missing nothing from
# this list has nothing to gain from the model call.
AI_FILLABLE_FIELDS = ("Genre", "AgeRange", "Tropes", "Triggers", "Spice Tags")


def lookup_book_metadata(title: str, author: str, need_fields=None,
                         known_asin: str = "", free_sources: bool = True) -> dict:
    """Look a book up across Google Books, Open Library, Amazon and the AI.

    need_fields is the set of fields the caller still needs; passing it lets the
    lookups that cannot contribute be skipped, which is most of the cost of a
    row that only wants a page count. None means "anything you can get" — how
    books.py calls this for a book it has never seen.

    known_asin is the ASIN the caller already holds. Searching Amazon for an
    ASIN that is already in the spreadsheet is a request and a sleep spent
    re-deriving a value we were handed.

    free_sources=False goes straight to Amazon, for a book Google, Open Library,
    Apple and Hardcover were asked about recently and had no blurb for. Asking
    them again spends Google's daily quota on an answer we already have.
    """
    global AMAZON_PAUSED, _AMAZON_BLOCKED_STREAK, AMAZON_REST_UNTIL, GOOGLE_QUOTA_OUT_AT

    result = {
        "ISBN_10": "", "ISBN_13": "", "ASIN": "", "Lookup Source": "",
        "Description": "", "Genre": "", "PageCount": "", "LengthCategory": "", "AgeRange": "",
        "Tropes": "", "Triggers": "", "Spice Tags": "", "Lookup Error": ""
    }

    google_skipped = free_sources and google_quota_out()
    if free_sources and not google_skipped:
        google_result = lookup_google_books(title, author)
        if clean_text(google_result.get("Lookup Error")).startswith("Quota exceeded"):
            if not google_quota_out():
                print("    [GOOGLE] Quota used up; leaving Google alone for the next "
                      f"{GOOGLE_QUOTA_RETRY_SECONDS // 60} minutes", flush=True)
            GOOGLE_QUOTA_OUT_AT = time.time()
    else:
        google_result = _empty_lookup()
    # With no author this matched on the title alone, and "Carnage" or "Groupie"
    # is the name of several books. A blurb for the wrong one reads just as well
    # as the right one, so the row goes without until it has an author.
    if is_vague_author(author) or not usable_description(google_result.get("Description"), title):
        google_result["Description"] = ""
    if google_result.get("Lookup Error"):
        result["Lookup Error"] = google_result["Lookup Error"]
    if any(clean_text(google_result.get(k)) for k in ["ISBN_10", "ISBN_13", "Description", "Genre", "PageCount", "AgeRange"]):
        result.update(google_result)

    if free_sources and not clean_text(result["ISBN_10"]) and not clean_text(result["ISBN_13"]) and not clean_text(result["Description"]) and not clean_text(result["Genre"]):
        time.sleep(LOOKUP_SLEEP_SECONDS)
        openlib_result = lookup_open_library(title, author)
        if not usable_description(openlib_result.get("Description"), title):
            openlib_result["Description"] = ""
        if openlib_result.get("Lookup Error") and not result["Lookup Error"]:
            result["Lookup Error"] = openlib_result["Lookup Error"]
        result.update({k: v for k, v in openlib_result.items()
                       if clean_text(v) and k != "Lookup Error"})

    if clean_text(known_asin):
        result["ASIN"] = clean_text(known_asin)
    elif (ENABLE_ASIN_LOOKUP and not amazon_skip_reason()
          and (need_fields is None or "ASIN" in need_fields)):
        time.sleep(AMAZON_LOOKUP_SLEEP_SECONDS)
        note_amazon_page()
        asin_result = lookup_amazon_asin(title, author)
        if clean_text(asin_result.get("ASIN")):
            result["ASIN"] = asin_result.get("ASIN", "")
            if not clean_text(result["Lookup Source"]):
                result["Lookup Source"] = asin_result.get("Lookup Source", "")

    wants_description = not is_vague_author(author) and (
        need_fields is None or "Description" in need_fields
        or any(f in need_fields for f in AI_FILLABLE_FIELDS))

    if free_sources and not clean_text(result.get("Description")) and wants_description:
        time.sleep(APPLE_LOOKUP_SLEEP_SECONDS)
        apple = lookup_apple_books(title, author)
        if clean_text(apple["Description"]):
            result["Description"] = apple["Description"]
            if not clean_text(result.get("Lookup Source")):
                result["Lookup Source"] = apple["Lookup Source"]
            # The thing an earlier failure was blocking has arrived another way.
            result["Lookup Error"] = ""
        elif apple["Lookup Error"] and not clean_text(result["Lookup Error"]):
            result["Lookup Error"] = apple["Lookup Error"]

    # Hardcover before Amazon: it never blocks, and every blurb found here is
    # one of Amazon's daily pages saved.
    if (free_sources and not clean_text(result.get("Description")) and wants_description
            and HARDCOVER_API_TOKEN and not HARDCOVER_DISABLED):
        time.sleep(HARDCOVER_LOOKUP_SLEEP_SECONDS)
        hc = lookup_hardcover(title, author)
        if clean_text(hc["Description"]):
            result["Description"] = hc["Description"]
            if not clean_text(result.get("Lookup Source")):
                result["Lookup Source"] = hc["Lookup Source"]
            result["Lookup Error"] = ""
        elif hc["Lookup Error"] and not clean_text(result["Lookup Error"]):
            result["Lookup Error"] = hc["Lookup Error"]

    # Amazon last, and only for the gap the others left: it has a blurb for
    # nearly every row here, but it blocks callers that ask too often.
    if (not clean_text(result.get("Description"))
            and clean_text(result.get("ASIN")) and wants_description):
        skip = amazon_skip_reason()
        if skip:
            amz = {"Description": "", "Lookup Source": "", "Lookup Error": skip}
        else:
            time.sleep(AMAZON_DESCRIPTION_SLEEP_SECONDS)
            note_amazon_page()
            amz = lookup_amazon_description(result["ASIN"], title, author)
            if amz["Lookup Error"].startswith("Amazon blocked"):
                _AMAZON_BLOCKED_STREAK += 1
            else:
                _AMAZON_BLOCKED_STREAK = 0
            if ("captcha" in amz["Lookup Error"]
                    or _AMAZON_BLOCKED_STREAK >= AMAZON_BLOCKED_PAGE_LIMIT):
                AMAZON_PAUSED = True
                # Rest it beyond this run too, or the next run walks into the
                # same block.
                AMAZON_REST_UNTIL = max(AMAZON_REST_UNTIL,
                                        time.time() + AMAZON_BLOCK_REST_SECONDS)
                print(f"    [AMAZON] Pausing Amazon for the rest of this run: "
                      f"{amz['Lookup Error']}", flush=True)
        # The stored ASIN is another book.  Look for the right page instead of
        # leaving the row stuck behind a wrong ASIN that fails every run.
        if ("is a different book" in clean_text(amz.get("Lookup Error"))
                and clean_text(known_asin) and not AMAZON_PAUSED):
            fixed = correct_amazon_asin(title, author, known_asin)
            if clean_text(fixed.get("Description")):
                print(f"    [ASIN] {known_asin} was another book; "
                      f"{fixed['ASIN']} matches {clean_text(title)!r}", flush=True)
                amz = {"Description": fixed["Description"],
                       "Lookup Source": fixed.get("Lookup Source", ""), "Lookup Error": ""}
                result["ASIN"] = fixed["ASIN"]
                result["ASIN_Corrected"] = True
            elif "captcha" in clean_text(fixed.get("Lookup Error")):
                AMAZON_PAUSED = True
                AMAZON_REST_UNTIL = max(AMAZON_REST_UNTIL,
                                        time.time() + AMAZON_BLOCK_REST_SECONDS)
                print(f"    [AMAZON] Pausing Amazon for the rest of this run: "
                      f"{fixed['Lookup Error']}", flush=True)
        if clean_text(amz.get("Description")):
            result["Description"] = amz["Description"]
            if not clean_text(result.get("Lookup Source")):
                result["Lookup Source"] = amz["Lookup Source"]
            # A blurb from Amazon clears an earlier Google failure: the thing
            # the failure was blocking has arrived by another road.
            result["Lookup Error"] = ""
        elif clean_text(amz.get("Lookup Error")):
            if not clean_text(result["Lookup Error"]):
                result["Lookup Error"] = amz["Lookup Error"]
            else:
                # Keep the first error in front, since callers sort on it, but
                # keep Amazon's too: without it a wrong book and a blocked page
                # look the same in the log.
                result["Lookup Error"] += f" | {amz['Lookup Error']}"

    # Google was not asked, so "no blurb anywhere" is not an answer: the error
    # keeps the book from being marked tried, or parked as one only Amazon has.
    if google_skipped and not clean_text(result.get("Description")):
        rest = clean_text(result["Lookup Error"])
        result["Lookup Error"] = GOOGLE_SKIPPED + (f" | {rest}" if rest else "")

    if clean_text(result["Lookup Error"]) and not clean_text(result.get("Description")):
        print(f"    [SKIP AI] {result['Lookup Error']} — no description for "
              f"{clean_text(title)!r}, leaving derived fields empty", flush=True)
    # A row with no author gets identifiers and page counts but no description
    # and no derived text.  The model reads whatever the title-only search landed
    # on, so when that search picked the wrong book it does not return nothing —
    # it returns a confident, plausible Genre/Tropes/Triggers/Spice Tags
    # describing a different book entirely, and "Metadata Enriched" then stops
    # the row ever being looked at again.  Empty is recoverable; wrong is not.
    # Add the author and the next run fills these in properly.
    elif is_vague_author(author):
        print(f"    [SKIP AI] No author for {clean_text(title)!r} — "
              f"leaving Genre/Tropes/Triggers/Spice Tags empty", flush=True)
    elif need_fields is None or any(f in need_fields for f in AI_FILLABLE_FIELDS):
        ai_result = ai_content_enrichment(
            title=title,
            author=author,
            description=clean_text(result.get("Description")),
            genre=clean_text(result.get("Genre")),
            age_range=clean_text(result.get("AgeRange")),
            page_count=result.get("PageCount", "")
        )

        if clean_text(ai_result.get("Genre")):
            result["Genre"] = ai_result["Genre"]
        if clean_text(ai_result.get("AgeRange")) and not clean_text(result.get("AgeRange")):
            result["AgeRange"] = ai_result["AgeRange"]
        if clean_text(ai_result.get("Tropes")):
            result["Tropes"] = ai_result["Tropes"]
        if clean_text(ai_result.get("Triggers")):
            result["Triggers"] = ai_result["Triggers"]
        if clean_text(ai_result.get("Spice Tags")):
            result["Spice Tags"] = ai_result["Spice Tags"]

    if not clean_text(result.get("Spice Tags")):
        result["Spice Tags"] = spice_from_tropes(
            result.get("Genre"), result.get("AgeRange"),
            result.get("Tropes"), result.get("Triggers"))

    if not clean_text(result.get("LengthCategory")) and clean_text(result.get("PageCount")):
        result["LengthCategory"] = page_count_to_length_category(result["PageCount"])

    return result

# =========================
# LOAD / NORMALIZE
# =========================
def ensure_all_books_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()

    for col in SHEET_COLUMNS:
        if col not in df.columns:
            if col == "Confidence":
                df[col] = 0.0
            else:
                df[col] = ""

    for col in TEXT_COLUMNS:
        df[col] = df[col].apply(clean_text)

    # Read straight off the sheet these arrive as NaN for every blank cell,
    # which would otherwise travel as the string "nan".
    for col in EXTERNAL_COLUMNS:
        df[col] = df[col].apply(clean_text)

    for col in ["Genre", "Tropes", "Triggers"]:
        df[col] = df[col].apply(normalize_csv_list)
    df["Spice Tags"] = df["Spice Tags"].apply(normalize_spice_tags)
    # Backfills every row enriched before Spice Tags existed, with no API calls.
    fill_spice_from_tropes(df)

    df["Confidence"] = pd.to_numeric(df["Confidence"], errors="coerce").fillna(0.0)
    df["PageCount"] = df["PageCount"].apply(normalize_page_count)
    # PageCount is the only thing LengthCategory has ever been derived from, so
    # recompute it here instead of trusting whatever is in the sheet. That heals
    # the rows stamped "Short" back when a missing page count came through as a
    # zero, and re-grades a book the moment a real page count turns up for it.
    df["LengthCategory"] = df["PageCount"].apply(page_count_to_length_category)

    # Anything the other tools added that this script has never heard of rides
    # along at the end rather than being dropped on the floor.
    extras = [c for c in df.columns
              if c not in SHEET_COLUMNS and not str(c).startswith("_")
              and not is_junk_column(c)]
    return df[SHEET_COLUMNS + extras]


# State that belongs to the book rather than to the screenshot it came from.
# Image, Confidence and Needs Review describe one photo and stay per-row; these
# describe the book and have to follow it across every row that shares its key.
PER_BOOK_STATE = EXTERNAL_COLUMNS + ["Last Enriched", "Selector Decision"]


def carry_book_state(df: pd.DataFrame) -> pd.DataFrame:
    """Spread the per-book state across every row sharing a DuplicateKey.

    Re-photographing a book already in the sheet produces a second row with
    Owned/Read blank, and the de-duplication below keeps whichever row scored
    best on metadata.  Without this the blank row can be the one that survives,
    losing the Amazon and StoryGraph state even though no column was dropped.
    """
    # Columns another tool added are per-book too, so they travel the same way.
    unknown = [c for c in df.columns
               if c not in SHEET_COLUMNS and not str(c).startswith("_")
               and not is_junk_column(c)]
    present = [c for c in PER_BOOK_STATE + unknown if c in df.columns]
    if not present or "DuplicateKey" not in df.columns:
        return df

    keys = df["DuplicateKey"].apply(clean_text)
    keyed = keys != ""          # rows with no key can't be grouped with anything
    if not keyed.any():
        return df

    for col in present:
        values = df[col].apply(clean_text)
        filled = values.ne("") & keyed
        if not filled.any():
            continue
        # First non-empty value wins for each key; sheet order decides ties.
        best = values[filled].groupby(keys[filled]).first()
        df[col] = values.where(values.ne(""), keys.map(best)).fillna("")

    return df


def load_existing_all_books() -> pd.DataFrame:
    if not OUTPUT_XLSX.exists():
        return pd.DataFrame(columns=ALL_BOOKS_COLUMNS)

    try:
        df = pd.read_excel(OUTPUT_XLSX, sheet_name="All Books")
        return ensure_all_books_columns(df)
    except Exception as e:
        print(f"Warning: could not read existing workbook All Books sheet: {e}")
        return pd.DataFrame(columns=ALL_BOOKS_COLUMNS)


def load_progress_csv() -> pd.DataFrame:
    if not PROGRESS_CSV.exists():
        return pd.DataFrame(columns=ALL_BOOKS_COLUMNS)

    try:
        df = pd.read_csv(PROGRESS_CSV)
        return ensure_all_books_columns(df)
    except Exception as e:
        print(f"Warning: could not read progress CSV normally: {e}")
        print("Trying recovery mode...")
        try:
            df = pd.read_csv(PROGRESS_CSV, engine="python", on_bad_lines="skip")
            df = ensure_all_books_columns(df)
            print(f"Recovered {len(df)} rows from progress CSV.")
            return df
        except Exception as e2:
            print(f"Recovery failed: {e2}")
            return pd.DataFrame(columns=ALL_BOOKS_COLUMNS)


def metadata_fill_score(df: pd.DataFrame) -> pd.Series:
    return (
        (df["ISBN_10"].astype(str).str.strip() != "").astype(int) +
        (df["ISBN_13"].astype(str).str.strip() != "").astype(int) +
        (df["ASIN"].astype(str).str.strip() != "").astype(int) +
        (df["Lookup Source"].astype(str).str.strip() != "").astype(int) +
        (df["Description"].astype(str).str.strip() != "").astype(int) +
        (df["Genre"].astype(str).str.strip() != "").astype(int) +
        (df["PageCount"].astype(str).str.strip() != "").astype(int) +
        (df["LengthCategory"].astype(str).str.strip() != "").astype(int) +
        (df["AgeRange"].astype(str).str.strip() != "").astype(int) +
        (df["Tropes"].astype(str).str.strip() != "").astype(int) +
        (df["Triggers"].astype(str).str.strip() != "").astype(int) +
        (df["StoryGraph Status"].astype(str).str.strip() != "").astype(int) +
        (df["StoryGraph Completed"].astype(str).str.strip() != "").astype(int) +
        (df["Metadata Enriched"].astype(str).str.strip() != "").astype(int)
    )

# =========================
# ENRICHMENT
# =========================
def enrich_unique_books(df_unique: pd.DataFrame) -> pd.DataFrame:
    if df_unique.empty:
        return df_unique

    df_unique = df_unique.copy()

    for col in [
        "ISBN_10", "ISBN_13", "ASIN", "Lookup Source", "Description", "Genre",
        "PageCount", "LengthCategory", "AgeRange", "Tropes", "Triggers", "Spice Tags", "Metadata Enriched"
    ]:
        if col not in df_unique.columns:
            df_unique[col] = ""

    total = len(df_unique)

    for idx, row in df_unique.iterrows():
        title = clean_text(row.get("Title"))
        author = clean_text(row.get("Author"))

        # Fast skip if prior run marked it enriched
        if metadata_enriched_yes(row.get("Metadata Enriched")):
            continue

        # Smart skip if row is already good enough
        if is_enriched_enough(row):
            df_unique.at[idx, "Metadata Enriched"] = "Yes"
            continue

        print(f"Enriching {idx + 1}/{total}: {title} | {author}")
        result = lookup_book_metadata(title, author)

        for field in [
            "ISBN_10", "ISBN_13", "ASIN", "Lookup Source", "Description", "Genre",
            "PageCount", "LengthCategory", "AgeRange", "Tropes", "Triggers", "Spice Tags"
        ]:
            current_value = clean_text(df_unique.at[idx, field])
            new_value = clean_text(result.get(field))
            if not current_value and new_value:
                df_unique.at[idx, field] = new_value

        if not clean_text(df_unique.at[idx, "LengthCategory"]):
            df_unique.at[idx, "LengthCategory"] = page_count_to_length_category(df_unique.at[idx, "PageCount"])

        if is_enriched_enough(df_unique.loc[idx]):
            df_unique.at[idx, "Metadata Enriched"] = "Yes"

        # Stamp the date whenever this row was touched by enrichment.
        # reenrich_existing.py uses this date to skip recently enriched rows
        # — more reliable than the Yes/No Metadata Enriched flag which goes stale.
        df_unique.at[idx, "Last Enriched"] = today_str()

        time.sleep(AI_ENRICH_SLEEP_SECONDS)

    df_unique["Genre"] = df_unique["Genre"].apply(normalize_csv_list)
    df_unique["Tropes"] = df_unique["Tropes"].apply(normalize_csv_list)
    df_unique["Triggers"] = df_unique["Triggers"].apply(normalize_csv_list)
    df_unique["Spice Tags"] = df_unique["Spice Tags"].apply(normalize_spice_tags)
    return df_unique

# =========================
# OUTPUT
# =========================
def build_excel_from_progress() -> None:
    df_progress = load_progress_csv()
    existing_all = load_existing_all_books()

    if df_progress.empty and existing_all.empty:
        print("No progress CSV or existing workbook data available.")
        return

    combined_raw = pd.concat([existing_all, df_progress], ignore_index=True)
    combined_raw = ensure_all_books_columns(combined_raw)
    combined_raw = carry_book_state(combined_raw)

    combined_raw["_fill_score"] = metadata_fill_score(combined_raw)
    combined_raw = combined_raw.sort_values(
        ["_fill_score", "Confidence"],
        ascending=[False, False]
    ).drop_duplicates(
        subset=["Image", "DuplicateKey"],
        keep="first"
    ).reset_index(drop=True)

    duplicate_summary = (
        combined_raw.groupby(["DuplicateKey", "Title", "Author"], dropna=False)
        .size()
        .reset_index(name="Count")
        .sort_values(["Count", "Title"], ascending=[False, True])
    )

    combined_raw["_fill_score"] = metadata_fill_score(combined_raw)
    best_per_book = combined_raw.sort_values(
        ["_fill_score", "Confidence", "Title", "Author"],
        ascending=[False, False, True, True]
    ).drop_duplicates(
        subset=["DuplicateKey"],
        keep="first"
    ).reset_index(drop=True)

    df_unique = best_per_book.copy()

    if ENABLE_METADATA_ENRICHMENT:
        df_unique = enrich_unique_books(df_unique)

    unique_metadata = df_unique[[
        "DuplicateKey", "ISBN_10", "ISBN_13", "ASIN", "Lookup Source",
        "Description", "Genre", "PageCount", "LengthCategory", "AgeRange", "Tropes", "Triggers", "Spice Tags",
        "Metadata Enriched",
        "StoryGraph Status", "StoryGraph Matched Query", "StoryGraph Notes", "StoryGraph Completed"
    ]].copy()

    best_per_book = best_per_book.drop(
        columns=[
            "ISBN_10", "ISBN_13", "ASIN", "Lookup Source", "Description", "Genre",
            "PageCount", "LengthCategory", "AgeRange", "Tropes", "Triggers", "Spice Tags",
            "Metadata Enriched",
            "StoryGraph Status", "StoryGraph Matched Query", "StoryGraph Notes", "StoryGraph Completed"
        ],
        errors="ignore"
    )
    best_per_book = best_per_book.merge(unique_metadata, how="left", on="DuplicateKey")

    duplicate_summary = duplicate_summary.merge(unique_metadata, how="left", on="DuplicateKey")

    review_only = (
        best_per_book[best_per_book["Needs Review"] == "Yes"]
        .sort_values(["Confidence", "Image"], ascending=[True, True])
        .reset_index(drop=True)
    )

    # SHEET_COLUMNS first, then anything another tool added since, then never
    # the internal scratch columns.
    sheet_order = SHEET_COLUMNS + [
        c for c in best_per_book.columns
        if c not in SHEET_COLUMNS and not str(c).startswith("_")
        and not is_junk_column(c)
    ]

    output_unique = df_unique.loc[:, [
        "Title", "Author", "Confidence", "Needs Review",
        "ISBN_10", "ISBN_13", "ASIN", "Lookup Source",
        "Description", "Genre", "PageCount", "LengthCategory", "AgeRange", "Tropes", "Triggers", "Spice Tags",
        "Metadata Enriched",
        "StoryGraph Status", "StoryGraph Matched Query", "StoryGraph Notes", "StoryGraph Completed"
    ] + [c for c in EXTERNAL_COLUMNS if c in df_unique.columns]]

    # Every column, in sheet order — listing them by hand is what dropped Owned,
    # Read, Skip Storygraph, Last Enriched and Selector Decision on every run.
    output_all = best_per_book.loc[:, [
        c for c in sheet_order if c in best_per_book.columns
    ]]

    output_review = review_only.loc[:, [
        c for c in sheet_order if c in review_only.columns
    ]]

    output_duplicates = duplicate_summary.loc[:, [
        "Title", "Author", "Count",
        "ISBN_10", "ISBN_13", "ASIN", "Lookup Source",
        "Genre", "PageCount", "LengthCategory", "AgeRange", "Tropes", "Triggers", "Spice Tags",
        "Metadata Enriched",
        "StoryGraph Status", "StoryGraph Matched Query", "StoryGraph Notes", "StoryGraph Completed",
        "DuplicateKey"
    ]]

    with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as writer:
        output_all.to_excel(writer, sheet_name="All Books", index=False)
        output_unique.to_excel(writer, sheet_name="Unique Books", index=False)
        output_duplicates.to_excel(writer, sheet_name="Duplicate Summary", index=False)
        output_review.to_excel(writer, sheet_name="Needs Review", index=False)

# =========================
# MAIN
# =========================
def main():
    print("Starting sync from Books 2.0...")
    copied, skipped_existing, failed = sync_from_books_2()

    print("\nSync summary")
    print(f"Copied new files: {len(copied)}")
    print(f"Already existed: {len(skipped_existing)}")
    print(f"Copy failures: {len(failed)}")

    incoming_files = get_incoming_files()

    if TEST_LIMIT:
        if RANDOM_SAMPLE:
            incoming_files = random.sample(incoming_files, min(TEST_LIMIT, len(incoming_files)))
            print(f"\nTEST MODE: Random sample of {len(incoming_files)} images")
        else:
            incoming_files = incoming_files[:TEST_LIMIT]
            print(f"\nTEST MODE: First {len(incoming_files)} images")

    if not incoming_files:
        print("No incoming image files found in Books folder.")
        build_excel_from_progress()
        return

    print(f"Found {len(incoming_files)} file(s) to process.")

    deferred: list[str] = []   # rate-limited images left in place for the next run

    completed_duplicate_keys = get_completed_duplicate_keys()
    if completed_duplicate_keys:
        print(f"Found {len(completed_duplicate_keys)} completed StoryGraph duplicate key(s) to skip.")

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        future_map = {executor.submit(process_one_file, path): path for path in incoming_files}

        for future in as_completed(future_map):
            image_path = future_map[future]
            filename = image_path.name

            try:
                filename, rows, error_message, retry_later = future.result()

                if rows:
                    rows_to_append = []
                    for row in rows:
                        dup_key = clean_text(row.get("DuplicateKey"))
                        if dup_key and dup_key in completed_duplicate_keys:
                            continue
                        rows_to_append.append(row)

                    if rows_to_append:
                        append_progress(rows_to_append)
                        print(f"Processed: {filename} ({len(rows_to_append)} new book(s))")
                    else:
                        print(f"Processed: {filename} (0 new books; all matched completed duplicates)")

                    move_safe(image_path, PROCESSED_FOLDER)
                elif retry_later:
                    # Left in the incoming folder on purpose: the next run
                    # picks it up once the rate limit window has cleared.
                    deferred.append(filename)
                    print(f"Deferred: {filename} - {error_message}")
                else:
                    append_error(filename, error_message or "Unknown error")
                    move_safe(image_path, SKIPPED_FOLDER)
                    print(f"Skipped: {filename} - {error_message}")

            except Exception as e:
                append_error(filename, str(e))
                if image_path.exists():
                    move_safe(image_path, SKIPPED_FOLDER)
                print(f"Skipped: {filename} - {e}")

    build_excel_from_progress()
    # "created" was misleading: the workbook is merged with the existing All
    # Books sheet and rewritten in place, not created from scratch.
    print(f"Done. Excel updated: {OUTPUT_XLSX}")

    if deferred:
        print(
            f"\n{len(deferred)} image(s) were rate limited and left in "
            f"{INCOMING_FOLDER} — run Process Screenshots again to pick them up."
        )
        for name in deferred:
            print(f"  deferred: {name}")


if __name__ == "__main__":
    start = time.time()
    main()
    elapsed = round(time.time() - start, 1)
    print(f"Elapsed: {elapsed} seconds")
