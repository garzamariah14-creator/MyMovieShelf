"""Step 4: create the My Movie Shelf SQLite database from Step 3 JSON files.

Save beside main.py and prepare_data.py, then run: python create_database.py
Uses only Python's standard library. No additional packages or API key required.
Creates data/my_movie_shelf.db once. Existing databases are never overwritten.
Unknown watch statuses stay needs_review; unknown quantities do not become copies.
"""

from collections import Counter
from datetime import date
from pathlib import Path
import json
import math
import sqlite3
import sys

PROJECT_FOLDER = Path(__file__).resolve().parent
PREPARED = PROJECT_FOLDER / "data" / "processed" / "step3"
DATABASE = PROJECT_FOLDER / "data" / "my_movie_shelf.db"

SCHEMA = """
CREATE TABLE titles (
    title_id INTEGER PRIMARY KEY CHECK (title_id > 0),
    title TEXT NOT NULL COLLATE NOCASE CHECK (length(trim(title)) > 0),
    media_type TEXT NOT NULL CHECK (media_type IN ('movie', 'tv', 'bonus')),
    season_number INTEGER CHECK (season_number IS NULL OR
        (typeof(season_number) = 'integer' AND season_number > 0)),
    release_year INTEGER NOT NULL CHECK (typeof(release_year) = 'integer'
        AND release_year BETWEEN 1 AND 9999),
    release_month INTEGER CHECK (release_month IS NULL OR
        (typeof(release_month) = 'integer' AND release_month BETWEEN 1 AND 12)),
    release_day INTEGER CHECK (release_day IS NULL OR
        (typeof(release_day) = 'integer' AND release_day BETWEEN 1 AND 31)),
    runtime_minutes INTEGER CHECK (runtime_minutes IS NULL OR
        (typeof(runtime_minutes) = 'integer' AND runtime_minutes > 0)),
    imdb_id TEXT UNIQUE,
    watch_status TEXT NOT NULL DEFAULT 'unwatched'
        CHECK (watch_status IN ('unwatched', 'started', 'watched', 'needs_review')),
    ownership_confirmed INTEGER NOT NULL DEFAULT 1 CHECK (ownership_confirmed IN (0, 1)),
    ownership_basis TEXT,
    source_id TEXT,
    field_sources_json TEXT NOT NULL DEFAULT '{}',
    CHECK (release_day IS NULL OR release_month IS NOT NULL),
    CHECK (season_number IS NULL OR media_type = 'tv'),
    UNIQUE (title, release_year)
);

CREATE TABLE copies (
    copy_id INTEGER PRIMARY KEY,
    title_id INTEGER NOT NULL REFERENCES titles(title_id) ON DELETE RESTRICT,
    format TEXT,
    edition TEXT,
    runtime_override_minutes INTEGER CHECK (runtime_override_minutes IS NULL OR
        (typeof(runtime_override_minutes) = 'integer' AND runtime_override_minutes > 0))
);

CREATE TABLE ratings (
    rating_id INTEGER PRIMARY KEY,
    title_id INTEGER NOT NULL REFERENCES titles(title_id) ON DELETE RESTRICT,
    rating_source TEXT NOT NULL CHECK (rating_source IN ('IMDb', 'Rotten Tomatoes')),
    rating_value REAL NOT NULL CHECK (
        (rating_source = 'IMDb' AND rating_value BETWEEN 0 AND 10) OR
        (rating_source = 'Rotten Tomatoes' AND rating_value BETWEEN 0 AND 100)),
    date_checked TEXT,
    UNIQUE (title_id, rating_source)
);

CREATE INDEX copies_title_id ON copies(title_id);
CREATE INDEX titles_selector ON titles(media_type, watch_status, runtime_minutes, release_year);

-- Scores remain separate; one result per title regardless of copy count.
CREATE VIEW movie_catalog AS
SELECT t.*,
       imdb.rating_value AS imdb_rating,
       rt.rating_value AS rotten_tomatoes_rating
FROM titles AS t
LEFT JOIN ratings AS imdb ON imdb.title_id = t.title_id AND imdb.rating_source = 'IMDb'
LEFT JOIN ratings AS rt ON rt.title_id = t.title_id AND rt.rating_source = 'Rotten Tomatoes'
WHERE t.media_type = 'movie' AND t.ownership_confirmed = 1;

-- This view excludes unknown runtimes. The selector will apply its minute limit,
-- decade/status filters and any confirmed copy runtime overrides at query time.
CREATE VIEW timed_movie_catalog AS
SELECT * FROM movie_catalog WHERE runtime_minutes IS NOT NULL;
PRAGMA user_version = 1;
"""


def read_json(name):
    path = PREPARED / name
    if not path.is_file():
        raise ValueError(f"Missing {path}. Run python prepare_data.py first.")
    return json.loads(path.read_text(encoding="utf-8"))


def integer(value, label, minimum=1, maximum=None, nullable=False):
    if value is None and nullable:
        return
    if type(value) is not int or value < minimum or (maximum is not None and value > maximum):
        raise ValueError(f"Invalid {label}: {value!r}")


def validate_prepared(titles, ratings, summary):
    # Require the script version containing both the ownership and classification decisions.
    if (summary.get("approved_match_groups") != 127
            or summary.get("confirmed_owned_groups") != 91
            or summary.get("reviewed_classifications") != 14):
        raise ValueError("Prepared files are from an older step. Run the latest prepare_data.py first.")
    if summary.get("unresolved_title_groups") != 0:
        raise ValueError("Resolve the remaining title matches before importing.")
    if not isinstance(titles, list) or not titles or not isinstance(ratings, list):
        raise ValueError("Prepared titles and ratings must be lists; titles cannot be empty.")
    if len(titles) != summary.get("total_titles") or len(ratings) != summary.get("rating_rows"):
        raise ValueError("Prepared files disagree with summary.json. Run prepare_data.py again.")
    ids, names = set(), set()
    for title in titles:
        tid = title.get("title_id")
        integer(tid, "title ID")
        name = title.get("title")
        if not isinstance(name, str) or not name.strip():
            raise ValueError(f"Title {tid} has no name.")
        year = title.get("release_year")
        integer(year, "release year", maximum=9999)
        key = (name.casefold(), year)
        if tid in ids or key in names:
            raise ValueError(f"Duplicate title or ID: {name} ({year})")
        ids.add(tid)
        names.add(key)
        kind = title.get("media_type")
        if kind not in {"movie", "tv", "bonus"}:
            raise ValueError(f"Invalid media type for {name}.")
        season = title.get("season_number")
        integer(season, "season number", nullable=True)
        if season is not None and kind != "tv":
            raise ValueError(f"A non-TV title has a season number: {name}")
        if title.get("watch_status") not in {"watched", "started", "unwatched", "needs_review"}:
            raise ValueError(f"Invalid watch status for {name}.")
        if title.get("ownership_confirmed") is not True:
            raise ValueError(f"Ownership not confirmed for {name}.")
        if title.get("movie_selection_eligible") is not (kind == "movie"):
            raise ValueError(f"Movie-selection eligibility disagrees for {name}.")
        integer(title.get("runtime_minutes"), "runtime", nullable=True)
        month, day = title.get("release_month"), title.get("release_day")
        integer(month, "month", maximum=12, nullable=True)
        integer(day, "day", maximum=31, nullable=True)
        if day is not None:
            if month is None:
                raise ValueError(f"Release day without a month for {name}.")
            date(year, month, day)
    if dict(Counter(t["media_type"] for t in titles)) != summary.get("media_counts"):
        raise ValueError("Media counts disagree with summary.json.")
    if dict(Counter(t["watch_status"] for t in titles)) != summary.get("watch_counts"):
        raise ValueError("Watch counts disagree with summary.json.")
    rating_ids, score_keys = set(), set()
    for rating in ratings:
        integer(rating.get("rating_id"), "rating ID")
        integer(rating.get("title_id"), "rating title ID")
        key = (rating["title_id"], rating.get("rating_source"))
        if rating["title_id"] not in ids or key in score_keys or rating["rating_id"] in rating_ids:
            raise ValueError(f"Invalid or duplicated rating link: {rating}")
        rating_ids.add(rating["rating_id"])
        score_keys.add(key)
        maximum = {"IMDb": 10, "Rotten Tomatoes": 100}.get(rating.get("rating_source"))
        value = rating.get("rating_value")
        if (maximum is None or type(value) not in (float, int)
                or not math.isfinite(value) or not 0 <= value <= maximum):
            raise ValueError(f"Invalid rating value: {rating}")
        if rating.get("date_checked") is not None:
            date.fromisoformat(rating["date_checked"])


def print_summary(connection):
    total = connection.execute("SELECT count(*) FROM titles").fetchone()[0]
    scores = connection.execute("SELECT count(*) FROM ratings").fetchone()[0]
    copies = connection.execute("SELECT count(*) FROM copies").fetchone()[0]
    print(f"Titles: {total} | Ratings: {scores} | Confirmed copy records: {copies}")
    print("Media types:", dict(connection.execute(
        "SELECT media_type, count(*) FROM titles GROUP BY media_type")))
    print("Watch statuses:", dict(connection.execute(
        "SELECT watch_status, count(*) FROM titles GROUP BY watch_status")))
    missing = connection.execute("SELECT count(*) FROM titles WHERE runtime_minutes IS NULL").fetchone()[0]
    print(f"Titles with unknown runtime: {missing}")
    print("Copy quantities, formats and editions remain unconfirmed.")


def main():
    # Rerunning must never overwrite later edits made through the app.
    if DATABASE.exists():
        print(f"Database already exists and was left unchanged: {DATABASE}")
        with sqlite3.connect(DATABASE.resolve().as_uri() + "?mode=ro", uri=True) as connection:
            print_summary(connection)
        return
    titles = read_json("titles_prepared.json")
    ratings = read_json("ratings_prepared.json")
    summary = read_json("summary.json")
    validate_prepared(titles, ratings, summary)
    DATABASE.parent.mkdir(parents=True, exist_ok=True)
    # Exclusive creation protects any existing database, including simultaneous runs.
    with DATABASE.open("xb"):
        pass
    connection = None
    try:
        connection = sqlite3.connect(DATABASE)
        # Every future app connection must also enable foreign-key checks.
        connection.execute("PRAGMA foreign_keys = ON")
        connection.executescript(SCHEMA)
        with connection:
            for title in titles:
                connection.execute("""INSERT INTO titles (
                    title_id, title, media_type, season_number, release_year,
                    release_month, release_day, runtime_minutes, imdb_id, watch_status,
                    ownership_confirmed, ownership_basis, source_id, field_sources_json
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""", (
                    title["title_id"], title["title"], title["media_type"], title.get("season_number"),
                    title["release_year"], title.get("release_month"), title.get("release_day"),
                    title.get("runtime_minutes"), title.get("imdb_id"), title["watch_status"],
                    1, title.get("ownership_basis"), title.get("source_id"),
                    json.dumps(title.get("field_sources", {}), ensure_ascii=False)))
            connection.executemany("""INSERT INTO ratings
                (rating_id, title_id, rating_source, rating_value, date_checked)
                VALUES (:rating_id, :title_id, :rating_source, :rating_value, :date_checked)""", ratings)
            if connection.execute("PRAGMA foreign_key_check").fetchall():
                raise ValueError("Database contains invalid foreign-key links.")
            if connection.execute("PRAGMA integrity_check").fetchone()[0] != "ok":
                raise ValueError("Database integrity check failed.")
    except BaseException:
        if connection is not None:
            connection.close()
            connection = None
        # Remove only the incomplete database exclusively created by this run.
        DATABASE.unlink(missing_ok=True)
        raise
    else:
        print("Step 4 database creation finished.")
        print_summary(connection)
        print(f"Database saved to: {DATABASE}")
        print("TV and bonus content are excluded from the movie catalog.")
        print("No original Excel or preparation files were changed.")
    finally:
        if connection is not None:
            connection.close()


if __name__ == "__main__":
    try:
        main()
    except (ValueError, OSError, sqlite3.Error, KeyError, TypeError) as error:
        print(f"Could not create database: {error}", file=sys.stderr)
        sys.exit(1)
