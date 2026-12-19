"""My Movie Shelf: collection management, movie selection and OMDb lookups.

Save beside create_database.py. Run: python main.py
Uses Python's standard library and the existing data/my_movie_shelf.db.
Includes runtime, decade, watch-status and rating filters, plus random picks.
Set OMDB_API_KEY below before using OMDb. 
Charts require Matplotlib: python -m pip install matplotlib
Data attribution: https://www.omdbapi.com/
"""

from datetime import date, datetime, timezone
from pathlib import Path
from urllib.parse import urlencode
from urllib.request import Request, urlopen
from urllib.error import HTTPError, URLError
import json
import os
import random
import re
import sqlite3
import sys
from dotenv import load_dotenv

load_dotenv()
OMDB_API_KEY = os.getenv("OMDB_API_KEY", "")

PROJECT_FOLDER = Path(__file__).resolve().parent
DATABASE = PROJECT_FOLDER / 'data' / 'my_movie_shelf.db'
PAGE_SIZE = 20
STATUSES = {'unwatched': 'Unwatched', 'started': 'Started',
            'watched': 'Watched', 'needs_review': 'Unknown'}
MEDIA_TYPES = {'movie': 'Movie', 'tv': 'TV', 'bonus': 'Bonus content'}
TITLE_FIELDS = ('title', 'media_type', 'season_number', 'release_year',
                'release_month', 'release_day', 'runtime_minutes', 'imdb_id', 'watch_status')

# Input

class CancelAction(Exception):
    """Return to the main menu without saving a partial form."""


def ask(prompt):
    answer = input(prompt).strip()
    if answer.casefold() == ':cancel':
        raise CancelAction
    return answer

def text_input(label, current=None, required=False):
    while True:
        hint = f' [{current}]' if current is not None else ''
        answer = ask(f'{label}{hint}: ')
        if not answer:
            value = current
        elif answer == '-':
            value = None
        else:
            value = ' '.join(answer.split())
        if required and not value:
            print('This field is required.')
        else:
            return value

def integer_input(label, current=None, required=False, maximum=None):
    while True:
        value = text_input(label, str(current) if current is not None else None, required)
        if value is None:
            return None
        try:
            parsed = int(value)
            positive_integer(parsed, label, maximum, optional=False)
            return parsed
        except ValueError as error:
            print(error)

def choice_input(label, choices, current):
    options = list(choices)
    print(label + ': ' + ', '.join(f'{i}. {choices[key]}' for i, key in enumerate(options, 1)))
    while True:
        answer = ask(f'Choice [{choices[current]}]: ')
        if not answer:
            return current
        if answer.isdigit() and 1 <= int(answer) <= len(options):
            return options[int(answer) - 1]
        if answer in choices:
            return answer
        print('Choose one of the listed numbers.')

def yes_no(prompt, default=False):
    while True:
        answer = ask(prompt + (' [Y/n]: ' if default else ' [y/N]: ')).casefold()
        if not answer:
            return default
        if answer in ('y', 'yes'):
            return True
        if answer in ('n', 'no'):
            return False
        print('Enter Y or N.')

def positive_integer(value, label, maximum=None, optional=True):
    if value is None and optional:
        return
    if type(value) is not int or value < 1 or (maximum is not None and value > maximum):
        raise ValueError(f'{label} must be a positive whole number'
                         + (f' up to {maximum}.' if maximum else '.'))

def status_text(status):
    label = STATUSES[status]
    if sys.stdout.isatty() and 'NO_COLOR' not in os.environ:
        color = {'watched': '\033[94m', 'started': '\033[93m'}.get(status, '')
        if color:
            return color + label + '\033[0m'
    return label

def shown(value, suffix=''):
    return 'Unknown' if value is None else f'{value}{suffix}'

def release_text(values):
    """Format only the available parts of a release date."""
    if values['release_year'] is None:
        return 'Unknown'
    result = str(values['release_year'])
    if values['release_month'] is not None:
        result += f"-{values['release_month']:02d}"
        if values['release_day'] is not None:
            result += f"-{values['release_day']:02d}"
    return result

# Database connection, validation, and saving

def normalize_search_text(text):
    return str(text or '').casefold()

def open_database(path):
    """Open an existing collection and verify the tables needed by this app."""
    if not path.is_file():
        raise ValueError('Database not found. Run python create_database.py first.')
    connection = sqlite3.connect(path.resolve().as_uri() + '?mode=rw', uri=True)
    connection.row_factory = sqlite3.Row
    connection.execute('PRAGMA foreign_keys = ON')
    connection.create_function('casefold', 1, normalize_search_text)
    expected = {
        'titles': set(TITLE_FIELDS) | {'title_id', 'ownership_confirmed', 'ownership_basis',
                                     'source_id', 'field_sources_json'},
        'copies': {'copy_id', 'title_id', 'format', 'edition', 'runtime_override_minutes'},
        'ratings': {'rating_id', 'title_id', 'rating_source', 'rating_value', 'date_checked'},
    }
    try:
        for table, fields in expected.items():
            actual = {row['name'] for row in connection.execute(f'PRAGMA table_info({table})')}
            if not fields <= actual:
                raise ValueError('Database structure does not match Step 4. No changes were made.')
    except Exception:
        connection.close()
        raise
    return connection

class Session:
    """Hold the database connection and make one backup before the first save."""

    def __init__(self, connection, database_path):
        self.connection = connection
        self.database_path = database_path
        self.backed_up = False

    def before_write(self):
        # Preserve the database once per session, before its first saved change.
        if self.backed_up:
            return
        folder = self.database_path.parent / 'backups'
        folder.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S%fZ')
        target = folder / f'my_movie_shelf_{stamp}.db'
        backup = sqlite3.connect(target)
        try:
            self.connection.backup(backup)
        finally:
            backup.close()
        self.backed_up = True

def title_key(title, year):
    name = ' '.join(title.casefold().replace(f'({year})', '').split())
    for article in ('the', 'a', 'an'):
        if name.endswith(', ' + article):
            name = article + ' ' + name[:-(len(article) + 2)]
            break
    return ' '.join(name.split()), year

def validate_title(values):
    if not isinstance(values.get('title'), str) or not values['title'].strip():
        raise ValueError('A title is required.')
    positive_integer(values['release_year'], 'Release year', 9999, optional=False)
    positive_integer(values.get('runtime_minutes'), 'Runtime')
    positive_integer(values.get('season_number'), 'Season number')
    positive_integer(values.get('release_month'), 'Release month', 12)
    positive_integer(values.get('release_day'), 'Release day', 31)
    if values['media_type'] not in MEDIA_TYPES or values['watch_status'] not in STATUSES:
        raise ValueError('Choose a listed media type and watch status.')
    if values.get('season_number') is not None and values['media_type'] != 'tv':
        raise ValueError('Season numbers apply only to TV titles.')
    if values.get('release_day') is not None:
        if values.get('release_month') is None:
            raise ValueError('A release day also needs a release month.')
        date(values['release_year'], values['release_month'], values['release_day'])
    if values.get('imdb_id') and not re.fullmatch(r'tt\d{7,}', values['imdb_id']):
        raise ValueError('IMDb ID must look like tt1234567. Leave it unknown if unavailable.')

def check_duplicate_title(connection, values, title_id=None):
    """Reject another record with the same title/year or IMDb ID."""
    rows = connection.execute(
        'SELECT title_id, title, release_year FROM titles WHERE release_year=?',
        (values['release_year'],))
    for other in rows:
        if other['title_id'] == title_id:
            continue
        if title_key(other['title'], other['release_year']) == title_key(values['title'], values['release_year']):
            raise ValueError(f"Already in the collection: ID {other['title_id']}, {other['title']}.")
    if values.get('imdb_id'):
        other = connection.execute(
            'SELECT title_id, title FROM titles WHERE imdb_id=?',
            (values['imdb_id'],)).fetchone()
        if other is not None and other['title_id'] != title_id:
            raise ValueError(f"That IMDb ID is already linked to {other['title']} (ID {other['title_id']}).")

def save_title(session, values, title_id=None, omdb_movie=None):
    """Save a title, including its reviewed OMDb information when adding one."""
    values = dict(values)
    values['title'] = ' '.join(values['title'].split())
    validate_title(values)
    connection = session.connection
    previous = None
    if title_id is not None:
        previous = connection.execute('SELECT * FROM titles WHERE title_id=?', (title_id,)).fetchone()
        if previous is None:
            raise ValueError('Title not found.')
    if omdb_movie is not None:
        if title_id is not None:
            raise ValueError('Use the OMDb update option to refresh an existing movie.')
        if values['media_type'] != 'movie' or values['imdb_id'] != omdb_movie['imdb_id']:
            raise ValueError('The saved movie must use the IMDb ID from the confirmed match.')
    check_duplicate_title(connection, values, title_id)
    if previous and all(previous[field] == values.get(field) for field in TITLE_FIELDS):
        return title_id

    session.before_write()
    # The title and any ratings are committed together. An error rolls them back.
    with connection:
        connection.execute('BEGIN')
        if title_id is None:
            cursor = connection.execute(
                """INSERT INTO titles
                   (title, media_type, season_number, release_year, release_month,
                    release_day, runtime_minutes, imdb_id, watch_status,
                    ownership_confirmed, ownership_basis)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?)""",
                (values['title'], values['media_type'], values.get('season_number'),
                 values['release_year'], values.get('release_month'), values.get('release_day'),
                 values.get('runtime_minutes'), values.get('imdb_id'), values['watch_status'],
                 'Added by collection owner'))
            title_id = cursor.lastrowid
            if omdb_movie is not None:
                provenance = {}
                for field in ('title', 'imdb_id', 'runtime_minutes', 'release_year', 'release_month', 'release_day'):
                    if values.get(field) is not None and values[field] == omdb_movie.get(field):
                        provenance[field] = f"OMDb {omdb_movie['imdb_id']}, confirmed by user"
                    elif values.get(field) is not None:
                        provenance[field] = 'Entered manually when adding the title'
                connection.execute('UPDATE titles SET field_sources_json=? WHERE title_id=?',
                                   (json.dumps(provenance, ensure_ascii=False), title_id))
                save_omdb_details(connection, title_id, omdb_movie)
        else:
            provenance = json.loads(previous['field_sources_json'] or '{}')
            for field in TITLE_FIELDS:
                if previous[field] != values.get(field):
                    provenance[field] = 'Updated manually in My Movie Shelf'
            connection.execute(
                """UPDATE titles SET title=?, media_type=?, season_number=?, release_year=?,
                   release_month=?, release_day=?, runtime_minutes=?, imdb_id=?, watch_status=?,
                   field_sources_json=? WHERE title_id=?""",
                (values['title'], values['media_type'], values.get('season_number'),
                 values['release_year'], values.get('release_month'), values.get('release_day'),
                 values.get('runtime_minutes'), values.get('imdb_id'), values['watch_status'],
                 json.dumps(provenance, ensure_ascii=False), title_id))
    return title_id

def save_omdb_details(connection, title_id, parsed):
    """Save available descriptions and ratings inside the caller's transaction."""
    columns = set()
    for row in connection.execute('PRAGMA table_info(titles)'):
        columns.add(row['name'])
    if 'omdb_details_json' not in columns:
        connection.execute('ALTER TABLE titles ADD COLUMN omdb_details_json TEXT')
    current = connection.execute('SELECT omdb_details_json FROM titles WHERE title_id=?', (title_id,)).fetchone()
    details = json.loads(current['omdb_details_json'] or '{}')
    
    details.update(parsed['details'])
    details['retrieved_at'] = datetime.now(timezone.utc).isoformat()
    connection.execute('UPDATE titles SET omdb_details_json=? WHERE title_id=?',
                       (json.dumps(details, ensure_ascii=False), title_id))
    for source, value in parsed['scores'].items():
        connection.execute(
            """INSERT INTO ratings(title_id, rating_source, rating_value, date_checked)
               VALUES (?, ?, ?, ?) ON CONFLICT(title_id, rating_source)
               DO UPDATE SET rating_value=excluded.rating_value, date_checked=excluded.date_checked""",
            (title_id, source, value, date.today().isoformat()))

def save_omdb_movie(session, title_id, parsed, update_runtime=False, update_release=False):
    """Save a reviewed OMDb match while preserving the owner's watch status."""
    connection = session.connection
    current = connection.execute('SELECT * FROM titles WHERE title_id=?', (title_id,)).fetchone()
    if current is None or current['media_type'] != 'movie':
        raise ValueError('Select a movie from the collection for this lookup.')
    values = dict(current)
    values['imdb_id'] = parsed['imdb_id']
    if update_runtime and parsed['runtime_minutes'] is not None:
        values['runtime_minutes'] = parsed['runtime_minutes']
    if update_release and parsed['release_year'] is not None:
        for field in ('release_year', 'release_month', 'release_day'):
            values[field] = parsed[field]
    validate_title(values)
    check_duplicate_title(connection, values, title_id)
    provenance = json.loads(current['field_sources_json'] or '{}')
    for field in ('imdb_id', 'runtime_minutes', 'release_year', 'release_month', 'release_day'):
        if values[field] != current[field]:
            provenance[field] = f"OMDb {parsed['imdb_id']}, confirmed by user"
    session.before_write()
    with connection:
        connection.execute('BEGIN')
        connection.execute(
            """UPDATE titles SET imdb_id=?, runtime_minutes=?, release_year=?,
               release_month=?, release_day=?, field_sources_json=? WHERE title_id=?""",
            (values['imdb_id'], values['runtime_minutes'], values['release_year'],
             values['release_month'], values['release_day'],
             json.dumps(provenance, ensure_ascii=False), title_id))
        save_omdb_details(connection, title_id, parsed)

# OMDb lookup and response processing

class OmdbNotFound(ValueError):
    """A valid request did not identify a movie."""

def get_omdb_key(session):
    key = OMDB_API_KEY.strip()

    if not key or key == "YOUR_ACTUAL_KEY":
        raise ValueError("Set OMDB_API_KEY in your .env file.")

    return key

def request_omdb(api_key, parameters):
    """Make one HTTPS request. Never print an exception containing the secret URL."""
    query = dict(parameters, apikey=api_key, r='json')
    url = 'https://www.omdbapi.com/?' + urlencode(query)
    request = Request(url, headers={'User-Agent': 'MyMovieShelf/1.0'})
    try:
        with urlopen(request, timeout=15) as response:
            payload = response.read(2_000_001)
        if len(payload) > 2_000_000:
            raise ValueError('OMDb returned an unexpectedly large response.')
        data = json.loads(payload.decode('utf-8-sig'))
    except HTTPError as error:
        if error.code in (401, 403):
            raise ValueError('OMDb rejected the API key or access. Check its activation and value.') from None
        if error.code == 429:
            raise ValueError('OMDb request limit reached. Try again later.') from None
        raise ValueError(f'OMDb returned an HTTP error ({error.code}). Try again later.') from None
    except (URLError, TimeoutError, OSError):
        raise ValueError('Could not reach OMDb. Check your internet connection and try again.') from None
    except (json.JSONDecodeError, UnicodeError):
        raise ValueError('OMDb returned unreadable data. Nothing has been saved.') from None
    if not isinstance(data, dict):
        raise ValueError('OMDb returned an unexpected response. Nothing has been saved.')
    if data.get('Response') != 'True':
        message = str(data.get('Error', '')).casefold()
        if 'not found' in message or 'too many results' in message:
            raise OmdbNotFound('No matching movie found. Try a different title or IMDb ID.')
        if 'key' in message or 'limit' in message:
            raise ValueError('OMDb rejected the key or its daily request limit has been reached.')
        raise ValueError('OMDb could not complete this request. Nothing has been saved.')
    return data

def optional_api_text(value):
    if not isinstance(value, str) or not value.strip() or value.strip().casefold() == 'n/a':
        return None
    return value.strip()

def omdb_number(value, maximum):
    text = optional_api_text(value)
    if text is None:
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    return number if 0 <= number <= maximum else None

def parse_omdb_movie(data):
    """Convert OMDb text fields into numbers, dates, and separate rating values."""
    if data.get('Response') != 'True' or data.get('Type') != 'movie':
        raise ValueError('This OMDb result is not a movie. Its classification will not be changed.')
    imdb_id = optional_api_text(data.get('imdbID'))
    name = optional_api_text(data.get('Title'))
    if not name or not imdb_id or not re.fullmatch(r'tt\d{7,}', imdb_id):
        raise ValueError('OMDb did not return a usable movie title and IMDb ID.')
    year_text = optional_api_text(data.get('Year')) or ''
    year = None
    if re.fullmatch(r'\d{4}', year_text):
        year = int(year_text)
    if year is not None and not 1 <= year <= 9999:
        year = None
    runtime_text = optional_api_text(data.get('Runtime')) or ''
    match = re.fullmatch(r'(\d+)\s+min', runtime_text)
    runtime = None
    if match and int(match.group(1)) > 0:
        runtime = int(match.group(1))
    released = None
    text = optional_api_text(data.get('Released')) or ''
    match = re.fullmatch(r'(\d{1,2}) ([A-Za-z]{3}) (\d{4})', text)
    months = {name: i for i, name in enumerate(('jan','feb','mar','apr','may','jun',
                                               'jul','aug','sep','oct','nov','dec'), 1)}
    if match:
        try:
            released = date(int(match.group(3)), months[match.group(2).casefold()], int(match.group(1)))
        except (KeyError, ValueError):
            pass
    if year is None and released is not None:
        year = released.year

    month = None
    day = None
    if released is not None and released.year == year:
        month = released.month
        day = released.day
    scores = {}
    imdb = omdb_number(data.get('imdbRating'), 10)
    if imdb is not None:
        scores['IMDb'] = imdb
    sources = data.get('Ratings', [])
    if isinstance(sources, list):
        for rating in sources:
            if not isinstance(rating, dict):
                continue
            value = optional_api_text(rating.get('Value')) or ''
            if rating.get('Source') == 'Rotten Tomatoes' and re.fullmatch(r'\d+(?:\.\d+)?%', value):
                score = omdb_number(value[:-1], 100)
                if score is not None:
                    scores['Rotten Tomatoes'] = score
    fields = ('Title','Year','Released','Runtime','Rated','Genre','Director','Writer','Actors',
              'Plot','Language','Country','Awards','Poster')
    details = {}
    for field in fields:
        value = optional_api_text(data.get(field))
        if value is not None:
            details[field] = value
    return {'imdb_id': imdb_id, 'title': name, 'release_year': year,
            'release_month': month, 'release_day': day,
            'runtime_minutes': runtime, 'scores': scores, 'details': details}

def search_omdb_movie(api_key, default_title):
    term = text_input('Search OMDb title, or enter an IMDb ID', default_title, required=True)
    if re.fullmatch(r'tt\d{7,}', term):
        return request_omdb(api_key, {'i': term, 'plot': 'full'})
    page = 1
    while True:
        data = request_omdb(api_key, {'s': term, 'type': 'movie', 'page': page})
        results = data.get('Search')
        if not isinstance(results, list) or not results:
            raise OmdbNotFound('No search results. Your collection was left unchanged.')
        print(f'\nOMDb search results, page {page}')
        for number, result in enumerate(results, 1):
            print(f"{number}. {result.get('Title', 'Unknown')} ({result.get('Year', 'Unknown')})"
                  f" | {result.get('imdbID', 'Unknown')}")
        try:
            more = page < 100 and page * 10 < int(data.get('totalResults', 0))
        except (TypeError, ValueError):
            more = False
        while True:
            answer = ask('Choose a result number, N for more, or Enter to cancel: ').casefold()
            if not answer:
                raise CancelAction
            if answer == 'n' and more:
                page += 1
                break
            if answer.isdigit() and 1 <= int(answer) <= len(results):
                identifier = results[int(answer) - 1].get('imdbID', '')
                if not re.fullmatch(r'tt\d{7,}', str(identifier)):
                    raise ValueError('That search result has no usable IMDb ID.')
                return request_omdb(api_key, {'i': identifier, 'plot': 'full'})
            print('Choose a displayed result number' + (', N for more,' if more else '') + ' or Enter.')

def lookup_omdb_movie(api_key, title, year=None, imdb_id=None):
    """Try a saved ID or title/year, then offer a broader search if needed."""
    parameters = {'plot': 'full'}
    if imdb_id:
        parameters['i'] = imdb_id
    else:
        parameters['t'] = title
        parameters['type'] = 'movie'
        if year is not None:
            parameters['y'] = year
    try:
        return request_omdb(api_key, parameters)
    except OmdbNotFound:
        print('No exact match found.')
        if not yes_no('Search OMDb by another title or IMDb ID?'):
            raise OmdbNotFound('No movie selected.')
        return search_omdb_movie(api_key, title)

def review_omdb_match(api_key, data, current=None, old_scores=None):
    """Show a match for confirmation; return its parsed fields or None."""
    if old_scores is None:
        old_scores = {}
    while True:
        parsed = parse_omdb_movie(data)
        if current is not None:
            print(f"\nYour record: {current['title']} ({current['release_year']})")
            print('Current runtime:', shown(current['runtime_minutes'], ' minutes'))
            print('Current release date:', release_text(current))
        print(f"\nOMDb match: {parsed['title']} ({shown(parsed['release_year'])}) | {parsed['imdb_id']}")
        print('OMDb runtime:', shown(parsed['runtime_minutes'], ' minutes'))
        print('OMDb release date:', parsed['details'].get('Released', 'Unknown'))
        for field in ('Director', 'Actors', 'Genre', 'Plot'):
            print(field + ':', parsed['details'].get(field, 'Unknown'))
        for source in ('IMDb', 'Rotten Tomatoes'):
            scale = '/10' if source == 'IMDb' else '%'
            if current is not None:
                print(source + ': current ' + shown(old_scores.get(source), scale)
                      + ' | OMDb ' + shown(parsed['scores'].get(source), scale))
            else:
                print(source + ':', shown(parsed['scores'].get(source), scale))
        answer = ask('C to use this match, S to search again, or B to go back: ').casefold()
        if not answer or answer == 'b':
            return None
        if answer == 'c':
            return parsed
        if answer == 's':
            data = search_omdb_movie(api_key, parsed['title'])
        else:
            print('Choose C, S, or B.')


# Collection menus and title details

def show_details(connection, title_id):
    title = connection.execute('SELECT * FROM titles WHERE title_id=?', (title_id,)).fetchone()
    if not title:
        raise ValueError('Title not found.')
    print(f"\nID {title_id}: {title['title']} ({title['release_year']})")
    print(f"Type: {MEDIA_TYPES[title['media_type']]} | Watch status: {status_text(title['watch_status'])}")
    print('Runtime:', shown(title['runtime_minutes'], ' minutes'))
    release = str(title['release_year'])
    if title['release_month'] is not None:
        release += f"-{title['release_month']:02d}"
    if title['release_day'] is not None:
        release += f"-{title['release_day']:02d}"
    if title['release_month'] is None:
        print('Release year:', release)
    elif title['release_day'] is None:
        print('Release month/year:', release)
    else:
        print('Release date:', release)
    if title['media_type'] == 'tv':
        print('Season:', shown(title['season_number']))
    print('IMDb ID:', shown(title['imdb_id']))
    ratings = dict(connection.execute('SELECT rating_source,rating_value FROM ratings WHERE title_id=?', (title_id,)))
    print('IMDb:', shown(ratings.get('IMDb'), '/10'), '| Rotten Tomatoes:',
          shown(ratings.get('Rotten Tomatoes'), '%'))
    show_omdb_details(title)
    if title['media_type'] != 'movie':
        print('This title is excluded from movie selection.')

def show_omdb_details(title):
    if 'omdb_details_json' not in title.keys() or not title['omdb_details_json']:
        return
    details = json.loads(title['omdb_details_json'])
    print('\nSaved OMDb information')
    print('OMDb title/year:', details.get('Title','Unknown'), '(' + details.get('Year','Unknown') + ')')
    for field in ('Rated','Genre','Director','Writer','Actors','Plot','Language','Country'):
        if details.get(field):
            print(f'{field}: {details[field]}')
    print('Last OMDb retrieval:', details.get('retrieved_at','Unknown'))
    print('Movie data: OMDb API (omdbapi.com), CC BY-NC 4.0. Not affiliated with IMDb.')

def select_title(connection, action='view its details'):
    term = ask(f'\nEnter all or part of a collection title to {action}, press Enter to browse, or type B to go back: ')
    if term.casefold() == 'b':
        return None
    rows = connection.execute('''SELECT title_id,title,release_year,media_type,watch_status FROM titles
        WHERE instr(casefold(title),casefold(?)) > 0 ORDER BY title COLLATE NOCASE,release_year,title_id''',
        (term,)).fetchall()
    if not rows:
        print('No titles found.')
        return None
    page = 0
    ids = {row['title_id'] for row in rows}
    while True:
        start = page * PAGE_SIZE
        print(f'\nResults {start + 1}-{min(start + PAGE_SIZE, len(rows))} of {len(rows)}')
        print('   ID | Title (year) | Type | Watch status')
        for row in rows[start:start + PAGE_SIZE]:
            print(f"{row['title_id']:>5} | {row['title']} ({row['release_year']})"
                  f" | {MEDIA_TYPES[row['media_type']]} | {status_text(row['watch_status'])}")
        example = rows[start]
        print(f'\nTo {action}, type its ID from the LEFT column and press Enter.')
        print(f"Example: type {example['title_id']} to select {example['title']} ({example['release_year']}).")
        commands = ['B = Back to main menu']
        if start + PAGE_SIZE < len(rows):
            commands.append('N = Next page')
        if page:
            commands.append('P = Previous page')
        print(' | '.join(commands))
        answer = ask('Your choice (title ID or a letter listed above): ').casefold()
        if not answer or answer == 'b':
            return None
        if answer == 'n' and start + PAGE_SIZE < len(rows):
            page += 1
        elif answer == 'p' and page:
            page -= 1
        elif answer.isdigit() and int(answer) in ids:
            return int(answer)
        else:
            print('Type the ID from the left column to select a title, or B to go back.')

def title_form(current=None, omdb_linked=False):
    """Collect title details, using current or OMDb values as defaults."""
    old = dict(current) if current else {}
    print('Enter keeps the shown value. A dash (-) clears an optional field. :cancel returns without saving.')
    values = {}
    values['title'] = text_input('Title', old.get('title'), required=True)
    values['release_year'] = integer_input('Release year', old.get('release_year'), True, 9999)
    if omdb_linked:
        values['media_type'] = 'movie'
    else:
        values['media_type'] = choice_input('Media type', MEDIA_TYPES, old.get('media_type', 'movie'))
    values['season_number'] = None
    if values['media_type'] == 'tv':
        values['season_number'] = integer_input('Season number (optional)', old.get('season_number'))
    values['release_month'] = integer_input('Release month (optional)', old.get('release_month'), maximum=12)
    values['release_day'] = None
    if values['release_month'] is not None:
        values['release_day'] = integer_input('Release day (optional)', old.get('release_day'), maximum=31)
    values['runtime_minutes'] = integer_input('Runtime in minutes (optional)', old.get('runtime_minutes'))
    if omdb_linked:
        values['imdb_id'] = old['imdb_id']
    else:
        values['imdb_id'] = text_input('IMDb ID (optional)', old.get('imdb_id'))
    values['watch_status'] = choice_input('Watch status', STATUSES, old.get('watch_status', 'unwatched'))
    return values

def search_action(session):
    title_id = select_title(session.connection)
    if title_id is not None:
        show_details(session.connection, title_id)

def add_action(session):
    """Add an owned title manually or prefill it from a reviewed OMDb match."""
    print('\nAdd an owned title. Type :cancel at any prompt to return without saving.')
    defaults = {}
    parsed = None
    if yes_no('Look up movie details and ratings in OMDb?', default=True):
        defaults['title'] = text_input('Movie title', required=True)
        defaults['release_year'] = integer_input('Release year (optional)', maximum=9999)
        try:
            key = get_omdb_key(session)
            data = lookup_omdb_movie(key, defaults['title'], defaults['release_year'])
            reviewed = review_omdb_match(key, data)
            if reviewed is None:
                return
            parsed = reviewed
            defaults.update(parsed)
        except ValueError as error:
            print(error)
            if not yes_no('Continue with manual entry?'):
                return

    values = title_form(defaults, omdb_linked=parsed is not None)
    print(f"\nReady to add: {values['title']} ({values['release_year']})")
    print('Runtime:', shown(values['runtime_minutes'], ' minutes'))
    print('Watch status:', STATUSES[values['watch_status']])
    if parsed is not None:
        print('IMDb:', shown(parsed['scores'].get('IMDb'), '/10'), '| Rotten Tomatoes:',
              shown(parsed['scores'].get('Rotten Tomatoes'), '%'))
    if not yes_no('Save this title?'):
        print('Nothing was saved.')
        return
    title_id = save_title(session, values, omdb_movie=parsed)
    print(f'Title saved as ID {title_id}.')
    show_details(session.connection, title_id)

def edit_action(session):
    title_id = select_title(session.connection, action='edit its details')
    if title_id is None:
        return
    current = session.connection.execute('SELECT * FROM titles WHERE title_id=?', (title_id,)).fetchone()
    save_title(session, title_form(current), title_id)
    print('Title details saved.')

def watch_action(session):
    title_id = select_title(session.connection, action='update its watch status')
    if title_id is None:
        return
    values = dict(session.connection.execute('SELECT * FROM titles WHERE title_id=?', (title_id,)).fetchone())
    values['watch_status'] = choice_input('New watch status', STATUSES, values['watch_status'])
    save_title(session, values, title_id)
    print('Watch status saved.')

def summary_action(session):
    connection = session.connection
    print('\nCollection summary')
    for row in connection.execute('SELECT media_type,count(*) AS total FROM titles GROUP BY media_type'):
        print(f"{MEDIA_TYPES[row['media_type']]}: {row['total']}")
    for row in connection.execute('SELECT watch_status,count(*) AS total FROM titles GROUP BY watch_status'):
        print(f"{status_text(row['watch_status'])}: {row['total']}")
    missing = connection.execute('SELECT count(*) FROM titles WHERE runtime_minutes IS NULL').fetchone()[0]
    print(f'Titles with unknown runtime: {missing}')

def omdb_action(session):
    """Refresh a saved movie after the owner reviews the proposed changes."""
    title_id = select_title(session.connection, action='look it up in OMDb')
    if title_id is None:
        return
    current = session.connection.execute('SELECT * FROM titles WHERE title_id=?', (title_id,)).fetchone()
    if current['media_type'] != 'movie':
        print('OMDb movie updates apply to movies. Use option 4 to edit TV or bonus titles.')
        return
    key = get_omdb_key(session)
    data = lookup_omdb_movie(key, current['title'], current['release_year'], current['imdb_id'])
    old_scores = dict(session.connection.execute(
        'SELECT rating_source, rating_value FROM ratings WHERE title_id=?', (title_id,)))
    parsed = review_omdb_match(key, data, current, old_scores)
    if parsed is None:
        return
    update_runtime = False
    if parsed['runtime_minutes'] is not None and parsed['runtime_minutes'] != current['runtime_minutes']:
        update_runtime = yes_no('Replace the saved runtime with the OMDb runtime?')
    update_release = False
    if parsed['release_year'] is not None and release_text(parsed) != release_text(current):
        update_release = yes_no(f'Replace release date {release_text(current)} with {release_text(parsed)}?')
    proposed = dict(current)
    if update_runtime:
        proposed['runtime_minutes'] = parsed['runtime_minutes']
    if update_release:
        for field in ('release_year', 'release_month', 'release_day'):
            proposed[field] = parsed[field]
    print('\nReady to save the IMDb link, descriptions, and available ratings.')
    print('Runtime:', shown(proposed['runtime_minutes'], ' minutes'))
    print('Release date:', release_text(proposed))
    print('Unavailable scores keep their saved values. Watch status stays unchanged.')
    if not yes_no('Save these updates?'):
        print('Nothing was saved.')
        return
    save_omdb_movie(session, title_id, parsed, update_runtime, update_release)
    print('OMDb information saved.')
    show_details(session.connection, title_id)

# Movie picker and rating filters

def rating_filter_input(source, maximum):
    """Return an optional (comparison, cutoff) pair from the user's choices."""
    choices = {'none': 'No restriction', 'above': 'Above', 'below': 'Below'}
    comparison = choice_input(source + ' filter', choices, 'none')
    if comparison == 'none':
        return None
    while True:
        answer = ask(f'{source} cutoff (0 to {maximum}): ')
        try:
            cutoff = float(answer)
            if not 0 <= cutoff <= maximum:
                raise ValueError
            return comparison, cutoff
        except ValueError:
            print(f'Enter a number from 0 to {maximum}.')

def validate_rating_filter(condition, maximum):
    if condition is None:
        return
    comparison, cutoff = condition
    if comparison not in ('above', 'below') or type(cutoff) not in (int, float):
        raise ValueError('Choose above or below with a numeric cutoff.')
    if not 0 <= cutoff <= maximum:
        raise ValueError(f'The rating cutoff must be from 0 to {maximum}.')

def rating_matches(value, condition):
    """Missing ratings cannot satisfy an active rating condition."""
    if condition is None:
        return True
    if value is None:
        return False
    comparison, cutoff = condition
    if comparison == 'above':
        return value > cutoff
    return value < cutoff

def matches_rating_filters(movie, imdb_filter, rt_filter, rating_mode):
    """Combine only the rating conditions the user actually selected."""
    imdb_match = rating_matches(movie['imdb_rating'], imdb_filter)
    rt_match = rating_matches(movie['rotten_tomatoes_rating'], rt_filter)
    if imdb_filter is not None and rt_filter is not None:
        if rating_mode == 'or':
            return imdb_match or rt_match
        return imdb_match and rt_match
    if imdb_filter is not None:
        return imdb_match
    if rt_filter is not None:
        return rt_match
    return True

def rating_filter_description(source, condition):
    if condition is None:
        return source + ': no restriction'
    comparison, cutoff = condition
    suffix = '/10' if source == 'IMDb' else '%'
    return f'{source}: {comparison} {cutoff:g}{suffix}'

def find_movies(connection, max_minutes, decades=None, statuses=None,
                imdb_filter=None, rt_filter=None, rating_mode="and"):
    """Return one row per owned movie, using its longest recorded version that fits.

    If no physical copies are recorded, use the title runtime. If copies exist,
    consider each recorded copy, falling back to the title runtime only when that
    copy has no override. Unknown runtimes never count as zero or as a timed match.
    """
    positive_integer(max_minutes, 'Maximum minutes', optional=False)
    if decades is not None:
        if not decades or any(type(d) is not int or d < 0 or d > 9990 or d % 10 for d in decades):
            raise ValueError('Choose decades such as 1980 and 1990, or all decades.')
    if statuses is not None and (not statuses or any(status not in STATUSES for status in statuses)):
        raise ValueError('Choose listed watch statuses or all statuses.')
    validate_rating_filter(imdb_filter, 10)
    validate_rating_filter(rt_filter, 100)
    if rating_mode not in ('and', 'or'):
        raise ValueError('Choose both or either for the rating conditions.')
    conditions = ["t.media_type='movie'", 't.ownership_confirmed=1',
                  'COALESCE(c.runtime_override_minutes,t.runtime_minutes) <= ?']
    parameters = [max_minutes]
    if decades is not None:
        values = sorted(set(decades))
        conditions.append('(t.release_year / 10) * 10 IN (' + ','.join('?' for _ in values) + ')')
        parameters.extend(values)
    if statuses is not None:
        values = sorted(set(statuses))
        conditions.append('t.watch_status IN (' + ','.join('?' for _ in values) + ')')
        parameters.extend(values)
    sql = '''SELECT t.title_id,t.title,t.release_year,t.watch_status,
                    COALESCE(c.runtime_override_minutes,t.runtime_minutes) AS playback_minutes,
                    c.copy_id,c.format,c.edition,
                    imdb.rating_value AS imdb_rating,rt.rating_value AS rotten_tomatoes_rating
             FROM titles AS t
             LEFT JOIN copies AS c ON c.title_id=t.title_id
             LEFT JOIN ratings AS imdb ON imdb.title_id=t.title_id AND imdb.rating_source='IMDb'
             LEFT JOIN ratings AS rt ON rt.title_id=t.title_id AND rt.rating_source='Rotten Tomatoes'
             WHERE ''' + ' AND '.join(conditions) + '''
             ORDER BY playback_minutes DESC,t.title COLLATE NOCASE,t.release_year,t.title_id,c.copy_id'''

    unique = {}
    for row in connection.execute(sql, parameters):
        movie = dict(row)
        if movie['title_id'] in unique:
            continue
        if matches_rating_filters(movie, imdb_filter, rt_filter, rating_mode):
            unique[movie['title_id']] = movie
    return list(unique.values())

def parse_decades(answer, available):
    if not answer or answer.casefold() == 'all':
        return None
    parts = [part.strip().casefold() for part in answer.split(',')]
    decades = set()
    for part in parts:
        if not re.fullmatch(r'\d{1,4}s?', part):
            raise ValueError('Use comma-separated decades, such as 1980s,1990s, or all.')
        decades.add(int(part.removesuffix('s')))
    if not decades <= set(available):
        raise ValueError('Choose from the decades displayed above. Use 1980, not 1985.')
    return decades

def parse_statuses(answer):
    if not answer or answer.casefold() == 'all':
        return None
    keys = list(STATUSES)
    labels = {label.casefold(): key for key, label in STATUSES.items()}
    chosen = set()
    for part in answer.casefold().split(','):
        part = part.strip()
        if part.isdigit() and 1 <= int(part) <= len(keys):
            chosen.add(keys[int(part) - 1])
        elif part in labels:
            chosen.add(labels[part])
        elif part in STATUSES:
            chosen.add(part)
        else:
            raise ValueError('Use listed numbers separated by commas, such as 1,2, or all.')
    return chosen

def random_movie(movies, previous_id=None):
    """Choose equally among matching titles, avoiding an immediate repeat."""
    if not movies:
        return None
    pool = []
    for movie in movies:
        if movie['title_id'] != previous_id:
            pool.append(movie)
    if not pool:
        pool = movies
    return random.choice(pool)

def show_movie_choice(connection, movie, random_pick=False):
    print('\nRandom pick:' if random_pick else '\nSelected movie:')
    print(f"{movie['title']} ({movie['release_year']}) | {movie['playback_minutes']} minutes")
    print('Watch status has not been changed.')
    show_details(connection, movie['title_id'])

def selector_action(session):
    connection = session.connection
    print('\nFind a movie to watch. :cancel returns to the main menu.')
    max_minutes = integer_input('Maximum minutes (inclusive)', required=True)
    available = [row[0] for row in connection.execute('''SELECT DISTINCT (release_year / 10) * 10
        FROM titles WHERE media_type='movie' AND ownership_confirmed=1 ORDER BY 1''')]
    if not available:
        print('No owned movies are in the collection yet.')
        return
    print('Available decades:', ', '.join(f'{decade}s' for decade in available))
    while True:
        try:
            decades = parse_decades(ask('Decades (for example 1980s,1990s; Enter for all): '), available)
            break
        except ValueError as error:
            print(error)
    print('Watch statuses: ' + ', '.join(f'{i}. {label}' for i, label in enumerate(STATUSES.values(), 1)))
    while True:
        try:
            statuses = parse_statuses(ask('Statuses (for example 1,2; Enter for all): '))
            break
        except ValueError as error:
            print(error)
    imdb_filter = rating_filter_input('IMDb', 10)
    rt_filter = rating_filter_input('Rotten Tomatoes', 100)
    rating_mode = 'and'
    if imdb_filter is not None and rt_filter is not None:
        rating_mode = choice_input('Match rating conditions',
                                   {'and': 'Both conditions (AND)', 'or': 'Either condition (OR)'}, 'and')
    movies = find_movies(connection, max_minutes, decades, statuses, imdb_filter, rt_filter, rating_mode)
    print(f'\nFilters: up to {max_minutes} minutes | Decades: '
          + (', '.join(f'{d}s' for d in sorted(decades)) if decades else 'All')
          + ' | Statuses: '
          + (', '.join(STATUSES[s] for s in STATUSES if s in statuses) if statuses else 'All'))
    print(rating_filter_description('IMDb', imdb_filter))
    print(rating_filter_description('Rotten Tomatoes', rt_filter))
    if imdb_filter is not None and rt_filter is not None:
        print('Rating match:', 'Both conditions' if rating_mode == 'and' else 'Either condition')
    print('TV and bonus content are excluded.')
    if not movies:
        print('No matching movies. Try a longer time limit or broader filters.')
        return
    print('Each title appears once, using its longest known version within the time limit.')
    print('Each matching title has an equal chance of being picked; Pick again avoids an immediate repeat.')
    by_id = {}
    for movie in movies:
        by_id[movie['title_id']] = movie
    page, previous_random = 0, None
    while True:
        start = page * PAGE_SIZE
        print(f'\nMatching movies {start + 1}-{min(start + PAGE_SIZE, len(movies))} of {len(movies)}'
              ' | Runtime, longest first')
        for movie in movies[start:start + PAGE_SIZE]:
            print(f"{movie['title_id']:>5} | {movie['title']} ({movie['release_year']})"
                  f" | {movie['playback_minutes']} min | {status_text(movie['watch_status'])}"
                  f" | IMDb {shown(movie['imdb_rating'], '/10')}"
                  f" | RT {shown(movie['rotten_tomatoes_rating'], '%')}")
        answer = ask('Title ID for details, R random/pick again, N next, P previous, Enter to return: ').casefold()
        if not answer:
            return
        if answer == 'n' and start + PAGE_SIZE < len(movies):
            page += 1
        elif answer == 'p' and page:
            page -= 1
        elif answer == 'r':
            selected = random_movie(movies, previous_random)
            previous_random = selected['title_id']
            show_movie_choice(connection, selected, random_pick=True)
            if len(movies) == 1:
                print('Only one movie matches these filters.')
        elif answer.isdigit() and int(answer) in by_id:
            show_movie_choice(connection, by_id[int(answer)])
        else:
            print('Choose a matching title ID, R, an available page, or Enter to return.')

# Collection charts

def collection_chart_data(connection):
    """Count owned movie titles by status and numeric title runtime."""
    statuses = {'watched': 0, 'started': 0, 'unwatched': 0, 'needs_review': 0}
    ranges = {'Under 60': 0, '60–89': 0, '90–119': 0, '120–149': 0, '150+': 0}
    missing_runtime = 0
    total = 0
    rows = connection.execute(
        "SELECT watch_status, runtime_minutes FROM titles "
        "WHERE media_type='movie' AND ownership_confirmed=1")
    for movie in rows:
        total += 1
        statuses[movie['watch_status']] += 1
        runtime = movie['runtime_minutes']
        if runtime is None:
            missing_runtime += 1
        elif runtime < 60:
            ranges['Under 60'] += 1
        elif runtime < 90:
            ranges['60–89'] += 1
        elif runtime < 120:
            ranges['90–119'] += 1
        elif runtime < 150:
            ranges['120–149'] += 1
        else:
            ranges['150+'] += 1
    return statuses, ranges, missing_runtime, total

def create_watch_chart(plt, statuses, total, output):
    """Draw and save the watched/started/unwatched/unknown pie chart."""
    figure, axes = plt.subplots(figsize=(9, 6))
    colors = {'watched': '#3b82f6', 'started': '#facc15',
              'unwatched': '#e5e7eb', 'needs_review': '#9ca3af'}
    values = []
    selected_colors = []
    legend_labels = []
    for status, count in statuses.items():
        if count > 0:
            values.append(count)
            selected_colors.append(colors[status])
            legend_labels.append(f'{STATUSES[status]}: {count:,}')
    if total > 0:
        wedges, labels, percentages = axes.pie(
            values, colors=selected_colors, autopct='%1.1f%%', startangle=90,
            pctdistance=0.78, wedgeprops={'edgecolor': 'white', 'linewidth': 1.5})
        axes.legend(wedges, legend_labels, loc='center left', bbox_to_anchor=(1, 0.5),
                    frameon=False)
        axes.axis('equal')
    else:
        axes.text(0.5, 0.5, 'No owned movies in the collection yet.',
                  ha='center', va='center', transform=axes.transAxes)
        axes.axis('off')
    axes.set_title('Movie viewing progress', fontsize=16, pad=18)
    figure.text(0.5, 0.025, f'{total:,} owned movie titles • TV and bonus content excluded',
                ha='center', fontsize=10)
    figure.tight_layout(rect=(0, 0.06, 1, 1))
    try:
        figure.savefig(output, dpi=160, facecolor='white')
    except OSError:
        plt.close(figure)
        raise
    return figure

def create_runtime_chart(plt, ranges, missing_runtime, total, output):
    """Draw and save runtime ranges; report missing values separately."""
    figure, axes = plt.subplots(figsize=(9, 6))
    bars = axes.bar(list(ranges), list(ranges.values()), color='#3b82f6', width=0.65)
    for bar, count in zip(bars, ranges.values()):
        axes.annotate(str(count), (bar.get_x() + bar.get_width() / 2, count),
                      xytext=(0, 5), textcoords='offset points', ha='center')
    maximum = max(ranges.values())
    axes.set_ylim(0, max(1, maximum * 1.18))
    axes.set_title('Movie runtimes', fontsize=16, pad=18)
    axes.set_xlabel('Title runtime (minutes)', labelpad=10)
    axes.set_ylabel('Number of movie titles')
    # Counts are whole numbers, so avoid fractional tick labels on small collections.
    from matplotlib.ticker import MaxNLocator
    axes.yaxis.set_major_locator(MaxNLocator(integer=True))
    axes.set_axisbelow(True)
    axes.grid(axis='y', alpha=0.2)
    axes.spines['top'].set_visible(False)
    axes.spines['right'].set_visible(False)
    known = total - missing_runtime
    if known == 0:
        axes.text(0.5, 0.5, 'No known movie runtimes to group.',
                  ha='center', va='center', transform=axes.transAxes)
    figure.text(0.5, 0.035,
                f'{known:,} movies with known runtimes • {missing_runtime:,} unknown runtimes excluded',
                ha='center', fontsize=10)
    figure.text(0.5, 0.01, 'Each owned movie title counted once • TV and bonus content excluded',
                ha='center', fontsize=9, color='#4b5563')
    figure.tight_layout(rect=(0, 0.085, 1, 1))
    try:
        figure.savefig(output, dpi=160, facecolor='white')
    except OSError:
        plt.close(figure)
        raise
    return figure

def charts_action(session):
    """Generate charts from current saved data without modifying the database."""
    try:
        import matplotlib.pyplot as plt
    except ImportError:
        print('Charts need Matplotlib. Exit the app and run: python -m pip install matplotlib')
        return
    while True:
        print('\nCollection charts')
        print('1. Watch-status pie chart')
        print('2. Runtime-range bar chart')
        print('B. Back to main menu')
        answer = ask('Choose a chart: ').casefold()
        if not answer or answer == 'b':
            return
        if answer not in ('1', '2'):
            print('Choose 1, 2, or B.')
            continue
        # Read again for each chart so it reflects the latest saved collection.
        statuses, ranges, missing, total = collection_chart_data(session.connection)
        folder = PROJECT_FOLDER / 'charts'
        folder.mkdir(parents=True, exist_ok=True)
        if answer == '1':
            output = folder / 'watch_status.png'
            figure = create_watch_chart(plt, statuses, total, output)
        else:
            output = folder / 'runtime_ranges.png'
            figure = create_runtime_chart(plt, ranges, missing, total, output)
        print(f'Chart saved to: {output}')
        print('Close the chart window to return to the chart menu.')
        try:
            plt.show()
        finally:
            plt.close(figure)

# Main program

def main():
    """Open the collection, run the menu, and close the database on exit."""
    try:
        connection = open_database(DATABASE)
    except (ValueError, sqlite3.Error, OSError) as error:
        print(f'Could not open My Movie Shelf: {error}')
        return 1
    session = Session(connection, DATABASE)
    try:
        print('Welcome to My Movie Shelf.')
        while True:
            print('\n1. Search and view titles')
            print('2. Add an owned title')
            print('3. Update watch status')
            print('4. Edit title details')
            print('7. Collection summary')
            print('8. Find a movie to watch')
            print('9. Look up or refresh a movie with OMDb')
            print('10. View collection charts')
            print('0. Exit')
            try:
                answer = ask('Choose an option: ')
                if answer == '0':
                    print('Goodbye. Saved changes will be here next time.')
                    return 0
                elif answer == '1':
                    search_action(session)
                elif answer == '2':
                    add_action(session)
                elif answer == '3':
                    watch_action(session)
                elif answer == '4':
                    edit_action(session)
                elif answer == '7':
                    summary_action(session)
                elif answer == '8':
                    selector_action(session)
                elif answer == '9':
                    omdb_action(session)
                elif answer == '10':
                    charts_action(session)
                else:
                    print('Choose one of the displayed menu numbers.')
            except CancelAction:
                print('Returned to menu without saving this form.')
            except (ValueError, sqlite3.Error, OSError) as error:
                print(f'Could not complete that action: {error}')
                print('Please try again. :cancel returns to the menu.')
    except (EOFError, KeyboardInterrupt):
        print('\nMy Movie Shelf closed. Completed saves are preserved.')
        return 0
    finally:
        connection.close()

if __name__ == '__main__':
    sys.exit(main())