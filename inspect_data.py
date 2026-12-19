from pathlib import Path
import openpyxl
import re
import json

def get_watch_status(cell):
    if cell.fill.patternType is None:
        return "unwatched"

    if cell.fill.patternType == "solid":
        color = cell.fill.fgColor

        if color.type == "rgb":
            if color.rgb == "FF00B0F0":
                return "watched"
            if color.rgb == "FFFFC000":
                return "started"

        if color.type == "theme" and color.theme == 7:
            return "started"

    return "needs_review"

def parse_release_date(value):
    text = str(value).strip()

    corrections = {
        "July1986": "July/1986",
        "Ocr/2011": "Oct/2011",
        "Sep2012": "Sep/2012"
    }
    text = corrections.get(text, text)

    if text.isdigit() and len(text) == 4:
        return int(text), None

    months = {
        "jan": 1, "feb": 2, "mar": 3,
        "apr": 4, "may": 5, "jun": 6,
        "jul": 7, "aug": 8, "sep": 9,
        "oct": 10, "nov": 11, "dec": 12
    }

    parts = text.split("/")
    if len(parts) != 2:
        raise ValueError(f"Unrecognized release date: {value!r}")

    month_text, year_text = parts
    month = months.get(month_text.strip().lower()[:3])
    year_text = year_text.strip()

    if month is None or not (
        year_text.isdigit() and len(year_text) == 4
    ):
        raise ValueError(f"Unrecognized release date: {value!r}")

    return int(year_text), month

def clean_title(cell):
    title_corrections = {
        "Watched": {
            "B1163": "11-11-11",
            "B1164": "12-12-12"
        },
        "ABC": {
            "B5": "11-11-11",
            "B6": "12-12-12"
        }
    }

    sheet_corrections = title_corrections.get(
        cell.parent.title, {}
    )

    if cell.coordinate in sheet_corrections:
        return sheet_corrections[cell.coordinate]

    value = cell.value

    if value is None:
        return None

    if not isinstance(value, (str, int)):
        raise ValueError(
            f"Unexpected title type at {cell.coordinate}: {value!r}"
        )

    return " ".join(str(value).split())

def get_season_number(title):
    match = re.search(r"\bseason\s+(\d+)\b", title, re.IGNORECASE)

    if match:
        return int(match.group(1))

    return None

def get_media_type(title):
    tv_titles = {
        "storm of the century",
        "the haunting of bly manor",
        "the haunting of hill house",
        "11.22.63",
        "rose red",
        "stephen king's the shining",
        "damien: the series",
        "dexter: new blood",
        "friday the 13th: the series",
        "friday the 13th: the series 3",
        "nightmares & dreamscapes",
        "the outsider",
        "the stand",
        "the twilight zone"
    }

    name = title.casefold()

    if get_season_number(title) is not None:
        return "tv"

    if name.startswith(("american horror story:", "channel zero:")):
        return "tv"

    if name in tv_titles:
        return "tv"

    return "movie"

def make_title_key(title, year):
    name = title.casefold().strip()

    # Remove a parenthesized year matching the year column.
    name = name.replace(f"({year})", "")
    name = " ".join(name.split())

    # Move a trailing article to the front.
    for article in ("the", "a", "an"):
        suffix = f", {article}"

        if name.endswith(suffix):
            name = article + " " + name[:-len(suffix)]
            break

        return " ".join(name.split()), year

PROJECT_FOLDER = Path(__file__).resolve().parent
DATA_FILE = PROJECT_FOLDER / "data" / "original" / "Complete Horror Movie List.xlsx"

workbook = openpyxl.load_workbook(DATA_FILE)

sheet = workbook["Watched"]

color_counts = {}

for row_number in range(2, sheet.max_row + 1):
    title = sheet.cell(row=row_number, column=2).value

    if title is None or not str(title).strip():
        continue

    status_cell = sheet.cell(row=row_number, column=5)
    color = status_cell.fill.fgColor

    color_key = (
        status_cell.fill.patternType,
        color.type,
        color.index,
        color.tint
    )

    color_counts[color_key] = color_counts.get(color_key, 0) + 1

print("Fill styles and number of title rows:")
for color_key, count in color_counts.items():
    print(f"{color_key}: {count}")

print("\nRecords using theme color 7:")

for row_number in range(2, sheet.max_row + 1):
    title = sheet.cell(row=row_number, column=2).value
    status_cell = sheet.cell(row=row_number, column=5)
    color = status_cell.fill.fgColor

    if (
        title is not None
        and str(title).strip()
        and status_cell.fill.patternType == "solid"
        and color.type == "theme"
        and color.theme == 7
    ):
        print(f"{status_cell.coordinate}: {title}")

status_counts = {}

for row_number in range(2, sheet.max_row + 1):
    title = sheet.cell(row=row_number, column=2).value

    if title is None or not str(title).strip():
        continue

    status_cell = sheet.cell(row=row_number, column=5)
    status = get_watch_status(status_cell)

    status_counts[status] = status_counts.get(status, 0) + 1

print("\nWatch-status totals:")
for status, count in status_counts.items():
    print(f"{status}: {count}")

date_examples = {}

for row_number in range(2, sheet.max_row + 1):
    title = sheet.cell(row=row_number, column=2).value

    if title is None or not str(title).strip():
        continue

    date_value = sheet.cell(row=row_number, column=3).value
    type_name = type(date_value).__name__

    if type_name not in date_examples:
        date_examples[type_name] = []

    if len(date_examples[type_name]) < 5:
        date_examples[type_name].append(date_value)

print("\nRelease-date types and examples:")
for type_name, examples in date_examples.items():
    print(f"{type_name}: {examples}")

month_labels = set()

for row_number in range(2, sheet.max_row + 1):
    title = sheet.cell(row=row_number, column=2).value

    if title is None or not str(title).strip():
        continue

    date_value = sheet.cell(row=row_number, column=3).value

    if isinstance(date_value, str):
        month_label = date_value.strip().split("/")[0]
        month_labels.add(month_label)

print("\nUnique month labels:")
for month_label in sorted(month_labels):
    print(repr(month_label))

print("\nRelease dates needing review:")

for row_number in range(2, sheet.max_row + 1):
    title = sheet.cell(row=row_number, column=2).value

    if title is None or not str(title).strip():
        continue

    date_cell = sheet.cell(row=row_number, column=3)
    date_value = date_cell.value

    if isinstance(date_value, str):
        date_text = date_value.strip()
        month_label = date_text.split("/")[0]

        if "/" not in date_text or month_label == "Ocr":
            print(
                f"{date_cell.coordinate}: "
                f"{title} | {date_value!r}"
            )

print("\nChecking converted release dates:")

converted_count = 0
error_count = 0

for row_number in range(2, sheet.max_row + 1):
    title = sheet.cell(row=row_number, column=2).value

    if title is None or not str(title).strip():
        continue

    date_value = sheet.cell(row=row_number, column=3).value

    try:
        year, month = parse_release_date(date_value)
        converted_count += 1

        if row_number in (527, 954, 1186):
            print(f"{title}: year={year}, month={month}")

    except ValueError as error:
        error_count += 1
        print(f"Row {row_number}, {title}: {error}")

print(f"Converted: {converted_count}")
print(f"Errors: {error_count}")

columns_to_check = {
    "Runtime": 4,
    "IMDb": 6,
    "Rotten Tomatoes": 7
}

print("\nRuntime and rating data types:")

for field_name, column_number in columns_to_check.items():
    type_counts = {}

    for row_number in range(2, sheet.max_row + 1):
        title = sheet.cell(row=row_number, column=2).value

        if title is None or not str(title).strip():
            continue

        value = sheet.cell(
            row=row_number,
            column=column_number
        ).value

        type_name = type(value).__name__
        type_counts[type_name] = type_counts.get(type_name, 0) + 1

    print(f"{field_name}: {type_counts}")

print("\nTitles missing runtimes:")

for row_number in range(2, sheet.max_row + 1):
    title = sheet.cell(row=row_number, column=2).value

    if title is None or not str(title).strip():
        continue

    runtime_cell = sheet.cell(row=row_number, column=4)

    if runtime_cell.value is None:
        print(f"{runtime_cell.coordinate}: {title}")

print("\nRuntime and rating range checks:")

checks = {
    "Runtime": (4, 1, None),
    "IMDb": (6, 0, 10),
    "Rotten Tomatoes": (7, 0, 1)
}

issue_count = 0

for row_number in range(2, sheet.max_row + 1):
    title = sheet.cell(row=row_number, column=2).value

    if title is None or not str(title).strip():
        continue

    for field, (column, minimum, maximum) in checks.items():
        cell = sheet.cell(row=row_number, column=column)
        value = cell.value

        if value is None:
            continue

        if value < minimum or (
            maximum is not None and value > maximum
        ):
            issue_count += 1
            print(f"{cell.coordinate}: {title} | {field}={value}")

print(f"Values outside expected ranges: {issue_count}")

print("\nTitles stored as non-text values:")

for row_number in range(2, sheet.max_row + 1):
    title_cell = sheet.cell(row=row_number, column=2)
    title = title_cell.value

    if title is None or not str(title).strip():
        continue

    if not isinstance(title, str):
        print(
            f"{title_cell.coordinate}: "
            f"value={title!r}, "
            f"type={type(title).__name__}, "
            f"format={title_cell.number_format}"
        )

print("\nCleaned title examples:")

for address in ("B2", "B3", "B4", "B1163", "B1164"):
    title = clean_title(sheet[address])
    print(f"{address}: {title!r}")

title_groups = {}

for row_number in range(2, sheet.max_row + 1):
    title = clean_title(sheet.cell(row=row_number, column=2))

    if not title:
        continue

    date_value = sheet.cell(row=row_number, column=3).value
    year, month = parse_release_date(date_value)

    key = (title.casefold(), year)

    if key not in title_groups:
        title_groups[key] = []

    title_groups[key].append(row_number)

print("\nRepeated title-and-year combinations:")

duplicate_groups = 0

for (title, year), row_numbers in title_groups.items():
    if len(row_numbers) > 1:
        duplicate_groups += 1
        print(f"{title} ({year}): rows {row_numbers}")

print(f"Groups needing review: {duplicate_groups}")

print("\nPossible TV-season records:")

season_count = 0

for row_number in range(2, sheet.max_row + 1):
    title = clean_title(sheet.cell(row=row_number, column=2))

    if not title:
        continue

    if get_season_number(title) is not None:
        season_count += 1
        print(f"Row {row_number}: {title}")

print(f"Possible TV-season records: {season_count}")

print("\nAdditional titles to review for TV classification:")

for row_number in range(2, sheet.max_row + 1):
    title = clean_title(sheet.cell(row=row_number, column=2))

    if not title or get_season_number(title) is not None:
        continue

    runtime = sheet.cell(row=row_number, column=4).value

    mentions_series = "series" in title.casefold()
    long_runtime = runtime is not None and runtime > 240

    if mentions_series or long_runtime:
        print(f"Row {row_number}: {title} | runtime={runtime}")

media_counts = {}

for row_number in range(2, sheet.max_row + 1):
    title = clean_title(sheet.cell(row=row_number, column=2))

    if not title:
        continue

    media_type = get_media_type(title)
    media_counts[media_type] = media_counts.get(media_type, 0) + 1

print("\nMedia-type totals:")
for media_type, count in media_counts.items():
    print(f"{media_type}: {count}")

print("\nClassification examples:")
for title in (
    "Halloween III: Season of the Witch",
    "American Horror Story: Asylum",
    "The Haunting of Hill House",
    "Crystal Lake Memories"
):
    print(f"{title}: {get_media_type(title)}")

cleaned_records = []

for row_number in range(2, sheet.max_row + 1):
    title = clean_title(sheet.cell(row=row_number, column=2))

    if not title:
        continue

    year, month = parse_release_date(
        sheet.cell(row=row_number, column=3).value
    )

    rotten_tomatoes = sheet.cell(row=row_number, column=7).value

    if rotten_tomatoes is not None:
        rotten_tomatoes = round(rotten_tomatoes * 100, 2)

    record = {
        "source_row": row_number,
        "title": title,
        "media_type": get_media_type(title),
        "season_number": get_season_number(title),
        "release_year": year,
        "release_month": month,
        "release_day": None,
        "runtime_minutes": sheet.cell(row=row_number, column=4).value,
        "watch_status": get_watch_status(
            sheet.cell(row=row_number, column=5)
        ),
        "imdb_rating": sheet.cell(row=row_number, column=6).value,
        "rotten_tomatoes_rating": rotten_tomatoes
    }

    cleaned_records.append(record)

print(f"\nCleaned records prepared: {len(cleaned_records)}")
print("First cleaned record:")
print(cleaned_records[0])

processed_folder = PROJECT_FOLDER / "data" / "processed"
processed_folder.mkdir(parents=True, exist_ok=True)

output_file = processed_folder / "watched_cleaned.json"

with output_file.open("w", encoding="utf-8") as file:
    json.dump(cleaned_records, file, indent=4, ensure_ascii=False)

print(f"\nPrepared data saved to: {output_file}")

abc_sheet = workbook["ABC"]

print("\nABC tab: headings and first five records:")

for row in abc_sheet.iter_rows(
    min_row=1,
    max_row=6,
    min_col=1,
    max_col=7,
    values_only=True
):
    print(row)

watched_keys = {
        make_title_key(record["title"], record["release_year"])
    for record in cleaned_records
}

abc_keys = set()

print("\nABC records not found in Watched:")

for row_number in range(2, abc_sheet.max_row + 1):
    title_cell = abc_sheet.cell(row=row_number, column=2)
    year_value = abc_sheet.cell(row=row_number, column=3).value

    if title_cell.value is None:
        continue

    # Exclude blank or summary rows without a numeric year.
    if not isinstance(year_value, int):
        print(f"Skipped ABC row {row_number}: no integer year")
        continue

    title = clean_title(title_cell)

    if not title:
        continue

    key = make_title_key(title, year_value)
    abc_keys.add(key)

    if key not in watched_keys:
        print(f"ABC row {row_number}: {title} ({year_value})")

print("\nWatched records not found in ABC:")

for title, year in sorted(watched_keys - abc_keys):
    print(f"{title} ({year})")

print(f"\nUnique ABC title/year pairs: {len(abc_keys)}")
print(f"Unique Watched title/year pairs: {len(watched_keys)}")

workbook.close()