import argparse
import json
import re
import sqlite3
import sys
import warnings
from collections import Counter
from contextlib import closing
from getpass import GetPassWarning, getpass
from itertools import count
from pathlib import Path
from time import monotonic, sleep
from urllib.parse import quote

import requests
from iso3166 import countries_by_alpha2
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from rich.console import Console
from rich.live import Live
from rich.text import Text


FIELDS = (
    "geocode_status", "match_address", "match_type", "match_latitude", "match_longitude",
    "alt_address", "alt_type", "alt_latitude", "alt_longitude", "geocode_source",
)
KEY_ENTRY = ("SIMS geocoding (overpass.ch)", "api-key")


def system_password_store():
    # Use the operating system's store, including when file-based keyring plugins are installed.
    if sys.platform == "darwin":
        from keyring.backends.macOS import Keyring
    elif sys.platform == "win32":
        from keyring.backends.Windows import WinVaultKeyring
        store = WinVaultKeyring()
        store.persist = "local machine"
        return store
    elif sys.platform.startswith("linux"):
        from keyring.backends.SecretService import Keyring
    else:
        raise RuntimeError("No supported system password store on this platform.")
    return Keyring()


def prompt_key():
    # If hidden input is unavailable, do not let getpass fall back to visible input.
    with warnings.catch_warnings():
        warnings.simplefilter("error", GetPassWarning)
        try:
            return getpass("Paste your overpass.ch API key (hidden): ").strip()
        except GetPassWarning:
            raise RuntimeError("Open an interactive terminal to enter the key privately.") from None


def manage_key(save):
    try:
        store = system_password_store()
        if save:
            key = prompt_key()
            if not key:
                raise SystemExit("No key entered. The saved key was left as it was.")
            store.set_password(*KEY_ENTRY, key)
            print("API key saved for both search modes under your computer login.")
        elif store.get_password(*KEY_ENTRY) is None:
            print("There is no saved API key for this login.")
        else:
            store.delete_password(*KEY_ENTRY)
            print("Saved API key removed from this computer login.")
    except ImportError:
        raise SystemExit("Install keyring in the script's virtual environment to manage a saved key.") from None
    except (EOFError, KeyboardInterrupt):
        raise SystemExit("Key management canceled.") from None
    except Exception:
        # Native password stores raise different exceptions. Do not log credential details.
        raise SystemExit("Could not manage the saved key. Open a terminal and unlock your "
                         "system password store, then try again.") from None


def key_for_run(console):
    try:
        saved = system_password_store().get_password(*KEY_ENTRY)
        if saved:
            return saved
    except ImportError:
        pass  # One-time entry also works without the optional keyring package.
    except Exception:
        console.print("Could not read the system password store. Enter a key for this run.", style="yellow")
    return prompt_key()


def select_sheet(book, structured):
    wanted = "Structured" if structured else "Free text"
    sheets = {ws.title.strip().casefold(): ws for ws in book.worksheets}
    if wanted.casefold() in sheets:
        return sheets[wanted.casefold()], False
    if "free text" in sheets or "structured" in sheets:
        raise SystemExit(f'This command needs the "{wanted}" worksheet in addresses.xlsx.')
    # Older workbooks use one data sheet, sometimes followed by a guide.
    for ws in book.worksheets:
        if ws.title.strip().casefold() != "column guide":
            return ws, True
    raise SystemExit(f'Add a "{wanted}" worksheet with the locations to search.')


def read_headers(sheet):
    headers = []
    template_fields = {"country_code", "address", "place_name", "street", "city", "postal_code", "site_id"}
    for cell in sheet[1]:
        label = str(cell.value or "").strip()
        field, _, hint = label.partition("\n")
        if (field.strip().lower() in template_fields
                and hint.strip() in {"Required", "Optional", "Name or street required"}):
            label = field.strip()
            cell.value = label  # Results use plain field names for Excel and GIS.
        headers.append(label.lower())
    return headers


def cell_text(row, columns, name):
    if name not in columns:
        return ""
    cell = row[columns[name]]
    if cell.data_type == "f":
        raise SystemExit(f"Paste the formula in {cell.coordinate} as values before running the script.")
    value = cell.value
    if value is None:
        return ""
    if name == "postal_code" and isinstance(value, int) and re.fullmatch("0+", cell.number_format):
        value = str(value).zfill(len(cell.number_format))
    return " ".join(str(value).split())


def read_queries(sheet, headers, structured, legacy=False):
    if set(headers).intersection(FIELDS):
        raise SystemExit("Start with addresses.xlsx, before the geocoding result columns were added.")
    fields = {"place_name": "amenity", "street": "street", "postal_code": "postalcode", "city": "city"}
    names = (*fields, "country_code") if structured else ("address", "country_code")
    if legacy and not structured:
        names += ("place_name", "city")
    required = ["country_code"]
    if not structured and not legacy:
        required.append("address")
    if structured and legacy:
        required.append("city")
    missing = [name for name in required if name not in headers]
    if missing:
        raise SystemExit(f"Missing worksheet headers for this mode: {', '.join(missing)}.")
    primary = "street" if structured else "address"
    if primary not in headers and "place_name" not in headers:
        raise SystemExit(f"Add a {primary} or place_name header for this mode.")
    if any(headers.count(name) > 1 for name in names):
        raise SystemExit("Give each address column used by this mode a unique header.")
    columns = {name: headers.index(name) for name in names if name in headers}
    country_column = columns["country_code"]
    records = []
    invalid = []
    for row in sheet.iter_rows(min_row=2):
        if all(cell.value is None for i, cell in enumerate(row) if i != country_column):
            continue
        if structured:
            query = {}
            for name, param in fields.items():
                value = cell_text(row, columns, name)
                if value:
                    query[param] = value
            if "amenity" not in query and "street" not in query and (not legacy or "street" not in columns):
                query = {}  # A structured site lookup needs a name or street.
        else:
            address = cell_text(row, columns, "address")
            if not address and legacy:
                name = cell_text(row, columns, "place_name")
                if name:
                    city = cell_text(row, columns, "city")
                    address = ", ".join(part for part in (name, city) if part)
            query = {"q": address} if address else {}
        cell = row[country_column]
        code = str(cell.value or "").strip()
        if query and (not code.isascii() or code.upper() not in countries_by_alpha2):
            invalid.append(cell.coordinate)
        records.append((row[0].row, code.lower(), query))
    if invalid:
        cells = ", ".join(invalid[:10])
        extra = f" and {len(invalid) - 10} more" if len(invalid) > 10 else ""
        raise SystemExit(f"Enter a valid two-letter country_code in {cells}{extra}. "
                         "Use a value such as TR or FI for each address, then run the script again.")
    return records


def search(session, url, query, country, counts, console):
    params = {
        **query, "countrycodes": country, "format": "jsonv2", "addressdetails": 1, "limit": 2,
    }
    for attempt in range(4):
        sleep(0.25)  # Keep this run below the free plan's 300 requests per minute.
        wait = 2 ** (attempt + 1)
        try:
            counts["HTTP attempts"] += 1
            response = session.get(url, params=params, timeout=25)
        except (requests.Timeout, requests.ConnectionError):
            response = None
        if response is not None:
            if response.status_code == 200:
                return response.json()
            if response.status_code in (401, 403):
                raise RuntimeError("Check your API key and its access settings. "
                                   "To replace a saved key, run geocode.py with --save-key.")
            if response.status_code == 429 and "quota_exceeded" in response.text:
                raise RuntimeError("Monthly allowance used. Resume after it renews.")
            if response.status_code not in (429, 500, 502, 503, 504):
                raise RuntimeError(f"The service returned HTTP {response.status_code}.")
            delay = response.headers.get("Retry-After", "")
            if delay.isdigit():
                wait = max(wait, int(delay))
        if attempt < 3:
            if wait > 120:
                raise RuntimeError(f"The service asks you to wait {wait} seconds. Resume later.")
            console.print(f"Temporary connection or service problem. Retrying in {wait} seconds.", style="yellow")
            sleep(wait)
    raise RuntimeError("The service is still unavailable. Try again later.")


def summarize(places, country):
    if not isinstance(places, list):
        raise ValueError("Unexpected response.")
    matches = []
    for place in places:
        details = place.get("address") or {}
        if (details.get("country_code") or "").lower() != country:
            continue
        lat, lon = float(place["lat"]), float(place["lon"])
        if not (-90 <= lat <= 90 and -180 <= lon <= 180):
            raise ValueError("Invalid coordinates.")
        kind = place.get("addresstype") or place.get("type") or ""
        matches.append([place["display_name"], kind, lat, lon])
    if not matches:
        return ["No match"]
    if len(matches) == 1:
        return ["One candidate", *matches[0]]
    return ["Multiple candidates", *matches[0], *matches[1]]


def progress_line(total, counts, marks, width=None):
    cached, api = counts["Cache"], counts["API"]
    complete = cached + api + counts["Blank address"]
    left = total - complete
    matched = counts["One candidate"] + counts["Multiple candidates"]
    line = Text.assemble((f"{complete:,}/{total:,}", "bold"), f"  {left:,} left  ",
                         (f"Cache {cached:,}", "cyan"), "  ", (f"API {api:,}", "magenta"))
    if width is not None and line.cell_len > width:
        line = Text.assemble((f"{complete}/{total} ", "bold"), f"{left} left ",
                             (f"Cache {cached} ", "cyan"), (f"API {api}", "magenta"))
        if line.cell_len > width:
            line = Text.assemble((f"Cache {cached}", "cyan"), " ", (f"API {api}", "magenta"), f" {left} left")
    outcomes = [(f"{marks[0]} {matched:,} matched", "green"),
                (f"{marks[1]} {counts['No match']:,} no match", "red"),
                (f"{counts['Blank address']:,} blank", "yellow")]
    for label, style in outcomes:
        part = Text("  " + label, style=style)
        if width is not None and line.cell_len + part.cell_len > width:
            break
        line.append_text(part)
    if width is not None:
        line.truncate(width, overflow="crop")
    return line


def main():
    parser = argparse.ArgumentParser(
        description='Search the "Free text" worksheet in addresses.xlsx using address and country_code.'
    )
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--structured", action="store_true",
                      help='Search the "Structured" worksheet using separate place or address fields.')
    mode.add_argument("--save-key", action="store_true",
                      help="Save or replace the API key in your system password store, then exit.")
    mode.add_argument("--forget-key", action="store_true",
                      help="Remove the saved API key from your system password store, then exit.")
    args = parser.parse_args()
    if args.save_key or args.forget_key:
        manage_key(args.save_key)
        return
    structured = args.structured
    folder = Path(__file__).resolve().parent
    source = folder / "addresses.xlsx"
    if not source.is_file():
        raise SystemExit("Place addresses.xlsx in the same folder as geocode.py.")
    book = load_workbook(source)
    sheet, legacy = select_sheet(book, structured)
    headers = read_headers(sheet)
    records = read_queries(sheet, headers, structured, legacy)
    total = len(records)
    if not total:
        raise SystemExit(f'The "{sheet.title}" worksheet has no data rows.')

    # Build the output in memory. Only the selected worksheet goes into the new file.
    for title in list(book.sheetnames):
        if title != sheet.title:
            del book[title]
    sheet.sheet_state = "visible"
    book.active = 0
    # Earlier templates supplied header tips as message-only data validations.
    for rule in list(sheet.data_validations.dataValidation):
        if rule.type is None and rule.showInputMessage and all(r.max_row == 1 for r in rule.ranges.ranges):
            sheet.data_validations.dataValidation.remove(rule)

    start = len(headers) + 1
    heading = Font(name="Arial", size=11, bold=True, color="000000")
    body = Font(name="Arial", size=11, color="000000")
    for column, name in enumerate(FIELDS, start):
        sheet.cell(1, column, name).font = heading
        width = 58 if name.endswith("_address") else 22
        sheet.column_dimensions[get_column_letter(column)].width = width

    # Save each completed search so duplicates and later runs can reuse it.
    paused = False
    url = None
    counts = Counter()
    console = Console(highlight=False)
    try:
        "✅❌".encode(console.encoding)
        marks = ("✅", "❌")
    except UnicodeEncodeError:
        marks = ("+", "x")
    console.print(f'Worksheet: {sheet.title} | Mode: {"structured" if structured else "free text"}', markup=False)
    live = Live(progress_line(total, counts, marks, console.width - 1), console=console,
                auto_refresh=False, transient=True, redirect_stdout=False, redirect_stderr=False)
    next_update = 0
    db = sqlite3.connect(folder / "geocoding-cache.sqlite3", isolation_level=None)
    with closing(db) as cache, requests.Session() as session, live:
        cache.execute("""CREATE TABLE IF NOT EXISTS searches
                         (country, address, result, PRIMARY KEY (country, address))""")
        for i, country, query in records:
            # Keep old free-text entries reusable and structured searches in their own namespace.
            if structured:
                row_key = (f"{country}:structured", json.dumps(query, sort_keys=True))
            else:
                row_key = (country, query.get("q", ""))
            saved = cache.execute(
                "SELECT result FROM searches WHERE country=? AND address=?", row_key
            ).fetchone()
            result_source = None
            if not query:
                result = ["Blank address"]
            elif saved:
                result = json.loads(saved[0])
                result_source = "Cache"
            elif paused:
                result = ["Pending"]
            else:
                try:
                    if url is None:
                        live.stop()
                        try:
                            key = key_for_run(console)
                        finally:
                            live.start()
                        if not key:
                            raise RuntimeError("Enter an API key to look up new addresses.")
                        url = f"https://api.overpass.ch/v1/{quote(key, safe='')}/nominatim/search"
                    places = search(session, url, query, country, counts, console)
                    result = summarize(places, country)
                    cache.execute("INSERT OR REPLACE INTO searches VALUES (?, ?, ?)",
                                  (*row_key, json.dumps(result)))
                    result_source = "API"
                except (RuntimeError, requests.RequestException, ValueError, KeyError,
                        TypeError, AttributeError, EOFError, KeyboardInterrupt) as exc:
                    reason = (str(exc) if isinstance(exc, RuntimeError)
                              else "Search interrupted or unreadable response.")
                    console.print(f"Paused at row {i}. {reason}", style="bold red")
                    result = ["Pending"]
                    paused = True
            for column, item in enumerate(result, start):
                cell = sheet.cell(i, column, item)
                if isinstance(item, str):
                    cell.data_type = "s"
                cell.font = body
            counts[result[0]] += 1
            if result_source:
                counts[result_source] += 1
                sheet.cell(i, start + len(FIELDS) - 1, result_source).font = body
            now = monotonic()
            if console.is_interactive and now >= next_update:
                live.update(progress_line(total, counts, marks, console.width - 1), refresh=True)
                next_update = now + 0.15

    console.print(progress_line(total, counts, marks))
    if counts["HTTP attempts"] != counts["API"]:
        console.print(f"HTTP attempts: {counts['HTTP attempts']:,} (includes retries and failed lookups).")

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    mode_suffix = "_structured" if structured else ""
    countries = {country for _, country, query in records if query}
    country_suffix = "_" + countries.pop() if len(countries) == 1 else ""
    for version in count(1):
        suffix = "" if version == 1 else f"_{version}"
        path = folder / f"geocoded{country_suffix}{mode_suffix}{suffix}.xlsx"
        try:
            with path.open("xb") as output:
                book.save(output)
            print(f"Saved {path.name}")
            break
        except FileExistsError:
            continue


if __name__ == "__main__":
    main()
