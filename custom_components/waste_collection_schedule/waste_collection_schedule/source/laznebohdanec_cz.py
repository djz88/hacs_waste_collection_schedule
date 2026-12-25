import datetime as dt
import io
import logging
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from urllib.parse import parse_qs, urljoin, urlsplit

import requests
from bs4 import BeautifulSoup
from waste_collection_schedule import Collection, Icons  # type: ignore[attr-defined]

_LOGGER = logging.getLogger(__name__)

TITLE = "Lázně Bohdaneč"
DESCRIPTION = (
    "Source of city waste collection calendar (paper/plastic/mixed) of Lázně Bohdaneč."
)
URL = "https://lazne.bohdanec.cz/svozovy%2Dkalendar/ms-2523"
OFFICIAL_PAGE_URL = URL
TEST_CASES: dict[str, dict[str, str]] = {"Lázně Bohdaneč": {}}
HOW_TO_GET_ARGUMENTS_DESCRIPTION = {
    "en": (
        "By default no arguments are required. The integration will automatically\n"
        "retrieve the current XLSX link from the official city page (Lázně Bohdaneč\n"
        'website, sections "Odpady" -> "Svozový kalendář").\n'
        "* If you want to pin the exact URL, open that page, click the XLSX download link,\n"
        "  copy the direct XLSX URL, and use it as `url`.\n"
        "* As a fallback you can download the file and use a local `file` path. Beware you need to manually upload file to HA.\n"
        "* If you enable dedicated calendars per waste type, set colors per calendar in the HA calendar UI."
    ),
}

PARAM_DESCRIPTIONS = {
    "en": {
        "url": "Direct URL to the XLSX file with dates",
        "file": "Path to a local XLSX file with dates (needs to be uploaded manually into HA)",
    },
}

PARAM_TRANSLATIONS = {
    "en": {
        "url": "Direct XLSX URL",
        "file": "Local XLSX file",
    },
}

ICON_MAP = {
    "PAPIR": Icons.PAPER,
    "PLAST": Icons.PLASTIC_PACKAGING,
    "KO": Icons.GENERAL_WASTE,
}

HEADERS = {"user-agent": "Mozilla/5.0"}
MAX_FILE_BYTES = 1 * 1024 * 1024
_HOST = "lazne.bohdanec.cz"
_INTERSTITIAL_TEXT = "Pro zobrazení požadované stránky"
_EXPIRY_WARNING_DAYS = 30
NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

MONTHS = {
    "Leden": 1,
    "Únor": 2,
    "Březen": 3,
    "Duben": 4,
    "Květen": 5,
    "Červen": 6,
    "Červenec": 7,
    "Srpen": 8,
    "Září": 9,
    "Říjen": 10,
    "Listopad": 11,
    "Prosinec": 12,
}


class Source:
    def __init__(
        self,
        url: str | None = None,
        file: str | None = None,
    ):
        self._url = url
        self._file = file
        self._official_url = OFFICIAL_PAGE_URL
        self._last_links: dict[str, int] = {}
        self._last_dates: dict[int, dt.date] = {}
        self._fallback_active = False
        self._warned_end: dt.date | None = None

    def fetch(self) -> list[Collection]:
        try:
            with requests.Session() as session:
                if self._url:
                    entries = self._parse_xlsx(_open_zip_from_url(self._url, session))
                elif self._file:
                    path = Path(self._file)
                    if not path.exists():
                        raise FileNotFoundError(f"File '{path.resolve()}' not found")
                    if path.stat().st_size > MAX_FILE_BYTES:
                        raise ValueError(
                            f"XLSX file is too large (> {MAX_FILE_BYTES} bytes): {path.resolve()}"
                        )
                    try:
                        entries = self._parse_xlsx(zipfile.ZipFile(path))
                    except zipfile.BadZipFile as exc:
                        raise ValueError(
                            f"File is not a valid XLSX file: {path.resolve()}"
                        ) from exc
                else:
                    entries = self._fetch_automatic(session)
        except requests.RequestException as exc:
            raise ValueError(
                "Failed to download XLSX. Please check if the city webpage or XLSX link is still available."
            ) from exc

        if not entries:
            raise ValueError("XLSX contains no waste collection dates")
        end = max(entry.date for entry in entries)
        if (
            end <= dt.date.today() + dt.timedelta(days=_EXPIRY_WARNING_DAYS)
            and self._warned_end != end
        ):
            _LOGGER.warning(
                "Waste collection calendar ends on %s; check for a new calendar", end
            )
            self._warned_end = end
        return list({(entry.date, entry.type): entry for entry in entries}.values())

    def _fetch_automatic(self, session: requests.Session) -> list[Collection]:
        today = dt.date.today()
        try:
            links = _discover_xlsx_urls(self._official_url, session)
        except (requests.RequestException, ValueError) as exc:
            if not self._last_links:
                raise
            if not self._fallback_active:
                _LOGGER.warning(
                    "Calendar discovery failed; using last verified URLs: %s", exc
                )
            self._fallback_active = True
            links = {
                url: year
                for url, year in self._last_links.items()
                if self._last_dates[year] >= today
            }
            if not links:
                raise ValueError(
                    "Last verified waste collection calendars have expired"
                ) from exc
        else:
            self._fallback_active = False

        entries: list[Collection] = []
        verified: dict[str, int] = {}
        last_dates: dict[int, dt.date] = {}
        for url, advertised_year in links.items():
            calendar = self._parse_xlsx(_open_zip_from_url(url, session, official=True))
            if not calendar:
                raise ValueError("XLSX contains no waste collection dates")
            year = calendar[0].date.year
            if advertised_year is not None and advertised_year != year:
                raise ValueError("Calendar year does not match the advertised year")
            verified[url] = year
            last_dates[year] = max(
                last_dates.get(year, dt.date.min), max(entry.date for entry in calendar)
            )
            entries.extend(calendar)
        if any(
            last >= today and year not in last_dates
            for year, last in self._last_dates.items()
        ):
            raise ValueError("Previously available calendar year is missing")
        if max(last_dates.values(), default=dt.date.min) < today:
            raise ValueError("Published waste collection calendars have expired")
        self._last_links, self._last_dates = verified, last_dates
        return entries

    @staticmethod
    def _parse_xlsx(zf: zipfile.ZipFile) -> list[Collection]:
        with zf:
            strings = _read_shared_strings(zf)
            sheet_xml = zf.read("xl/worksheets/sheet1.xml")

        year = _extract_year(strings)
        sheet = ET.fromstring(sheet_xml)  # nosec B314
        rows = _collect_rows(sheet, strings)

        month_rows = _collect_month_rows(rows)
        if not month_rows:
            raise ValueError(
                "No month rows found in XLSX. The file format may have changed."
            )

        entries: list[Collection] = []
        last_month = None
        month_index = 0
        sorted_month_rows = sorted(month_rows)

        for row_idx in sorted(rows.keys()):
            while (
                month_index < len(sorted_month_rows)
                and sorted_month_rows[month_index][0] <= row_idx
            ):
                last_month = sorted_month_rows[month_index][1]
                month_index += 1
            if not last_month:
                continue
            row = rows[row_idx]
            text_e = row.get("E")
            text_f = row.get("F")
            if not text_e and not text_f:
                continue
            day = None
            if text_e:
                m = re.match(r"^\s*(\d{1,2})\.", text_e)
                if m:
                    day = int(m.group(1))

            if day is None:
                continue
            kinds = []
            if text_e:
                kinds.extend(re.findall(r"\b(KO|PLAST|PAP[ÍI]R)\b", text_e))
            if text_f:
                kinds.extend(re.findall(r"\b(KO|PLAST|PAP[ÍI]R)\b", text_f))
            if not kinds:
                continue
            collection_date = dt.date(year, last_month, day)
            for kind in kinds:
                if kind == "KO":
                    entries.append(
                        Collection(
                            collection_date, "Komunální odpad", icon=ICON_MAP["KO"]
                        )
                    )
                elif kind == "PLAST":
                    entries.append(
                        Collection(collection_date, "Plast", icon=ICON_MAP["PLAST"])
                    )
                elif kind in ("PAPÍR", "PAPIR"):
                    entries.append(
                        Collection(collection_date, "Papír", icon=ICON_MAP["PAPIR"])
                    )
        return entries


def _read_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    try:
        sst_xml = zf.read("xl/sharedStrings.xml")
    except KeyError:
        # Some XLSX files use inline strings only and do not include sharedStrings.xml
        return []
    sst = ET.fromstring(sst_xml)  # nosec B314
    strings: list[str] = []
    for si in sst.findall("s:si", NS):
        parts = []
        for t in si.findall(".//s:t", NS):
            parts.append(t.text or "")
        strings.append("".join(parts))
    return strings


def _collect_rows(sheet: ET.Element, strings: list[str]) -> dict[int, dict[str, str]]:
    rows: dict[int, dict[str, str]] = {}
    for c in sheet.findall(".//s:c", NS):
        ref = c.attrib.get("r")
        if not ref:
            continue
        col, row = _split_cell_ref(ref)
        text = None
        cell_type = c.attrib.get("t")
        if cell_type == "s":
            v = c.find("s:v", NS)
            if v is not None and v.text is not None:
                try:
                    text = strings[int(v.text)]
                except (IndexError, ValueError):
                    _LOGGER.warning(
                        "Invalid sharedStrings index '%s' at cell %s",
                        v.text,
                        ref,
                    )
                    text = None
        elif cell_type == "inlineStr":
            t = c.find(".//s:t", NS)
            if t is not None:
                text = t.text
        else:
            v = c.find("s:v", NS)
            if v is not None:
                text = v.text
        if text is None:
            continue
        text = text.strip()
        if not text:
            continue
        rows.setdefault(row, {})[col] = text
    return rows


def _collect_month_rows(rows: dict[int, dict[str, str]]) -> list[tuple[int, int]]:
    month_rows: list[tuple[int, int]] = []
    for row_idx, row in rows.items():
        text = row.get("A")
        if text in MONTHS:
            month_rows.append((row_idx, MONTHS[text]))
    return month_rows


def _extract_year(strings: list[str]) -> int:
    for s in strings:
        m = re.search(r"\b(20\d{2})\b", s)
        if m:
            return int(m.group(1))
    raise ValueError("Year not found in XLSX shared strings.")


def _split_cell_ref(ref: str) -> tuple[str, int]:
    m = re.match(r"^([A-Z]+)(\d+)$", ref)
    if not m:
        raise ValueError(f"Invalid cell ref: {ref}")
    return m.group(1), int(m.group(2))


def _official_url(url: str) -> bool:
    parsed = urlsplit(url)
    return parsed.scheme == "https" and parsed.netloc.lower() == _HOST


def _get_official(
    url: str, session: requests.Session, headers: dict[str, str]
) -> requests.Response:
    for _ in range(4):
        if not _official_url(url):
            raise ValueError("Calendar link is outside the official city website")
        response = session.get(url, timeout=30, headers=headers, allow_redirects=False)
        if response.status_code not in (301, 302, 303, 307, 308):
            response.raise_for_status()
            return response
        location = response.headers.get("Location")
        if not location:
            raise ValueError("City website returned a redirect without a location")
        url = urljoin(url, location)
    raise ValueError("Too many redirects on the city website")


def _open_zip_from_url(
    url: str, session: requests.Session, *, official: bool = False
) -> zipfile.ZipFile:
    r = (
        _get_official(url, session, HEADERS)
        if official
        else session.get(url, timeout=30, headers=HEADERS)
    )
    r.raise_for_status()
    content_length = r.headers.get("Content-Length")
    if content_length and int(content_length) > MAX_FILE_BYTES:
        raise ValueError(f"XLSX file is too large (> {MAX_FILE_BYTES} bytes): {url}")
    if len(r.content) > MAX_FILE_BYTES:
        raise ValueError(f"XLSX file is too large (> {MAX_FILE_BYTES} bytes): {url}")
    try:
        return zipfile.ZipFile(io.BytesIO(r.content))
    except zipfile.BadZipFile as exc:
        raise ValueError(f"URL does not point to a valid XLSX file: {url}") from exc


def _discover_xlsx_urls(
    page_url: str, session: requests.Session
) -> dict[str, int | None]:
    page = _get_official(page_url, session, HEADERS)
    soup = BeautifulSoup(page.text, "html.parser")
    if _INTERSTITIAL_TEXT in soup.get_text(" "):
        targets = set()
        for anchor in soup.find_all("a", href=True):
            target = urljoin(page.url, str(anchor["href"]))
            parsed = urlsplit(target)
            params = parse_qs(parsed.query)
            if (
                _official_url(target)
                and parsed.path.lower() == "/vismo/osnova.asp"
                and params.get("id_osnovy") == ["2523"]
                and params.get("xpr") == ["1"]
            ):
                targets.add(target)
        if len(targets) != 1:
            raise ValueError("City website returned an invalid confirmation link")
        page = _get_official(targets.pop(), session, {**HEADERS, "Referer": page.url})
        soup = BeautifulSoup(page.text, "html.parser")
        if _INTERSTITIAL_TEXT in soup.get_text(" "):
            raise ValueError("City website still requires confirmation")

    links: dict[str, int | None] = {}
    for anchor in soup.find_all("a", href=True):
        label = " ".join(anchor.get_text(" ", strip=True).split())
        target = urljoin(page.url, str(anchor["href"]))
        path = urlsplit(target).path.lower()
        if not _official_url(target) or not re.search(
            r"svozový\s+kalendář", label, re.I
        ):
            continue
        if not (
            path.endswith(".xlsx")
            or (path.endswith("/file.ashx") and "xlsx" in label.lower())
        ):
            continue
        match = re.search(r"\b(20\d{2})\b", label)
        links[target] = int(match.group(1)) if match else None
    if not links:
        raise ValueError("No XLSX waste collection calendar found on the city page")
    relevant = {
        url: year
        for url, year in links.items()
        if year is None or year >= dt.date.today().year
    }
    if not relevant:
        raise ValueError("Published waste collection calendars have expired")
    return relevant
