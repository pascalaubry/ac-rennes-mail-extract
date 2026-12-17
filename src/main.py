"""Extract a personal mailbox archive into a per-year tree of messages.

Usage:
    python src/main.py [options]

The script:

1. lists the archives in ``archives/`` and asks which one to process (if there
   is only one, it is used without asking); its name gives the mailbox base;
   the user is then asked which years to process -- all years, all past years
   only, or just the previous year (messages with no usable date are always
   processed, whatever the choice);
2. streams the archive member by member: each file is extracted into
   ``tmp/<base>/``, processed, then deleted before moving on, so the whole
   archive is never on disk at once (``tmp/<base>`` is removed at the end);
3. every mbox member (folder files *and* the non-empty ``<Name>.msg`` files) is
   parsed message by message, reading each one's ``Date:`` and ``Subject:``;
4. writes each message as an ``.eml`` entry straight into the zip of its year,
   ``output/<base>-<date>/<base>-<year>-<date>.zip`` (``<date>`` being the
   run's date, ``YYYYMMDD``, which ends every output name), at
   ``<year>/<mail folder hierarchy>/<YYYYMMDD-HHMMSS>_<subject>.eml`` (the
   ``.eml`` files never exist on disk), and appends a row both to the global
   ``<base>-<date>.xlsx`` and to a per-year ``<base>-<year>-<date>.xlsx``
   (same columns), each index also being written beside it as a CSV
   (UTF-8, ``;``-separated: the long-term, software-independent copy) and a PDF;
5. writes the finding aid of the mailbox in EAD 2002, ``<base>-<date>.xml``:
   the mailbox, its years and its mail folders, with their dates and extent;
6. records the anomalies met and a final summary in ``<base>-<date>.log``
   (the summary is also shown on the console).

Python 3.14. Third-party dependencies: ``packaging``, ``XlsxWriter``, ``fpdf2``.
"""

from __future__ import annotations

import argparse
import contextlib
import csv
import datetime as dt
import hashlib
import importlib.metadata
import io
import logging
import os
import re
import shutil
import stat
import sys
import tarfile
import time
import traceback
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from collections.abc import Callable, Generator
from dataclasses import dataclass
from email.header import decode_header
from email.message import Message
from email.parser import BytesHeaderParser, BytesParser
from email.policy import compat32
from email.utils import getaddresses, parsedate_to_datetime
from pathlib import Path
from typing import Literal

import xlsxwriter
from fpdf import FPDF
from packaging.version import Version

from progress_bar import CountingStream, ProgressBar, format_duration, human_bytes

if getattr(sys, 'frozen', False):
    # PyInstaller one-file build: work next to the .exe, not the temporary
    # extraction directory that __file__ points into.
    ROOT = Path(sys.executable).resolve().parent
else:
    ROOT = Path(__file__).resolve().parent.parent


# fpdf2 and fontTools would log every character missing from the PDF font
logging.getLogger("fpdf").setLevel(logging.ERROR)
logging.getLogger("fontTools").setLevel(logging.ERROR)

APP_NAME: str = 'ac-rennes-mail-extract'
APP_VERSION: Version = Version(importlib.metadata.version(APP_NAME))

# A message boundary: a line like
#   From julien@kokan.fr Wed Nov 20 19:10:03 2019 +0100
# We additionally require that it follows a blank line (or starts the file) so
# that body lines beginning with "From " cannot be mistaken for a separator.
_FROM_RE = re.compile(
    rb"^From \S+ (?:Mon|Tue|Wed|Thu|Fri|Sat|Sun) "
    rb"[A-Z][a-z]{2} [ \d]\d \d\d:\d\d:\d\d \d{4}"
)
_ENVELOPE_DATE_RE = re.compile(
    r"^From \S+\s+"
    r"(?P<rest>[A-Z][a-z]{2} [A-Z][a-z]{2} +\d+ \d+:\d+:\d+ \d{4}(?: [+-]\d{4})?)"
)
_UNSAFE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_ARCHIVE_SUFFIXES = (".tgz", ".tar.gz", ".tar")


# --------------------------------------------------------------------------- #
# archive handling
# --------------------------------------------------------------------------- #
def archive_base(path: Path) -> str:
    """Strip the archive extension from a filename to get the mailbox base."""
    for suffix in _ARCHIVE_SUFFIXES:
        if path.name.endswith(suffix):
            return path.name[: -len(suffix)]
    return path.stem


def discover_archives(archives_dir: Path) -> list[Path]:
    if not archives_dir.is_dir():
        return []
    return sorted(
        p for p in archives_dir.iterdir()
        if p.is_file() and any(p.name.endswith(s) for s in _ARCHIVE_SUFFIXES)
    )


def choose_base(archives_dir: Path) -> str:
    """Ask the user which archive of ``archives_dir`` to process."""
    archives = discover_archives(archives_dir)
    if not archives:
        raise FileNotFoundError(f"Aucune archive trouvée dans {archives_dir}.")
    if len(archives) == 1:
        base = archive_base(archives[0])
        print(f"Chargement de la seule archive trouvée : {archives[0].name} (base : {base!r})")
        return base

    print(f"Archives disponibles dans le dossier {archives_dir} :")
    for i, p in enumerate(archives, 1):
        size_mib = p.stat().st_size / (1024 * 1024)
        print(f"  {i}. {p.name}  ({size_mib:,.0f} MiB)")
    while True:
        try:
            reply = input(f"Choisir une archive [1-{len(archives)}] : ").strip()
        except EOFError:
            raise SystemExit("Aucune archive choisie.")
        if reply.isdigit() and 1 <= int(reply) <= len(archives):
            return archive_base(archives[int(reply) - 1])
        print("Choix non valide (Ctrl-C pour quitter).")


def choose_year_scope(current_year: int) -> tuple[str, int | None, int | None]:
    """Ask the user which message years to process; return the chosen label
    and an inclusive ``(min_year, max_year)`` bound (``None`` = unbounded on that side).
    Messages with no usable date are always processed, whatever is returned
    here -- see ``in_year_scope``."""
    previous_year = current_year - 1
    options: list[tuple[str, int | None, int | None]] = [
        (f"Toutes les années passées jusqu'à {current_year} (premier archivage, complet, pour une personne ayant quitté le rectorat)", None, current_year),
        (f"Toutes les années passées jusqu'à {previous_year} (premier archivage, avant archivage manuel les années suivantes)", None, previous_year),
        (f"L'année {previous_year} seulement (archivage annuel d'une boite déjà archivée l'année précédente)", previous_year, previous_year),
    ]
    print("Quelles années faut-il traiter ?")
    for i, (label, _, _) in enumerate(options, 1):
        print(f"  {i}. {label}")
    while True:
        try:
            reply = input(f"Choisir une option [1-{len(options)}] : ").strip()
        except EOFError:
            raise SystemExit("Aucun choix effectué.")
        if reply.isdigit() and 1 <= int(reply) <= len(options):
            label, min_year, max_year = options[int(reply) - 1]
            print(f"Années traitées : {label}")
            return label, min_year, max_year
        print("Choix non valide (Ctrl-C pour quitter).")


def in_year_scope(year: str, min_year: int | None, max_year: int | None) -> bool:
    """Whether a message's ``year`` field (``"YYYY"`` or ``"unknown"``) falls
    within the ``(min_year, max_year)`` bound. ``"unknown"`` is always in
    scope: its real year cannot be determined, so it is never filtered out."""
    if year == "unknown":
        return True
    y = int(year)
    if min_year is not None and y < min_year:
        return False
    return not (max_year is not None and y > max_year)


def find_archive(base: str, archives_dir: Path) -> Path:
    for suffix in _ARCHIVE_SUFFIXES:
        candidate = archives_dir / f"{base}{suffix}"
        if candidate.is_file():
            return candidate
    raise FileNotFoundError(
        f"Aucune archive trouvée pour {base!r} dans le dossier {archives_dir} "
        f"(recherché {', '.join(base + s for s in _ARCHIVE_SUFFIXES)})."
    )


# --------------------------------------------------------------------------- #
# mbox parsing
# --------------------------------------------------------------------------- #
def iter_mbox_messages(path: Path) -> Generator[bytes]:
    """Yield the raw bytes of each message in an mbox file."""
    lines: list[bytes] = []
    prev_blank = True  # start of file counts as "after a blank line"
    with path.open("rb") as fh:
        for line in fh:
            stripped = line.rstrip(b"\r\n")
            if prev_blank and _FROM_RE.match(stripped) and lines:
                yield b"".join(lines)
                lines = []
            lines.append(line)
            prev_blank = stripped == b""
    if lines and any(l.strip() for l in lines):
        yield b"".join(lines)


# Charsets that legacy French mail servers routinely mislabel: the header
# announces one of these but the bytes are really UTF-8 (this is what turns
# "Valérie" into "ValÃ©rie"). UTF-8 decoding is strict, so trying it first for
# these almost never produces a false positive.
_MISLABELLED_AS = frozenset({
    "", "ascii", "us-ascii", "iso-8859-1", "iso8859-1", "latin-1", "latin1",
    "iso-8859-15", "iso8859-15", "windows-1252", "cp1252",
})


def _decode_bytes(data: bytes, declared: str | None) -> str:
    """Decode header bytes, working around a charset label that is wrong."""
    declared = (declared or "").strip().lower()
    order = (["utf-8", declared] if declared in _MISLABELLED_AS
             else [declared, "utf-8"])
    for enc in (*order, "cp1252", "latin-1"):  # latin-1 never raises
        if not enc:
            continue
        try:
            return data.decode(enc)
        except (LookupError, UnicodeDecodeError):
            continue
    return data.decode("utf-8", errors="replace")


def _decode_subject(raw_value: str | None) -> str:
    if not raw_value:
        return ""
    out: list[str] = []
    for text, enc in decode_header(raw_value):
        if isinstance(text, bytes):
            out.append(_decode_bytes(text, enc))
        else:
            # a non-encoded run can still smuggle raw 8-bit bytes through the
            # header parser as surrogate escapes -> recover them and re-decode
            try:
                raw = text.encode("ascii", "surrogateescape")
            except UnicodeEncodeError:
                out.append(text)
            else:
                out.append(_decode_bytes(raw, None))
    return re.sub(r"\s+", " ", "".join(out)).strip()


def _envelope_datetime(raw: bytes) -> dt.datetime | None:
    first = raw.split(b"\n", 1)[0].decode("latin-1", errors="replace")
    m = _ENVELOPE_DATE_RE.match(first)
    if not m:
        return None
    rest = re.sub(r"\s+", " ", m.group("rest")).strip()
    for fmt in ("%a %b %d %H:%M:%S %Y %z", "%a %b %d %H:%M:%S %Y"):
        try:
            # naive when the envelope has no UTC offset: the sender's wall time,
            # as used for the file name
            return dt.datetime.strptime(rest, fmt)  # noqa: DTZ007
        except ValueError:
            continue
    return None


def _addresses(headers: Message, name: str) -> str:
    """Comma-separated, de-duplicated address list from the given header(s)."""
    seen: list[str] = []
    for _name, addr in getaddresses(headers.get_all(name, [])):
        addr = addr.strip()
        if addr and addr not in seen:
            seen.append(addr)
    return ",".join(seen)


_ATTACHMENT_RE = re.compile(rb"^Content-Disposition:[ \t]*attachment", re.IGNORECASE | re.MULTILINE)


def count_attachments(raw: bytes) -> int:
    """Number of attached files: every MIME part declared as an attachment or
    carrying a file name (``Content-Disposition: ...; filename=`` or
    ``Content-Type: ...; name=``), which also counts the inline images and
    files that some clients send without "attachment". Falls back to counting
    "Content-Disposition: attachment" lines if the MIME structure is broken."""
    try:
        msg = BytesParser(policy=compat32).parsebytes(raw)
        return sum(
            1 for part in msg.walk()
            if not part.is_multipart() and (
                part.get_filename()
                or str(part.get("Content-Disposition", "")).strip().lower()
                .startswith("attachment")
            )
        )
    except Exception:  # noqa: BLE001 -- any parsing failure: rough count
        return len(_ATTACHMENT_RE.findall(raw))


@dataclass(frozen=True, slots=True)
class MessageMeta:
    when: dt.datetime | None
    subject: str
    from_addr: str
    to_addrs: str
    cc_addrs: str
    bcc_addrs: str
    message_id: str
    attachments: int  # attached files, inline ones included


def message_meta(raw: bytes) -> MessageMeta:
    """Read the metadata used for the file name and the index of a raw message."""
    headers = BytesHeaderParser(policy=compat32).parsebytes(raw)

    when: dt.datetime | None = None
    date_hdr = headers.get("Date")
    if date_hdr:
        try:
            when = parsedate_to_datetime(date_hdr)
        except (TypeError, ValueError):
            when = None
    if when is None:
        when = _envelope_datetime(raw)

    message_id = re.sub(r"\s+", "", str(headers.get("Message-ID") or ""))

    return MessageMeta(
        when=when,
        subject=_decode_subject(headers.get("Subject")),
        from_addr=_addresses(headers, "From"),
        to_addrs=_addresses(headers, "To"),
        cc_addrs=_addresses(headers, "Cc"),
        bcc_addrs=_addresses(headers, "Bcc"),
        message_id=message_id,
        attachments=count_attachments(raw),
    )


# --------------------------------------------------------------------------- #
# output
# --------------------------------------------------------------------------- #
def sanitize(subject: str, maxlen: int = 120) -> str:
    s = _UNSAFE.sub("_", subject)
    s = re.sub(r"\s+", " ", s).strip().strip(". ")
    if len(s) > maxlen:
        s = s[:maxlen].rstrip()
    return s or "no-subject"


# Windows refuses these as file or folder names, whatever the extension.
_WIN_RESERVED = frozenset({
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10)),
})
# Longest path kept inside a zip (``<year>/<folder>/<file>.eml``): leaves about
# 80 characters for the folder the user unzips into, under Windows' 260 limit.
MAX_ARCNAME = 180
# Excel refuses longer strings in a cell.
_XLSX_MAX_STR = 32767


def safe_component(name: str) -> str:
    """Make one path component valid on Windows: no forbidden characters, no
    trailing dot or space (Windows silently drops them), no reserved name."""
    name = _UNSAFE.sub("_", name).rstrip(". ") or "_"
    if name.split(".", 1)[0].upper() in _WIN_RESERVED:
        name = "_" + name
    return name


class AlreadyRunning(Exception):
    """Another run is already processing the same archive."""


@contextlib.contextmanager
def single_run(lock_path: Path, base: str) -> Generator[None]:
    """Hold an exclusive lock on ``lock_path`` while processing ``base``, so that
    a second run cannot wipe the ``tmp/<base>`` and ``output/<base>-<date>`` of the
    first one. The lock belongs to the process: the system releases it if the
    program stops in any way, so a crash never leaves a stale lock behind."""
    lock_path.parent.mkdir(parents=True, exist_ok=True)
    fh = lock_path.open("a+b")
    locked = False
    try:
        try:
            if sys.platform == "win32":
                import msvcrt
                fh.seek(0)
                msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            raise AlreadyRunning(
                f"Un traitement de {base!r} est déjà en cours "
                f"(verrou {lock_path}). Attendez qu'il se termine."
            ) from None
        locked = True
        yield
    finally:
        fh.close()  # releases the lock
        if locked:  # never remove the lock file of the run that holds it
            with contextlib.suppress(OSError):
                lock_path.unlink()


def zip_date_time(when: dt.datetime | None) -> tuple[int, int, int, int, int, int]:
    """The date stored for a zip entry: the message's own date (as written in
    the message, like the file name), the extraction time when it is unknown.
    The zip format only covers 1980-2107."""
    t = when or dt.datetime.now().astimezone()
    if t.year < 1980:
        return (1980, 1, 1, 0, 0, 0)
    if t.year > 2107:
        return (2107, 12, 31, 23, 59, 58)
    return (t.year, t.month, t.day, t.hour, t.minute, t.second)


class YearArchive:
    """The ``<base>-<year>-<date>.zip`` of one year, filled message by message: each
    ``.eml`` goes straight into the zip and never exists as a file on disk."""

    def __init__(self, path: Path, year: str) -> None:
        self.path = path
        self.year = year
        self.count = 0
        self.shortened = 0  # names shortened to stay under MAX_ARCNAME
        self._zf = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED, allowZip64=True)
        self._names: set[str] = set()  # lower-cased: Windows ignores case

    def add(self, folder: str, stamp: str, subject: str, data: bytes,
            when: dt.datetime | None) -> str:
        """Store a message; return its path inside the zip."""
        prefix = f"{self.year}/" if folder == "." else f"{self.year}/{folder}/"
        # room left for the subject: "<stamp>_<subject>[_NNN].eml"
        room = MAX_ARCNAME - len(prefix) - len(stamp) - len("_") - len("_NNN.eml")
        full = sanitize(subject)
        name = sanitize(subject, max(20, min(120, room)))
        if name != full:
            self.shortened += 1
        stem = f"{prefix}{stamp}_{name}"
        arcname = f"{stem}.eml"
        n = 1
        while arcname.lower() in self._names:
            arcname = f"{stem}_{n}.eml"
            n += 1
        self._names.add(arcname.lower())
        info = zipfile.ZipInfo(arcname, date_time=zip_date_time(when))
        info.compress_type = zipfile.ZIP_DEFLATED
        info.external_attr = 0o644 << 16
        self._zf.writestr(info, data)
        self.count += 1
        return arcname

    def close(self) -> None:
        self._zf.close()


class _XlsxTable:
    """A one-sheet ``.xlsx`` workbook filled row by row.

    ``constant_memory`` keeps only the current row in RAM (finished rows are
    spooled straight to the workbook), matching this tool's streaming approach.
    Rows must therefore be appended in order, and ``close()`` must be called to
    finalise the file -- callers register it with the ``ExitStack``.

    ``columns`` gives, for each column, its header, its maximum width and its
    kind: ``"text"``, ``"int"`` or ``"date"`` (a ``datetime`` or ``None``).
    Each column is sized to its longest value, within that maximum: XlsxWriter's
    ``autofit()`` cannot do it in ``constant_memory`` mode, so the lengths are
    tracked while appending and the widths set on ``close()``.
    """

    def __init__(self, path: Path, columns: list[tuple[str, int, str]]) -> None:
        self._wb = xlsxwriter.Workbook(str(path), {"constant_memory": True})
        self._ws = self._wb.add_worksheet()
        self._kinds = [kind for _, _, kind in columns]
        self._max_widths = [width for _, width, _ in columns]
        # the header, plus room for the bold font and the filter button
        self._widths = [len(header) + 3 for header, _, _ in columns]
        self._date = self._wb.add_format({"num_format": "yyyy-mm-dd hh:mm:ss"})
        self._ws.freeze_panes(1, 0)
        self._ws.write_row(0, 0, [h for h, _, _ in columns],
                           self._wb.add_format({"bold": True}))
        self._row = 1

    def append(self, values: list[object]) -> None:
        for col, (value, kind) in enumerate(zip(values, self._kinds, strict=True)):
            if value is None or value == "":
                continue
            if kind == "date":
                assert isinstance(value, dt.datetime)
                self._ws.write_datetime(self._row, col, value, self._date)
                length = len("yyyy-mm-dd hh:mm:ss")
            elif kind == "int":
                self._ws.write_number(self._row, col, value)
                length = len(str(value))
            else:
                text = str(value)[:_XLSX_MAX_STR]
                self._ws.write_string(self._row, col, text)
                length = len(text)
            self._widths[col] = max(self._widths[col], length + 1)
        self._row += 1

    def close(self) -> None:
        for col, (width, max_width) in enumerate(
                zip(self._widths, self._max_widths, strict=True)):
            self._ws.set_column(col, col, min(width, max_width))
        # filter buttons on the header, over every row written
        self._ws.autofilter(0, 0, max(self._row - 1, 1), len(self._kinds) - 1)
        self._wb.close()


class _CsvTable:
    """The CSV version of an index, the one meant to last: plain text that any
    software reads, now or in decades, unlike the ``.xlsx`` format.

    RFC 4180, but for the separator: UTF-8 with a BOM and a semicolon
    separator, which a French Excel opens right with a double click; CRLF
    line ends, a header line, values in double quotes when they hold a
    semicolon, a quote or a line break (quotes doubled inside). Dates
    are ISO 8601 (``YYYY-MM-DD HH:MM:SS``, empty if unknown), numbers are
    plain digits, and no value is cut (the ``.xlsx`` stops at Excel's
    32,767 characters a cell). Rows are written as they come; ``close()``
    must be called.
    """

    def __init__(self, path: Path, columns: list[tuple[str, int, str]]) -> None:
        self._fh = path.open("w", encoding="utf-8-sig", newline="")
        self._writer = csv.writer(self._fh, delimiter=";", lineterminator="\r\n")
        self._writer.writerow([header for header, _, _ in columns])

    def append(self, values: list[object]) -> None:
        self._writer.writerow([
            "" if value is None
            else value.strftime("%Y-%m-%d %H:%M:%S") if isinstance(value, dt.datetime)
            else value
            for value in values
        ])

    def close(self) -> None:
        self._fh.close()


# TrueType fonts tried for the PDF indexes (Windows first), as (regular, bold);
# subjects and names can hold any character, which the PDF core fonts cannot.
_PDF_FONTS: list[tuple[Path, Path]] = [
    (Path(r"C:\Windows\Fonts\arial.ttf"), Path(r"C:\Windows\Fonts\arialbd.ttf")),
    (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
     Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")),
]
# used for the characters missing from the main font (symbols, emoji)
_PDF_FALLBACK_FONT = Path(r"C:\Windows\Fonts\seguisym.ttf")


class _PdfTable:
    """The PDF version of an index: same columns and rows as the ``.xlsx``,
    one line per message on A3 landscape pages, the header repeated on every
    page. A value too long for its column is cut and ends with "…" (the
    ``.xlsx`` keeps it whole). The pages are written on ``close()``.

    ``columns`` gives, for each column, its header and its width in mm; the
    widths should add up to the page width less the margins (404 mm).
    """

    _MARGIN = 8.0
    _LINE = 3.0  # row height, mm
    _FONT_SIZE = 6.0

    def __init__(self, path: Path, title: str,
                 columns: list[tuple[str, float]]) -> None:
        self._path = path
        self._headers = [h for h, _ in columns]
        self._widths = [w for _, w in columns]
        pdf = FPDF(orientation="L", unit="mm", format="A3")
        pdf.set_title(title)
        pdf.set_creator(f"{APP_NAME} {APP_VERSION}")
        pdf.set_margins(self._MARGIN, self._MARGIN, self._MARGIN)
        pdf.set_auto_page_break(False)
        self._font = "Helvetica"  # core font: Latin-1 only
        for regular, bold in _PDF_FONTS:
            if regular.is_file() and bold.is_file():
                pdf.add_font("Index", "", str(regular))
                pdf.add_font("Index", "B", str(bold))
                self._font = "Index"
                if _PDF_FALLBACK_FONT.is_file():
                    pdf.add_font("IndexFallback", "", str(_PDF_FALLBACK_FONT))
                    pdf.set_fallback_fonts(["IndexFallback"])
                break
        pdf.alias_nb_pages()
        self._pdf = pdf
        self._title = title
        self._bottom = pdf.h - self._MARGIN - self._LINE * 2  # room for the footer
        self._char_widths: dict[str, dict[str, float]] = {}
        self._in_font: dict[str, dict[str, bool]] = {}
        self._y = 0.0
        self._new_page()

    def _new_page(self) -> None:
        pdf = self._pdf
        if pdf.page:
            self._footer()
        pdf.add_page()
        y = self._MARGIN
        pdf.set_font(self._font, "B", self._FONT_SIZE + 2)
        pdf.text(self._MARGIN, y + self._LINE, self._text(self._title))
        y += self._LINE * 2
        pdf.set_font(self._font, "B", self._FONT_SIZE)
        self._row(y, self._headers, [False] * len(self._headers), "B")
        self._y = y + self._LINE
        pdf.set_font(self._font, "", self._FONT_SIZE)

    def _footer(self) -> None:
        pdf = self._pdf
        pdf.set_font(self._font, "", self._FONT_SIZE)
        # cell(), not text(): only cell() replaces the {nb} page-count alias
        pdf.set_xy(self._MARGIN, pdf.h - self._MARGIN - self._LINE)
        pdf.cell(0, self._LINE, f"{pdf.page} / {{nb}}", align="R")

    def _text(self, value: str) -> str:
        if self._font == "Helvetica":
            return value.encode("latin-1", "replace").decode("latin-1")
        return value

    def _width(self, text: str, style: str) -> float:
        """Width of ``text`` in mm, from a per-character cache: far quicker
        than ``FPDF.get_string_width`` (there is no kerning to account for)."""
        widths = self._char_widths.setdefault(style, {})
        total = 0.0
        for ch in text:
            w = widths.get(ch)
            if w is None:
                w = widths[ch] = self._pdf.get_string_width(ch)
            total += w
        return total

    def _all_in_font(self, text: str, style: str) -> bool:
        """Whether the main font has a glyph for every character of ``text``:
        ``FPDF.text()`` cannot use the fallback font for the others."""
        cmap = getattr(self._pdf.current_font, "cmap", None)
        if cmap is None:  # core font: _text() already made it Latin-1
            return True
        known = self._in_font.setdefault(style, {})
        for ch in text:
            ok = known.get(ch)
            if ok is None:
                ok = known[ch] = ord(ch) in cmap
            if not ok:
                return False
        return True

    def _fit_slow(self, value: str, room: float) -> str:
        """Like ``_fit`` with ``FPDF.get_string_width``, which accounts for
        the fallback font: for the rare values that need it."""
        if self._pdf.get_string_width(value) <= room:
            return value
        lo, hi = 0, len(value)
        while lo < hi:  # longest prefix that fits with the ellipsis
            mid = (lo + hi + 1) // 2
            if self._pdf.get_string_width(value[:mid] + "…") <= room:
                lo = mid
            else:
                hi = mid - 1
        return value[:lo] + "…"

    def _fit(self, value: str, room: float, style: str) -> tuple[str, float]:
        """``value`` cut with "…" so that it fits ``room`` mm, and its width."""
        width = self._width(value, style)
        if width <= room:
            return value, width
        ellipsis = "…" if self._font != "Helvetica" else "..."
        room -= self._width(ellipsis, style)
        width = 0.0
        for i, ch in enumerate(value):  # longest prefix that fits
            w = self._width(ch, style)
            if width + w > room:
                value = value[:i]
                break
            width += w
        return value + ellipsis, width + self._width(ellipsis, style)

    def _row(self, y: float, texts: list[str], right: list[bool], style: str) -> None:
        """Draw one line of the table at ``y``, then a rule under it."""
        pdf = self._pdf
        pad = pdf.c_margin
        baseline = y + self._LINE * 0.75
        x = self._MARGIN
        for text, width, align_right in zip(texts, self._widths, right, strict=True):
            text = self._text(text)
            if not text:
                pass
            elif self._all_in_font(text, style):
                text, text_width = self._fit(text, width - 2 * pad, style)
                pdf.text(x + width - pad - text_width if align_right else x + pad,
                         baseline, text)
            else:  # cell() is slower, but uses the fallback font
                pdf.set_xy(x, y)
                pdf.cell(width, self._LINE, self._fit_slow(text, width - 2 * pad),
                         align="R" if align_right else "L")
            x += width
        pdf.line(self._MARGIN, y + self._LINE, x, y + self._LINE)

    def append(self, values: list[object]) -> None:
        if self._y > self._bottom:
            self._new_page()
        texts: list[str] = []
        for value in values:
            if value is None:
                texts.append("")
            elif isinstance(value, dt.datetime):
                texts.append(value.strftime("%Y-%m-%d %H:%M:%S"))
            else:
                texts.append(str(value))
        self._row(self._y, texts, [isinstance(v, int) for v in values], "")
        self._y += self._LINE

    def close(self) -> None:
        self._footer()
        self._pdf.output(str(self._path))


class IndexTables:
    """One index, written as ``<stem>.csv``, ``<stem>.xlsx`` and ``<stem>.pdf``."""

    def __init__(self, directory: Path, stem: str) -> None:
        self._csv = _CsvTable(directory / f"{stem}.csv", INDEX_COLUMNS)
        self._xlsx = _XlsxTable(directory / f"{stem}.xlsx", INDEX_COLUMNS)
        self._pdf = _PdfTable(
            directory / f"{stem}.pdf", stem,
            [(header, pdf_width) for header, _, _, pdf_width in INDEX_COLUMNS_PDF
             if pdf_width],
        )
        # columns kept in the PDF (width > 0)
        self._pdf_cols = [i for i, c in enumerate(INDEX_COLUMNS_PDF) if c[3]]

    def append(self, values: list[object]) -> None:
        self._csv.append(values)
        self._xlsx.append(values)
        self._pdf.append([values[i] for i in self._pdf_cols])

    def close(self) -> None:
        try:
            self._csv.close()
        finally:
            try:
                self._xlsx.close()
            finally:
                self._pdf.close()


def logical_folder(member_name: str) -> Path:
    """Map an archive member path to the mail folder it belongs to: drop the
    ``store*/part*/<box>.export/`` wrapper and the ``.msg`` suffix that marks a
    parent folder's own messages; make each folder name valid on Windows.
    ``.../paubry.export/INBOX`` -> ``INBOX``,
    ``.../paubry.export/JRES.msg`` -> ``JRES``,
    ``.../paubry.export/JRES/Conf-NG`` -> ``JRES/Conf-NG``."""
    parts = [safe_component(p) for p in raw_folder_parts(member_name)]
    return Path(*parts) if parts else Path(".")


def raw_folder_parts(member_name: str) -> list[str]:
    """The mail folder names of an archive member, as found in the archive."""
    parts = [p for p in member_name.split("/") if p not in ("", ".")]
    for i, p in enumerate(parts):
        if p.endswith(".export"):
            parts = parts[i + 1:]
            break
    else:
        parts = parts[1:]  # no .export wrapper: drop the top-level base dir
    if parts and parts[-1].endswith(".msg"):
        parts[-1] = parts[-1][:-4]
    return parts


def is_mbox_file(path: Path) -> bool:
    if not path.is_file() or path.stat().st_size == 0:
        return False
    if path.suffix.lower() in _ARCHIVE_SUFFIXES or path.suffix.lower() == ".gz":
        return False
    with path.open("rb") as fh:
        return fh.read(5) == b"From "


# --------------------------------------------------------------------------- #
# filesystem helpers
# --------------------------------------------------------------------------- #
def _clear_readonly(
    func: Callable[[str], object], path: str, _exc: BaseException
) -> None:
    """``rmtree`` error handler: drop the read-only bit and retry the failed op.

    On Windows ``os.unlink`` / ``os.rmdir`` raise ``PermissionError`` on a
    read-only entry; clearing the attribute and re-calling ``func`` gets past it.
    """
    try:
        os.chmod(path, stat.S_IWRITE)
    except OSError:
        pass
    func(path)


def robust_rmtree(path: Path, *, retries: int = 5, delay: float = 0.5) -> None:
    """``shutil.rmtree`` hardened for Windows: clear read-only bits (via
    ``_clear_readonly``) and retry a few times with growing back-off so a
    transient lock (OneDrive sync, Search indexer, antivirus, an open Explorer
    window) has a chance to release before we give up."""
    if not path.exists():
        return
    for attempt in range(1, retries + 1):
        try:
            shutil.rmtree(path, onexc=_clear_readonly)  # onexc: 3.12+
            return
        except OSError as exc:
            if attempt == retries:
                raise
            print(f"  Impossible de supprimer {path} ({exc.__class__.__name__}); "
                  f"nouvel essai dans {delay:.0f}s ({attempt}/{retries - 1}).")
            time.sleep(delay)
            delay *= 2


def rmtree_interactive(path: Path) -> None:
    """Like ``robust_rmtree`` but, when a file is still held open by another
    application (typically ``<base>.xlsx`` open in Excel), keep asking the user to
    close it and retry until the tree can be removed."""
    while path.exists():
        try:
            robust_rmtree(path)
            return
        except OSError as exc:
            locked = getattr(exc, "filename", None) or path
            print(f"Impossible de supprimer {locked} : le fichier est ouvert dans une autre application.")
            try:
                input("Fermez le fichier puis appuyez sur Entrée pour ré-essayer (Ctrl-C pour quitter)... ")
            except EOFError:
                raise SystemExit(f"Le fichier {locked} est toujours verrouillé.")


# --------------------------------------------------------------------------- #
# driver
# --------------------------------------------------------------------------- #
INDEX_COLUMNS: list[tuple[str, int, str]] = [
    # (header, maximum width, kind) -- see _XlsxTable
    ("year", 10, "text"),
    ("folder", 50, "text"),
    ("date", 22, "date"),
    ("subject", 80, "text"),
    ("from", 40, "text"),
    ("to", 60, "text"),
    ("cc", 60, "text"),
    ("bcc", 60, "text"),
    ("size", 12, "int"),
    ("attachments", 16, "int"),
    ("message_id", 60, "text"),
    ("duplicate_of", 80, "text"),
    ("zip", 30, "text"),
    ("output_file", 100, "text"),
    ("sha256", 66, "text"),
]
# the same columns, with their width in the PDF indexes (mm, 404 in all; 0 =
# left out: a SHA-256 cut to fit a column would be of no use)
INDEX_COLUMNS_PDF: list[tuple[str, int, str, float]] = [
    (*column, pdf_width) for column, pdf_width in zip(INDEX_COLUMNS, [
        8, 30, 27, 75, 35, 33, 20, 12, 10, 13, 28, 25, 22, 66, 0,
    ], strict=True)
]


def verify_zips(paths: list[Path]) -> list[str]:
    """Re-read every entry of the zips (which checks its CRC); return the
    problems found, as ``"<zip>: <error>"``."""
    infos: list[tuple[Path, list[zipfile.ZipInfo]]] = []
    for path in paths:
        with zipfile.ZipFile(path) as zf:
            infos.append((path, zf.infolist()))
    bar = ProgressBar(sum(i.file_size for _, entries in infos for i in entries),
                      show_count=False)
    problems: list[str] = []
    for path, entries in infos:
        bar.update(label=f"vérification {path.name}", force=True)
        try:
            with zipfile.ZipFile(path) as zf:
                for info in entries:
                    with zf.open(info) as fh:
                        while chunk := fh.read(1024 * 1024):
                            bar.update(add=len(chunk))
        except (zipfile.BadZipFile, OSError) as exc:
            problems.append(f"{path.name} : {exc}")
    bar.close()
    return problems


def _file_sha256(path: Path, bar: ProgressBar) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        while chunk := fh.read(1024 * 1024):
            digest.update(chunk)
            bar.update(add=len(chunk))
    return digest.hexdigest()


def write_checksums(directory: Path, sums_path: Path) -> None:
    """Write the SHA-256 of every file of ``directory`` into ``sums_path``, in
    the ``sha256sum`` format (``<hash> *<name>``), checkable with
    ``sha256sum -c`` or compared with PowerShell's ``Get-FileHash``."""
    files = sorted(f for f in directory.iterdir() if f.is_file() and f != sums_path)
    bar = ProgressBar(sum(f.stat().st_size for f in files), show_count=False)
    lines: list[str] = []
    for f in files:
        bar.update(label=f"empreinte {f.name}", force=True)
        lines.append(f"{_file_sha256(f, bar)} *{f.name}\n")
    bar.close()
    sums_path.write_text("".join(lines), encoding="utf-8", newline="\n")


def check_outputs(output_dir: Path) -> int:
    """``--check``: compare every file of every account folder of
    ``output_dir`` with its ``<account>.sha256``. Report, per account, the
    files modified, missing, or present but not listed, and the accounts with
    no checksum file (run interrupted, or older version). 0 if all is intact."""
    if not output_dir.is_dir():
        raise FileNotFoundError(f"Répertoire de sortie introuvable : {output_dir}")
    accounts = sorted(d for d in output_dir.iterdir() if d.is_dir())
    if not accounts:
        raise FileNotFoundError(f"Aucun compte dans {output_dir}")
    print(f"Vérification des empreintes dans {output_dir}")
    failed = 0
    for account in accounts:
        sums_path = account / f"{account.name}.sha256"
        if not sums_path.is_file():
            print(f"\n{account.name} : ÉCHEC, pas de fichier {sums_path.name}"
                  + (" (traitement interrompu)"
                     if any(account.glob(f"{INCOMPLETE_MARKER}*.txt")) else ""))
            failed += 1
            continue
        expected: dict[str, str] = {}
        for line in sums_path.read_text(encoding="utf-8").splitlines():
            digest, sep, name = line.partition(" *")
            if sep:
                expected[name] = digest.lower()
        present = {f.name for f in account.iterdir() if f.is_file() and f != sums_path}
        listed = sorted(n for n in expected if n in present)
        bar = ProgressBar(sum((account / n).stat().st_size for n in listed),
                          show_count=False)
        problems: list[str] = []
        for name in listed:
            bar.update(label=f"{account.name}/{name}", force=True)
            if _file_sha256(account / name, bar) != expected[name]:
                problems.append(f"modifié : {name}")
        bar.close()
        problems += [f"absent : {n}" for n in sorted(set(expected) - present)]
        problems += [f"non répertorié : {n}" for n in sorted(present - set(expected))]
        if problems:
            failed += 1
            print(f"{account.name} : ÉCHEC ({len(listed)} fichier(s) contrôlé(s))")
            for problem in problems:
                print(f"  {problem}")
        else:
            print(f"{account.name} : OK ({len(listed)} fichier(s) intact(s))")
    print(f"\nBilan : {len(accounts) - failed} compte(s) intact(s), {failed} en échec.")
    return 1 if failed else 0


# --------------------------------------------------------------------------- #
# EAD finding aid
# --------------------------------------------------------------------------- #
EAD_NS = "urn:isbn:1-931666-22-9"  # EAD 2002, XML Schema version
XLINK_NS = "http://www.w3.org/1999/xlink"
XSI_NS = "http://www.w3.org/2001/XMLSchema-instance"
EAD_SCHEMA = "http://www.loc.gov/ead/ead.xsd"
# the service that holds the archives and gives access to them
EAD_REPOSITORY = "Archives Départementales d'Ille-et-Vilaine"
# the code (ISIL, as FranceArchives writes it) of the Archives Départementales
# d'Ille-et-Vilaine, given as the agency responsible for the finding aid
EAD_AGENCY_CODE = "FRAD035"
EAD_ID_PREFIX = "ac-rennes-mail-"  # + "<base>-<date>": the finding aid's <eadid>
_FR_MONTHS = ("janvier", "février", "mars", "avril", "mai", "juin", "juillet",
              "août", "septembre", "octobre", "novembre", "décembre")


@dataclass(slots=True)
class FolderStats:
    """The messages of a mail folder for one year: their number, their size
    and the dates of the first and last ones (``None`` if none is dated)."""
    count: int = 0
    size: int = 0
    first: dt.date | None = None
    last: dt.date | None = None

    def add(self, size: int, day: dt.date | None) -> None:
        self.count += 1
        self.size += size
        self._dates(day, day)

    def merge(self, other: FolderStats) -> None:
        self.count += other.count
        self.size += other.size
        self._dates(other.first, other.last)

    def _dates(self, first: dt.date | None, last: dt.date | None) -> None:
        if first is not None:
            self.first = first if self.first is None else min(self.first, first)
        if last is not None:
            self.last = last if self.last is None else max(self.last, last)


def french_date(day: dt.date) -> str:
    return f"{'1er' if day.day == 1 else day.day} {_FR_MONTHS[day.month - 1]} {day.year}"


def ead_title(address: str, total: FolderStats, day: str) -> str:
    """The finding aid's title: "Messagerie électronique <address> <years>
    <day>", the years being "<first>-<last>", or a single year (left out if
    no message is dated)."""
    parts = ["Messagerie électronique", address]
    if total.first is not None and total.last is not None:
        first, last = total.first.year, total.last.year
        parts.append(str(first) if first == last else f"{first}-{last}")
    parts.append(day)
    return " ".join(p for p in parts if p)


def _ead(parent: ET.Element, tag: str, text: str | None = None,
         **attrs: str) -> ET.Element:
    element = ET.SubElement(parent, f"{{{EAD_NS}}}{tag}", attrs)
    element.text = text
    return element


def _ead_did(c: ET.Element, title: str, stats: FolderStats,
             unitid: str | None = None) -> ET.Element:
    """The ``<did>`` of a level: identifier, title, dates, extent."""
    did = _ead(c, "did")
    if unitid:
        _ead(did, "unitid", unitid)
    _ead(did, "unittitle", title)
    if stats.first is not None and stats.last is not None:
        text = french_date(stats.first)
        normal = stats.first.isoformat()
        if stats.last != stats.first:
            text += f" - {french_date(stats.last)}"
            normal += f"/{stats.last.isoformat()}"
        _ead(did, "unitdate", text, normal=normal, era="ce", calendar="gregorian")
    physdesc = _ead(did, "physdesc")
    _ead(physdesc, "extent", f"{thousands(stats.count)} message(s)", unit="messages")
    _ead(physdesc, "extent", human_bytes(stats.size), unit="octets")
    return did


type FolderTree = dict[str, FolderTree | FolderStats]


def folder_tree(folders: dict[str, FolderStats]) -> FolderTree:
    """Nest a year's folders (``"INBOX/Projets"``...) as they are in the
    mailbox: name -> sub-folders, the folder's own messages under ``""``."""
    tree: FolderTree = {}
    for folder, stats in folders.items():
        node = tree
        for part in [] if folder == "." else folder.split("/"):
            node = node.setdefault(part, {})  # type: ignore[assignment]
        node[""] = stats
    return tree


def tree_stats(tree: FolderTree) -> FolderStats:
    """The messages of a folder and of all its sub-folders."""
    total = FolderStats()
    for sub in tree.values():
        total.merge(sub if isinstance(sub, FolderStats) else tree_stats(sub))
    return total


def _ead_folders(parent: ET.Element, tree: FolderTree, path: str, zip_name: str) -> None:
    """A ``<c level="file">`` for each sub-folder of ``tree``, nested as the
    folders are; each one's dates and extent cover its sub-folders too."""
    for name in sorted(n for n in tree if n):
        sub = tree[name]
        assert not isinstance(sub, FolderStats)
        sub_path = f"{path}/{name}"
        c = _ead(parent, "c", level="file")
        did = _ead_did(c, name, tree_stats(sub))
        _ead(did, "physloc", f"{zip_name} : {sub_path}/")
        _ead_folders(c, sub, sub_path, zip_name)


def write_ead(path: Path, ident: str, base: str, address: str, day: str,
              archive: str, scope_label: str,
              years: dict[str, dict[str, FolderStats]], zip_names: dict[str, str],
              index_names: dict[str, str], notes: list[str]) -> None:
    """Write the finding aid of the run in EAD 2002: the mailbox as a fonds,
    one series per year (its zip and its index) and, below it, one file per
    mail folder, with their dates and extent; the messages themselves are
    described in the indexes. ``years`` maps each year ("unknown" for the
    messages with no date) and folder to its messages; ``index_names`` holds
    the global index under "" and each year's under its year; ``address`` is
    the mailbox's address and ``day`` the run's date, for the title."""
    ET.register_namespace("", EAD_NS)
    ET.register_namespace("xlink", XLINK_NS)
    ET.register_namespace("xsi", XSI_NS)
    today = dt.datetime.now().astimezone().date()
    mailbox = address or base  # the account's name if no address was found
    title = f"Messagerie électronique {mailbox}"
    trees = {year: folder_tree(years[year]) for year in sorted(years)}
    total = FolderStats()
    for tree in trees.values():
        total.merge(tree_stats(tree))

    ead = ET.Element(f"{{{EAD_NS}}}ead",
                     {f"{{{XSI_NS}}}schemaLocation": f"{EAD_NS} {EAD_SCHEMA}"})
    header = _ead(ead, "eadheader", countryencoding="iso3166-1",
                  dateencoding="iso8601", langencoding="iso639-2b",
                  repositoryencoding="iso15511", scriptencoding="iso15924")
    _ead(header, "eadid", ident, countrycode="FR", mainagencycode=EAD_AGENCY_CODE)
    _ead(_ead(_ead(header, "filedesc"), "titlestmt"), "titleproper",
         ead_title(address, total, day))
    profile = _ead(header, "profiledesc")
    creation = _ead(profile, "creation",
                    f"Instrument de recherche produit par {APP_NAME} {APP_VERSION} le ")
    _ead(creation, "date", french_date(today), normal=today.isoformat()).tail = "."
    language = _ead(profile, "langusage", "Instrument de recherche rédigé en ")
    _ead(language, "language", "français", langcode="fre", scriptcode="Latn").tail = "."

    archdesc = _ead(ead, "archdesc", level="fonds")
    did = _ead_did(archdesc, title, total, f"{base}-{day}")
    _ead(did, "origination", f"Compte de messagerie {base}", label="producteur")
    _ead(_ead(did, "repository"), "corpname", EAD_REPOSITORY)
    _ead(_ead(archdesc, "scopecontent"), "p",
         f"Messages électroniques de la boîte aux lettres {mailbox}, au format EML "
         "(RFC 5322), avec leurs pièces jointes.")
    _ead(_ead(archdesc, "arrangement"), "p",
         "Classement par année (une archive ZIP par année), puis selon la hiérarchie "
         "des dossiers de la messagerie. Les messages sans date exploitable sont "
         "regroupés à part.")
    _ead(_ead(archdesc, "otherfindaid"), "p",
         f"Index détaillé de tous les messages : {index_names['']}.csv, .xlsx et .pdf.")
    process_info = _ead(archdesc, "processinfo")
    _ead(process_info, "p",
         f"Extraction de l'archive {archive} par {APP_NAME} {APP_VERSION} le "
         f"{french_date(today)}.")
    _ead(process_info, "p", f"Années traitées : {scope_label or 'toutes'}.")
    for note in notes:
        _ead(process_info, "p", note)

    if trees:
        dsc = _ead(archdesc, "dsc")
        for year, tree in trees.items():
            label = "Messages sans date" if year == "unknown" else f"Année {year}"
            series = _ead(dsc, "c", level="series")
            series_did = _ead_did(series, label, tree_stats(tree), f"{base}-{year}")
            _ead(series_did, "dao", **{f"{{{XLINK_NS}}}type": "simple",
                                       f"{{{XLINK_NS}}}href": zip_names[year],
                                       f"{{{XLINK_NS}}}title": f"Archive ZIP ({label})"})
            _ead(_ead(series, "otherfindaid"), "p",
                 f"Index détaillé des messages : {index_names[year]}.csv, .xlsx et .pdf.")
            _ead_folders(series, tree, year, zip_names[year])

    ET.indent(ead, space="  ")
    ET.ElementTree(ead).write(path, encoding="UTF-8", xml_declaration=True)


INCOMPLETE_MARKER = "TRAITEMENT-INCOMPLET"  # + "-YYYYMMDD.txt"


def run_date() -> str:
    """The run's date, ``YYYYMMDD`` (local time), suffixed to every folder and
    file name of the output: runs of different days are kept side by side."""
    return dt.datetime.now().astimezone().strftime("%Y%m%d")


@contextlib.contextmanager
def interruption_marker(marker: Path, log_path: Path) -> Generator[None]:
    """If the block stops on any exception (Ctrl-C, disk full, crash...),
    record in the journal, and in a marker file beside the outputs, that the
    zips and indexes written so far are valid files but do not hold the
    whole mailbox; then let the exception go on."""
    try:
        yield
    except BaseException as exc:
        reason = ("arrêt demandé (Ctrl-C)" if isinstance(exc, KeyboardInterrupt)
                  else f"{exc.__class__.__name__} : {exc}")
        text = (f"Traitement interrompu le "
                f"{dt.datetime.now().astimezone():%Y-%m-%d %H:%M:%S} ({reason}).\n"
                "Les fichiers de ce dossier sont incomplets : relancer le traitement.\n")
        with contextlib.suppress(OSError):
            with log_path.open("a", encoding="utf-8", newline="\r\n") as log:
                log.write("\n" + text)
            marker.write_text(text, encoding="utf-8", newline="\r\n")
        print(f"\n{text}Voir {marker}", file=sys.stderr)
        raise


def relative_path(path: Path) -> str:
    """``path`` relative to the program's folder (``ROOT``), for the journal:
    no user name or local folder layout ends up in archived files. A path
    outside ``ROOT`` is shown by its name only."""
    try:
        return path.resolve().relative_to(ROOT.resolve()).as_posix()
    except ValueError:
        return path.name


def thousands(n: int) -> str:
    return f"{n:,}".replace(",", " ")


class Report:
    """The run's journal ``<base>.log``: a header, every anomaly met while
    processing, then the final summary (which is also shown on the console)."""

    def __init__(self, path: Path, bar: ProgressBar) -> None:
        self.path = path
        self._bar = bar
        self._fh = path.open("w", encoding="utf-8", newline="\r\n")
        self.anomalies = 0

    def write(self, text: str = "") -> None:
        """Journal only."""
        self._fh.write(text + "\n")
        self._fh.flush()

    def show(self, text: str = "") -> None:
        """Journal and console (without breaking the progress bar)."""
        self.write(text)
        self._bar.log(text)

    def anomaly(self, text: str) -> None:
        self.anomalies += 1
        self.write(f"  {text}")

    def close(self) -> None:
        self._fh.close()


def process(base: str, archives_dir: Path, tmp_dir: Path, output_dir: Path,
            limit: int | None,
            min_year: int | None = None, max_year: int | None = None,
            scope_label: str = "") -> int:
    started = time.monotonic()
    archive = find_archive(base, archives_dir)
    print(f"Archive : {archive}")

    extract_root = tmp_dir / base
    if extract_root.exists():
        print(f"Nettoyage des extractions précédentes : {extract_root}")
        rmtree_interactive(extract_root)
    extract_root.mkdir(parents=True, exist_ok=True)

    day = run_date()
    name = f"{base}-{day}"  # the run's folder, journal, global index, checksums
    base_dir = output_dir / name
    if base_dir.exists():  # an earlier run of the same day; other days are kept
        print(f"Nettoyage des sorties précédentes : {base_dir}")
        rmtree_interactive(base_dir)
    base_dir.mkdir(parents=True, exist_ok=True)

    mode: Literal["r|", "r|gz"] = "r|" if archive.suffix == ".tar" else "r|gz"
    bar = ProgressBar(archive.stat().st_size)  # measured against compressed size
    report = Report(base_dir / f"{name}.log", bar)
    report.write(f"{APP_NAME} {APP_VERSION}")
    report.write(f"Début : {dt.datetime.now().astimezone():%Y-%m-%d %H:%M:%S}")
    report.write(f"Archive : {relative_path(archive)} ({human_bytes(archive.stat().st_size)})")
    report.write(f"Années traitées : {scope_label or 'toutes'}")
    if limit is not None:
        report.write(f"Limite : {thousands(limit)} messages")
    report.write()
    report.write("Anomalies :")

    total = 0
    no_date = 0
    skipped_scope = 0
    duplicates = 0
    hit_limit = False
    first_seen: dict[str, str] = {}  # Message-ID -> "<zip>/<path in zip>"
    renamed_folders: set[str] = set()

    # the global <base>.csv/.xlsx/.pdf, plus one <base>-<year>.csv/.xlsx/.pdf
    # and one <base>-<year>.zip per year (created lazily, finalised by the ExitStack)
    tables: dict[str, IndexTables] = {}
    zips: dict[str, YearArchive] = {}
    # year -> mail folder -> its messages, for the EAD finding aid
    folder_stats: dict[str, dict[str, FolderStats]] = {}
    # how many messages are sent to each address: the most frequent one is
    # taken as the mailbox's own, for the title of the finding aid
    recipients: Counter[str] = Counter()

    # marks the outputs as partial if the run stops, once the ExitStack has
    # closed the zips and indexes
    marker = base_dir / f"{INCOMPLETE_MARKER}-{day}.txt"
    with interruption_marker(marker, report.path), contextlib.ExitStack() as outputs:
        outputs.callback(report.close)  # also on error; the summary reopens it
        index = IndexTables(base_dir, name)
        outputs.callback(index.close)

        with archive.open("rb") as raw:
            # The bar does not follow the bytes read: a member is extracted
            # in a flash, then its messages take long to process (the last
            # member, often INBOX, would show 100 % and "ETA 0s" for minutes).
            # Its share of the compressed archive is spread over its messages.
            stream = CountingStream(raw)
            with tarfile.open(fileobj=stream, mode=mode) as tar:
                for member in tar:  # sequential: extract the current one, then advance
                    if hit_limit:
                        break
                    if not member.isfile():
                        continue
                    start = stream.count
                    # filter="data" (3.12+) blocks absolute paths, traversal, specials.
                    tar.extract(member, extract_root, filter="data")
                    fpath = extract_root / member.name
                    end = stream.count
                    read = 0  # bytes of this member's messages processed so far

                    if not is_mbox_file(fpath):
                        if member.size > 0:
                            report.anomaly(f"Fichier ignoré (pas au format mbox) : {member.name}")
                        fpath.unlink()
                        bar.update(done=end)
                        continue

                    folder = logical_folder(member.name)
                    folder_posix = folder.as_posix()
                    original = "/".join(raw_folder_parts(member.name)) or "."
                    if original != folder_posix and folder_posix not in renamed_folders:
                        renamed_folders.add(folder_posix)
                        report.anomaly(f"Dossier renommé pour Windows : {original} -> {folder_posix}")
                    bar.update(label=folder_posix)
                    messages = iter_mbox_messages(fpath)
                    for msg in messages:
                        read += len(msg)
                        bar.update(done=start + (end - start) * read // max(member.size, 1))
                        meta = message_meta(msg)
                        when = meta.when
                        if when is None:
                            year, stamp = "unknown", f"unknown-{total:06d}"
                        else:
                            year, stamp = f"{when.year:04d}", when.strftime("%Y%m%d-%H%M%S")

                        if not in_year_scope(year, min_year, max_year):
                            skipped_scope += 1
                            continue

                        if when is None:
                            no_date += 1
                            report.anomaly(f"Message sans date : {folder_posix} | {meta.subject}")
                        if "\ufffd" in meta.subject:
                            report.anomaly(f"Sujet mal décodé : {folder_posix} | {meta.subject}")

                        yzip = zips.get(year)
                        if yzip is None:
                            yzip = YearArchive(base_dir / f"{base}-{year}-{day}.zip", year)
                            zips[year] = yzip
                            outputs.callback(yzip.close)
                            table = IndexTables(base_dir, f"{base}-{year}-{day}")
                            tables[year] = table
                            outputs.callback(table.close)
                        arcname = yzip.add(folder_posix, stamp, meta.subject, msg, when)
                        location = f"{yzip.path.name}/{arcname}"
                        recipients.update({a.lower() for a in meta.to_addrs.split(",") if a})
                        folder_stats.setdefault(year, {}).setdefault(
                            folder_posix, FolderStats(),
                        ).add(len(msg), None if when is None else when.date())

                        duplicate_of = ""
                        if meta.message_id:
                            duplicate_of = first_seen.setdefault(meta.message_id, location)
                            if duplicate_of == location:
                                duplicate_of = ""
                            else:
                                duplicates += 1

                        row: list[object] = [
                            year, folder_posix,
                            None if when is None else when.replace(tzinfo=None),
                            meta.subject, meta.from_addr, meta.to_addrs,
                            meta.cc_addrs, meta.bcc_addrs, len(msg), meta.attachments,
                            meta.message_id, duplicate_of, yzip.path.name, arcname,
                            hashlib.sha256(msg).hexdigest(),
                        ]
                        index.append(row)
                        tables[year].append(row)
                        total += 1
                        bar.update(msgs_add=1)
                        if limit is not None and total >= limit:
                            hit_limit = True
                            break
                    messages.close()  # release the handle (no-op if exhausted)
                    if hit_limit:
                        bar.log(f"Limite atteinte : {thousands(total)} messages.")
                    fpath.unlink()  # processed -> drop it before the next member
                    bar.update(done=end)

        bar.update(done=stream.count)
        bar.close()
        print("Écriture des index (CSV, XLSX et PDF)...")
        if not report.anomalies:
            report.write("  aucune")
    # leaving the ExitStack closed the zips and the workbooks: sizes are final

    try:
        robust_rmtree(extract_root)
    except OSError as exc:
        print(f"Attention : impossible de supprimer {extract_root} : {exc}")

    shortened = sum(z.shortened for z in zips.values())
    problems: list[str] = []
    if zips:
        print("Vérification des archives ZIP...")
        problems = verify_zips([zips[y].path for y in sorted(zips)])
    print("Écriture de l'instrument de recherche EAD...")
    ead_notes = [f"Journal du traitement et des anomalies : {name}.log.",
                 f"Empreintes SHA-256 de chaque fichier : {name}.sha256."]
    if hit_limit:
        ead_notes.append(f"Traitement partiel : arrêt après {thousands(total)} messages.")
    address = recipients.most_common(1)[0][0] if recipients else ""
    write_ead(base_dir / f"{name}.xml", f"{EAD_ID_PREFIX}{name}", base, address, day,
              archive.name, scope_label, folder_stats,
              {y: z.path.name for y, z in zips.items()},
              {"": name, **{y: f"{base}-{y}-{day}" for y in zips}}, ead_notes)
    with report.path.open("a", encoding="utf-8", newline="\r\n") as log:
        def show(text: str = "", log_text: str | None = None) -> None:
            """Console and journal; ``log_text`` replaces ``text`` in the
            journal, which only holds relative paths."""
            print(text)
            log.write((text if log_text is None else log_text) + "\n")

        show()
        done = (f"Terminé en {format_duration(time.monotonic() - started)} : "
                f"{thousands(total)} message(s) -> ")
        show(done + str(base_dir), done + relative_path(base_dir))
        if zips:
            show(f"  {'Année':<8}{'Messages':>10}  {'Zip':>10}")
            for year in sorted(zips):
                z = zips[year]
                show(f"  {year:<8}{thousands(z.count):>10}  "
                     f"{human_bytes(z.path.stat().st_size):>10}")
        show(f"  Sans date : {thousands(no_date)}")
        show(f"  Ignorés (année non traitée) : {thousands(skipped_scope)}")
        show(f"  Doublons (même Message-ID) : {thousands(duplicates)}")
        show(f"  Noms de fichiers raccourcis : {thousands(shortened)}")
        if hit_limit:
            show(f"  Limite atteinte : {thousands(total)} messages (traitement partiel)")
        show(f"  Anomalies : {thousands(report.anomalies)}")
        if problems:
            show("  Vérification des ZIP : ÉCHEC")
            for problem in problems:
                show(f"    {problem}")
        elif zips:
            show("  Vérification des ZIP : OK")
        show(f"  Instrument de recherche EAD : {name}.xml")
        show(f"  Empreintes SHA-256 : {name}.sha256")
    print("Calcul des empreintes SHA-256...")
    sums_path = base_dir / f"{name}.sha256"
    write_checksums(base_dir, sums_path)
    print(f"Journal : {report.path}")
    print(f"Empreintes : {sums_path}")
    return 1 if problems else 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="mail-extract",
        description="Traitement des archives de boites à lettres de l'Académie de Rennes, "
                    "pour archivage (extraction des fichiers au format EML, groupés par année "
                    "avec la hiérarchie d'origine des messages, et production de fichiers d'index "
                    "pour faciliter les recherches).",
    )
    default_archives_dir: Path = ROOT / "archives"
    p.add_argument("--archives-dir", type=Path, default=ROOT / "archives",
                   help=f"le répertoire où trouver les archives (par défaut : {default_archives_dir})")
    default_tmp_dir: Path = ROOT / "tmp"
    p.add_argument("--tmp-dir", type=Path, default=default_tmp_dir,
                   help=f"le répertoire temporaire d'extraction (par défaut : {default_tmp_dir})")
    default_output_dir: Path = ROOT / "output"
    p.add_argument("--output-dir", type=Path, default=default_output_dir,
                   help=f"le répertoire de sortie (par défaut : {default_output_dir})")
    p.add_argument("--limit", type=int, default=None,
                   help="le nombre maximum de messages à traiter (pour test, 0 = pas de limite)")
    p.add_argument("--check", action="store_true",
                   help="vérifier, avec les empreintes SHA-256, que les fichiers produits de "
                        "tous les comptes du répertoire de sortie n'ont pas été modifiés, "
                        "sans rien traiter")
    return p


def main(argv: list[str] | None = None) -> int:
    # Line-buffer stdout so every print() is flushed on its trailing newline
    # (progress runs on stderr; keep the two interleaving in real time).
    if isinstance(sys.stdout, io.TextIOWrapper):
        sys.stdout.reconfigure(line_buffering=True)
    args = build_parser().parse_args(argv)
    limit = args.limit or None  # 0 (or omitted) means "no limit"
    try:
        if args.check:
            return check_outputs(args.output_dir)
        base = choose_base(args.archives_dir)
        scope_label, min_year, max_year = choose_year_scope(dt.datetime.now().astimezone().year)
        with single_run(args.tmp_dir / f"{base}.lock", base):
            return process(
                base, args.archives_dir, args.tmp_dir, args.output_dir, limit,
                min_year, max_year, scope_label,
            )
    except (FileNotFoundError, tarfile.TarError, AlreadyRunning) as exc:
        print(f"Erreur : {exc}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("Arrêt du programme.")
        return 1


def _pause_on_exit() -> None:
    """Wait for Enter so a double-clicked console window stays open long enough
    to read the final report. Skipped when stdin is not interactive."""
    if sys.stdin and sys.stdin.isatty():
        try:
            input("\nPresser Entrée pour terminer... ")
        except (EOFError, KeyboardInterrupt):
            pass


if __name__ == "__main__":
    try:
        code = main()
    except SystemExit as exc:  # e.g. no archive chosen / output still locked
        if exc.code and not isinstance(exc.code, int):
            print(exc.code, file=sys.stderr)
        code = exc.code if isinstance(exc.code, int) else (0 if not exc.code else 1)
    except Exception:  # noqa: BLE001
        traceback.print_exc()
        code = 1
    _pause_on_exit()
    raise SystemExit(code)
