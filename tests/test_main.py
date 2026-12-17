"""Tests of the extraction pipeline (``python -m pytest``)."""

from __future__ import annotations

import csv
import datetime as dt
import hashlib
import io
import tarfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import openpyxl
import pytest

import main


def message(envelope: str, headers: str, body: str = "Bonjour\n") -> bytes:
    """A raw mbox message: envelope line, headers, blank line, body."""
    return f"From a@b.fr {envelope}\n{headers}\n\n{body}\n".encode()


# --------------------------------------------------------------------------- #
# mbox splitting
# --------------------------------------------------------------------------- #
def test_iter_mbox_messages_splits_on_envelope_lines(tmp_path: Path) -> None:
    mbox = tmp_path / "INBOX"
    mbox.write_bytes(
        message("Wed Nov 20 19:10:03 2019", "Subject: un")
        + message("Thu Nov 21 08:00:00 2019", "Subject: deux")
    )
    messages = list(main.iter_mbox_messages(mbox))
    assert len(messages) == 2
    assert b"Subject: un" in messages[0]
    assert b"Subject: deux" in messages[1]


def test_iter_mbox_messages_keeps_body_lines_starting_with_from(tmp_path: Path) -> None:
    body = "Bonjour\nFrom Mon Jan 06 08:00:00 2025 is not a separator here\n"
    mbox = tmp_path / "INBOX"
    mbox.write_bytes(message("Wed Nov 20 19:10:03 2019", "Subject: un", body))
    messages = list(main.iter_mbox_messages(mbox))
    assert len(messages) == 1
    assert b"is not a separator" in messages[0]


# --------------------------------------------------------------------------- #
# headers
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize(("raw", "expected"), [
    ("=?utf-8?q?R=C3=A9union?=", "Réunion"),
    ("=?iso-8859-1?q?R=E9union?=", "Réunion"),
    # announced as Latin-1, really UTF-8: the classic "RÃ©union"
    ("=?iso-8859-1?q?R=C3=A9union?=", "Réunion"),
    ("  plusieurs   espaces  ", "plusieurs espaces"),
    (None, ""),
])
def test_decode_subject(raw: str | None, expected: str) -> None:
    assert main._decode_subject(raw) == expected


def test_message_meta_reads_headers() -> None:
    raw = message(
        "Wed Nov 20 19:10:03 2019",
        "From: A <a@b.fr>\nTo: c@d.fr, e@f.fr, c@d.fr\nCc: g@h.fr\n"
        "Date: Wed, 20 Nov 2019 19:10:03 +0100\nSubject: Test\n"
        "Message-ID: <1@x>\nContent-Type: multipart/mixed; boundary=b",
        "--b\nContent-Disposition: attachment; filename=a.pdf\n\nzz\n"
        "--b\ncontent-disposition: ATTACHMENT\n\nyy\n--b--\n",
    )
    meta = main.message_meta(raw)
    assert meta.when == dt.datetime(2019, 11, 20, 19, 10, 3,
                                    tzinfo=dt.timezone(dt.timedelta(hours=1)))
    assert meta.subject == "Test"
    assert meta.from_addr == "a@b.fr"
    assert meta.to_addrs == "c@d.fr,e@f.fr"  # de-duplicated
    assert meta.cc_addrs == "g@h.fr"
    assert meta.message_id == "<1@x>"
    assert meta.attachments == 2


def test_count_attachments_includes_inline_files() -> None:
    raw = message(
        "Wed Nov 20 19:10:03 2019",
        "MIME-Version: 1.0\nContent-Type: multipart/mixed; boundary=b",
        "--b\nContent-Type: text/plain\n\ntexte\n"
        "--b\nContent-Type: image/png; name=logo.png\n"
        "Content-Disposition: inline; filename=logo.png\n\nxx\n"
        "--b\nContent-Type: application/pdf; name=old-style.pdf\n\nyy\n"
        "--b\nContent-Disposition: attachment\n\nzz\n"
        "--b--\n",
    )
    assert main.count_attachments(raw) == 3  # the text part is not one


def test_message_meta_falls_back_to_envelope_date() -> None:
    meta = main.message_meta(message("Wed Nov 20 19:10:03 2019", "Date: n'importe quoi"))
    assert meta.when == dt.datetime(2019, 11, 20, 19, 10, 3)  # noqa: DTZ001 (naive)


def test_message_meta_without_any_date() -> None:
    meta = main.message_meta(message("Mon Feb 30 10:00:00 2019", "Subject: x"))
    assert meta.when is None


# --------------------------------------------------------------------------- #
# year scope, names and paths
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize(("year", "min_year", "max_year", "expected"), [
    ("2019", None, None, True),
    ("2019", 2020, None, False),
    ("2021", None, 2020, False),
    ("2020", 2020, 2020, True),
    ("unknown", 2020, 2020, True),  # always processed
])
def test_in_year_scope(year: str, min_year: int | None, max_year: int | None,
                       expected: bool) -> None:
    assert main.in_year_scope(year, min_year, max_year) is expected


@pytest.mark.parametrize(("member", "expected"), [
    ("store14/part144/paubry.export/INBOX", "INBOX"),
    ("store14/part144/paubry.export/JRES.msg", "JRES"),
    ("store14/part144/paubry.export/JRES/Conf-NG", "JRES/Conf-NG"),
    ("store14/part144/paubry.export/CON", "_CON"),
    ("store14/part144/paubry.export/A: b. ", "A_ b"),
    ("paubry/INBOX", "INBOX"),  # no .export wrapper
])
def test_logical_folder(member: str, expected: str) -> None:
    assert main.logical_folder(member).as_posix() == expected


@pytest.mark.parametrize(("name", "expected"), [
    ("nul", "_nul"),
    ("aux.txt", "_aux.txt"),
    ("COM1", "_COM1"),
    ("Console", "Console"),
    ("...", "_"),
    ('a<b>c:"d', "a_b_c__d"),
])
def test_safe_component(name: str, expected: str) -> None:
    assert main.safe_component(name) == expected


def test_sanitize() -> None:
    assert main.sanitize("Re: a/b?") == "Re_ a_b_"
    assert main.sanitize("   ") == "no-subject"
    assert main.sanitize("x" * 200) == "x" * 120
    assert main.sanitize("fin. ") == "fin"


# naive datetimes on purpose: a message's own wall time
@pytest.mark.parametrize(("when", "expected"), [
    (dt.datetime(2019, 11, 20, 19, 10, 3), (2019, 11, 20, 19, 10, 3)),  # noqa: DTZ001
    (dt.datetime(1975, 1, 6, 8, 0, 0), (1980, 1, 1, 0, 0, 0)),  # noqa: DTZ001
    (dt.datetime(2200, 1, 1), (2107, 12, 31, 23, 59, 58)),  # noqa: DTZ001
])
def test_zip_date_time(when: dt.datetime, expected: tuple[int, ...]) -> None:
    assert main.zip_date_time(when) == expected


def test_relative_path(tmp_path: Path) -> None:
    assert main.relative_path(main.ROOT / "output" / "paubry") == "output/paubry"
    assert main.relative_path(tmp_path / "ailleurs.tgz") == "ailleurs.tgz"


# --------------------------------------------------------------------------- #
# zips
# --------------------------------------------------------------------------- #
def test_year_archive_names(tmp_path: Path) -> None:
    yzip = main.YearArchive(tmp_path / "b-2020.zip", "2020")
    when = dt.datetime(2020, 1, 2, 3, 4, 5)  # noqa: DTZ001 (naive)
    first = yzip.add("INBOX", "20200102-030405", "Sujet", b"1", when)
    second = yzip.add("INBOX", "20200102-030405", "SUJET", b"2", when)  # same, case aside
    long_name = yzip.add("A/" + "B" * 150, "20200102-030405", "S" * 120, b"3", when)
    root = yzip.add(".", "20200102-030405", "racine", b"4", None)
    yzip.close()
    assert first == "2020/INBOX/20200102-030405_Sujet.eml"
    assert second == "2020/INBOX/20200102-030405_SUJET_1.eml"
    assert long_name.endswith("_" + "S" * 20 + ".eml")  # subject cut to its minimum
    assert root == "2020/20200102-030405_racine.eml"
    assert yzip.count == 4
    assert yzip.shortened == 1
    with zipfile.ZipFile(tmp_path / "b-2020.zip") as zf:
        assert zf.read(first) == b"1"
        assert zf.getinfo(first).date_time == (2020, 1, 2, 3, 4, 4)  # 2 s resolution


def test_verify_zips_detects_corruption(tmp_path: Path) -> None:
    path = tmp_path / "b-2020.zip"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("2020/a.eml", b"x" * 10_000)
    assert main.verify_zips([path]) == []
    data = bytearray(path.read_bytes())
    data[60] ^= 0xFF  # inside the compressed data
    path.write_bytes(bytes(data))
    assert main.verify_zips([path])


def test_single_run_refuses_a_second_run(tmp_path: Path) -> None:
    lock = tmp_path / "paubry.lock"
    with main.single_run(lock, "paubry"):
        with pytest.raises(main.AlreadyRunning), main.single_run(lock, "paubry"):
            pass
        assert lock.exists()  # the refused run leaves the lock file alone
    with main.single_run(lock, "paubry"):  # released: usable again
        pass
    assert not lock.exists()


# --------------------------------------------------------------------------- #
# whole run
# --------------------------------------------------------------------------- #
def make_archive(path: Path) -> None:
    inbox = (
        message("Wed Nov 20 19:10:03 2019",
                "Date: Wed, 20 Nov 2019 19:10:03 +0100\nSubject: Un\nMessage-ID: <1@x>\n"
                "To: Pascal <Paubry@ac-rennes.fr>, autre@ac-rennes.fr")
        + message("Mon Jan 06 08:00:00 2025",
                  "Date: Mon, 06 Jan 2025 08:00:00 +0100\nSubject: Deux\nMessage-ID: <2@x>\n"
                  "To: paubry@ac-rennes.fr")
        + message("Mon Feb 30 10:00:00 2019", "Subject: Sans date")
    )
    copy = message("Wed Nov 20 19:10:03 2019",
                   "Date: Wed, 20 Nov 2019 19:10:03 +0100\nSubject: Copie\nMessage-ID: <1@x>")
    members = {
        "store0/part0/paubry.export/INBOX": inbox,
        "store0/part0/paubry.export/JRES.msg": b"",
        "store0/part0/paubry.export/JRES/Conf": copy,
        "store0/part0/paubry.export/README.txt": b"pas un mbox",
    }
    with tarfile.open(path, "w:gz") as tar:
        for name, data in members.items():
            info = tarfile.TarInfo(name)
            info.size = len(data)
            tar.addfile(info, io.BytesIO(data))


@pytest.fixture(autouse=True)
def fixed_run_date(monkeypatch: pytest.MonkeyPatch) -> None:
    """Every output name ends with the run's date: make it predictable."""
    monkeypatch.setattr(main, "run_date", lambda: "20261217")


def test_process(tmp_path: Path) -> None:
    archives = tmp_path / "archives"
    archives.mkdir()
    make_archive(archives / "paubry.tgz")
    out = tmp_path / "output"

    code = main.process("paubry", archives, tmp_path / "tmp", out, None,
                        None, 2025, "test")

    assert code == 0
    base = out / "paubry-20261217"
    names = sorted(p.name for p in base.iterdir())
    assert names == sorted([
        "paubry-20261217.log", "paubry-20261217.sha256", "paubry-20261217.csv",
        "paubry-20261217.xlsx", "paubry-20261217.pdf",
        "paubry-20261217.xml",
        *(f"paubry-{y}-20261217.{ext}" for y in ("2019", "2025", "unknown")
          for ext in ("csv", "xlsx", "pdf", "zip")),
    ])
    assert not (tmp_path / "tmp" / "paubry").exists()

    with zipfile.ZipFile(base / "paubry-2019-20261217.zip") as zf:
        assert sorted(zf.namelist()) == [
            "2019/INBOX/20191120-191003_Un.eml",
            "2019/JRES/Conf/20191120-191003_Copie.eml",
        ]

    rows = list(openpyxl.load_workbook(base / "paubry-20261217.xlsx").active.iter_rows(values_only=True))
    header, data = rows[0], rows[1:]
    assert len(data) == 4
    row = dict(zip(header, data[-1], strict=True))  # the copy, read last
    assert row["duplicate_of"] == "paubry-2019-20261217.zip/2019/INBOX/20191120-191003_Un.eml"
    with zipfile.ZipFile(base / "paubry-2019-20261217.zip") as zf:
        assert row["sha256"] == hashlib.sha256(zf.read(row["output_file"])).hexdigest()

    # the CSV holds the same rows as the workbook, as text
    with (base / "paubry-20261217.csv").open(encoding="utf-8-sig", newline="") as fh:
        csv_rows = list(csv.reader(fh, delimiter=";"))
    assert tuple(csv_rows[0]) == header
    assert [
        ["" if v is None else f"{v:%Y-%m-%d %H:%M:%S}" if isinstance(v, dt.datetime) else str(v)
         for v in r]
        for r in data
    ] == csv_rows[1:]

    log = (base / "paubry-20261217.log").read_text(encoding="utf-8")
    assert "Message sans date : INBOX | Sans date" in log
    assert "Fichier ignoré (pas au format mbox)" in log
    assert "Vérification des ZIP : OK" in log
    assert str(tmp_path) not in log  # relative paths only

    for line in (base / "paubry-20261217.sha256").read_text(encoding="utf-8").splitlines():
        digest, name = line.split(" *")
        assert hashlib.sha256((base / name).read_bytes()).hexdigest() == digest


EAD = {"": main.EAD_NS, "xlink": main.XLINK_NS}


def test_process_writes_an_ead_finding_aid(tmp_path: Path) -> None:
    archives = tmp_path / "archives"
    archives.mkdir()
    make_archive(archives / "paubry.tgz")
    out = tmp_path / "output"
    main.process("paubry", archives, tmp_path / "tmp", out, None, None, 2025, "test")

    root = ET.parse(out / "paubry-20261217" / "paubry-20261217.xml").getroot()
    assert root.tag == f"{{{main.EAD_NS}}}ead"
    eadid = root.find("eadheader/eadid", EAD)
    assert eadid is not None
    assert (eadid.text, eadid.get("mainagencycode")) == ("ac-rennes-mail-paubry-20261217", "FRAD035")
    assert root.findtext("eadheader/filedesc/titlestmt/titleproper", namespaces=EAD) == (
        "Messagerie électronique paubry@ac-rennes.fr 2019-2025 20261217"
    )
    fonds = root.find("archdesc", EAD)
    assert fonds is not None
    assert fonds.get("level") == "fonds"
    assert fonds.findtext("did/unitid", namespaces=EAD) == "paubry-20261217"
    assert [p.text for p in fonds.findall("processinfo/p", EAD)][1:] == [
        "Années traitées : test.",
        "Journal du traitement et des anomalies : paubry-20261217.log.",
        "Empreintes SHA-256 de chaque fichier : paubry-20261217.sha256.",
    ]
    assert fonds.findtext("did/unittitle", namespaces=EAD) == "Messagerie électronique paubry@ac-rennes.fr"
    assert fonds.findtext("scopecontent/p", namespaces=EAD) == (
        "Messages électroniques de la boîte aux lettres paubry@ac-rennes.fr, au format EML "
        "(RFC 5322), avec leurs pièces jointes."
    )
    assert fonds.findtext("did/repository/corpname", namespaces=EAD) == "Archives Départementales d'Ille-et-Vilaine"
    assert fonds.findtext("did/physdesc/extent[@unit='messages']", namespaces=EAD) == "4 message(s)"
    unitdate = fonds.find("did/unitdate", EAD)
    assert unitdate is not None
    assert unitdate.get("normal") == "2019-11-20/2025-01-06"

    series = fonds.findall("dsc/c", EAD)
    assert [c.findtext("did/unittitle", namespaces=EAD) for c in series] == [
        "Année 2019", "Année 2025", "Messages sans date",
    ]
    y2019 = series[0]
    assert y2019.get("level") == "series"
    dao = y2019.find("did/dao", EAD)
    assert dao is not None
    assert dao.get(f"{{{main.XLINK_NS}}}href") == "paubry-2019-20261217.zip"
    assert y2019.findtext("did/physdesc/extent[@unit='messages']", namespaces=EAD) == "2 message(s)"
    # the folders, nested as in the mailbox
    folders = y2019.findall("c", EAD)
    assert [c.findtext("did/unittitle", namespaces=EAD) for c in folders] == ["INBOX", "JRES"]
    conf = folders[1].find("c", EAD)
    assert conf is not None
    assert conf.get("level") == "file"
    assert conf.findtext("did/unittitle", namespaces=EAD) == "Conf"
    assert conf.findtext("did/physloc", namespaces=EAD) == "paubry-2019-20261217.zip : 2019/JRES/Conf/"
    # JRES has no message of its own: its extent is that of Conf
    assert folders[1].findtext("did/physdesc/extent[@unit='messages']", namespaces=EAD) == "1 message(s)"
    assert series[2].find("did/unitdate", EAD) is None  # no date


def test_folder_tree_and_tree_stats() -> None:
    inbox = main.FolderStats()
    inbox.add(10, dt.date(2019, 3, 1))
    conf = main.FolderStats()
    conf.add(5, dt.date(2019, 1, 2))
    conf.add(5, None)
    tree = main.folder_tree({".": main.FolderStats(), "INBOX": inbox, "JRES/Conf": conf})
    assert sorted(tree) == ["", "INBOX", "JRES"]
    total = main.tree_stats(tree)
    assert (total.count, total.size, total.first, total.last) == (
        3, 20, dt.date(2019, 1, 2), dt.date(2019, 3, 1),
    )
    assert main.ead_title("a@b.fr", total, "20261217") == (
        "Messagerie électronique a@b.fr 2019 20261217"
    )
    assert main.ead_title("", main.FolderStats(), "20261217") == "Messagerie électronique 20261217"
    assert main.french_date(dt.date(2019, 3, 1)) == "1er mars 2019"
    assert main.french_date(dt.date(2019, 12, 25)) == "25 décembre 2019"


def test_process_interrupted(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    archives = tmp_path / "archives"
    archives.mkdir()
    make_archive(archives / "paubry.tgz")
    real_meta = main.message_meta
    calls = 0

    def meta_then_ctrl_c(raw: bytes) -> main.MessageMeta:
        nonlocal calls
        calls += 1
        if calls == 2:
            raise KeyboardInterrupt
        return real_meta(raw)

    monkeypatch.setattr(main, "message_meta", meta_then_ctrl_c)
    with pytest.raises(KeyboardInterrupt):
        main.process("paubry", archives, tmp_path / "tmp", tmp_path / "output", None)

    base = tmp_path / "output" / "paubry-20261217"
    assert "arrêt demandé (Ctrl-C)" in (base / "TRAITEMENT-INCOMPLET-20261217.txt").read_text(encoding="utf-8")
    assert "Traitement interrompu" in (base / "paubry-20261217.log").read_text(encoding="utf-8")
    assert not (base / "paubry-20261217.sha256").exists()
    with zipfile.ZipFile(base / "paubry-2019-20261217.zip") as zf:  # closed properly: readable
        assert zf.namelist() == ["2019/INBOX/20191120-191003_Un.eml"]


def test_process_limit(tmp_path: Path) -> None:
    archives = tmp_path / "archives"
    archives.mkdir()
    make_archive(archives / "paubry.tgz")
    main.process("paubry", archives, tmp_path / "tmp", tmp_path / "output", 1)
    log = (tmp_path / "output" / "paubry-20261217" / "paubry-20261217.log").read_text(encoding="utf-8")
    anomalies, summary = log.split("Terminé en")
    assert "Limite atteinte" not in anomalies  # not an anomaly
    assert "Limite atteinte : 1 messages (traitement partiel)" in summary


def test_check_outputs(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    archives = tmp_path / "archives"
    archives.mkdir()
    make_archive(archives / "paubry.tgz")
    out = tmp_path / "output"
    main.process("paubry", archives, tmp_path / "tmp", out, None)
    assert main.check_outputs(out) == 0
    assert "paubry-20261217 : OK" in capsys.readouterr().out

    base = out / "paubry-20261217"
    (base / "paubry-20261217.log").write_text("modifié", encoding="utf-8")
    (base / "paubry-2025-20261217.pdf").unlink()
    (base / "ajout.txt").write_text("x", encoding="utf-8")
    (out / "autre").mkdir()  # an account without a checksum file
    assert main.check_outputs(out) == 1
    report = capsys.readouterr().out
    assert "modifié : paubry-20261217.log" in report
    assert "absent : paubry-2025-20261217.pdf" in report
    assert "non répertorié : ajout.txt" in report
    assert "autre : ÉCHEC, pas de fichier autre.sha256" in report


def test_process_keeps_other_days(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    archives = tmp_path / "archives"
    archives.mkdir()
    make_archive(archives / "paubry.tgz")
    out = tmp_path / "output"
    main.process("paubry", archives, tmp_path / "tmp", out, None)
    (out / "paubry-20261217" / "ajout.txt").write_text("x", encoding="utf-8")
    main.process("paubry", archives, tmp_path / "tmp", out, None)  # same day: replaced
    assert not (out / "paubry-20261217" / "ajout.txt").exists()
    monkeypatch.setattr(main, "run_date", lambda: "20261218")
    main.process("paubry", archives, tmp_path / "tmp", out, None)  # next day: kept
    assert sorted(p.name for p in out.iterdir()) == ["paubry-20261217", "paubry-20261218"]
    assert main.check_outputs(out) == 0


def test_csv_table_rfc4180(tmp_path: Path) -> None:
    path = tmp_path / "index.csv"
    table = main._CsvTable(path, [("subject", 80, "text"), ("date", 22, "date"),
                                  ("size", 12, "int")])
    tricky = 'Réunion; "urgent", suite\nfin' + "x" * 40000  # longer than an Excel cell
    table.append([tricky, dt.datetime(2025, 3, 4, 5, 6, 7), 1234])  # noqa: DTZ001
    table.append(["", None, 0])
    table.close()

    data = path.read_bytes()
    assert data.startswith(b"\xef\xbb\xbfsubject;date;size\r\n")  # BOM, header
    assert '"Réunion; ""urgent"", suite\nfin'.encode() in data
    with path.open(encoding="utf-8-sig", newline="") as fh:
        assert list(csv.reader(fh, delimiter=";")) == [
            ["subject", "date", "size"],
            [tricky, "2025-03-04 05:06:07", "1234"],
            ["", "", "0"],
        ]


def test_file_bars_show_no_message_count(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    """Checking the zips and hashing the files count bytes, not messages."""
    (tmp_path / "a.txt").write_bytes(b"x" * 10)
    main.write_checksums(tmp_path, tmp_path / "a.sha256")
    err = capsys.readouterr().err
    assert "empreinte a.txt" in err
    assert "msg" not in err
    bar = main.ProgressBar(10)  # the main bar keeps its message count
    bar.update(add=10, msgs_add=1, force=True)
    assert "1 msg" in capsys.readouterr().err
