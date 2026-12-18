#!/usr/bin/env python3
# Karbarge Excel ra kenare script begzarid. Khorooji flashcards.apkg ast.
"""تبدیل فایل‌های اکسل کنار اسکریپت به یک بستهٔ انکی و گزارش فارسی."""

from __future__ import annotations

import hashlib
import html
import importlib
import itertools
import json
import logging
import os
import queue
import re
import shutil
import sqlite3
import subprocess
import sys
import sysconfig
import tempfile
import threading
import time
import unicodedata
import zipfile
from collections import Counter
from pathlib import Path
from urllib.parse import urlsplit


OUTPUT = "flashcards.apkg"
LOG = "log.txt"
DEFAULT_DECK = "فلش‌کارت‌های اکسل"
EXCEL_EXTENSIONS = {".xlsx", ".xlsm", ".xls", ".xlsb"}
MEDIA_EXTENSIONS = {
    "image": {".png", ".jpg", ".jpeg", ".gif", ".webp"},
    "audio": {".mp3", ".wav", ".ogg", ".m4a"},
}
HEADERS = {
    "id": "شناسه",
    "deck": "دسته",
    "kind": "نوع کارت",
    "front": "روی کارت",
    "back": "پشت کارت",
    "extra": "توضیح تکمیلی",
    "example": "مثال",
    "source": "منبع",
    "tags": "برچسب‌ها",
    "front_image": "تصویر رو",
    "back_image": "تصویر پشت",
    "front_audio": "صوت رو",
    "back_audio": "صوت پشت",
}
MEDIA_FIELDS = {
    "front_image": "image",
    "back_image": "image",
    "front_audio": "audio",
    "back_audio": "audio",
}
TYPES = {"عادی": "basic", "دوطرفه": "reverse", "جای‌خالی": "cloze"}
IGNORED_SHEETS = ("راهنما", "نمونه‌ها")
PERSIAN_NORMALIZATION = str.maketrans("يكى", "یکی")
CONTROL_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
CLOZE = re.compile(r"\{\{c([1-9][0-9]?)::([^{}]+?)\}\}", re.DOTALL)
CSS = """
.card {
  font: 20px/1.7 "Vazirmatn", Tahoma, Arial, sans-serif;
  text-align: start;
  margin: 24px;
}
.content, .details { max-width: 720px; margin: 0 auto; overflow-wrap: anywhere; }
.details { margin-top: 16px; }
.label { opacity: 0.75; font-size: 15px; }
img { display: block; max-width: 100%; max-height: 480px; margin: 12px auto; }
.cloze { color: #155e9b; font-weight: bold; }
.nightMode .cloze, .night_mode .cloze { color: #8bd1ff; }
hr { max-width: 720px; opacity: 0.5; }
"""
LEVELS = {"INFO": "اطلاع", "WARNING": "هشدار", "ERROR": "خطا"}


class RowError(ValueError):
    """خطایی که با اصلاح یکی از سلول‌های همان ردیف حل می‌شود."""

    def __init__(self, column, message):
        super().__init__(message)
        self.column = column


class PersianLogFormatter(logging.Formatter):
    def format(self, record):
        record.persian_level = LEVELS.get(record.levelname, record.levelname)
        return super().format(record)


def normalize_label(value):
    value = unicodedata.normalize("NFC", value).translate(PERSIAN_NORMALIZATION)
    return re.sub(r"[\s\u200c\u200e\u200f\ufeff_-]+", "", value).casefold()


def cell_text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def as_html(value):

    return html.escape(value).replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>")


def source_html(value):
    try:
        neshani_web = urlsplit(value)
        if neshani_web.scheme in {"http", "https"} and neshani_web.hostname and not re.search(r"\s", value):
            return f'<a href="{html.escape(value, quote=True)}">{as_html(value)}</a>'
    except ValueError:
        pass
    return as_html(value)


def show(field):
    return '<div class="content" dir="auto">{{' + field + '}}</div>'


def details(field, label):
    return (
        "{{#" + field + '}}<div class="details" dir="auto"><div class="label">'
        + label + "</div>{{" + field + "}}</div>{{/" + field + "}}"
    )


def make_models(genanki):
    supplements = details("Extra", "توضیح تکمیلی") + details("Example", "مثال") + details("Source", "منبع")
    reveal = '{{FrontSide}}<hr id="answer">'
    front, back = show("Front"), show("Back")
    cloze_front = show("cloze:Front") + show("FrontMedia")
    templates = {
        "basic": [{"name": "رو به پشت", "qfmt": front, "afmt": reveal + back + supplements}],
        "reverse": [
            {"name": "رو به پشت", "qfmt": front, "afmt": reveal + back + supplements},
            {"name": "پشت به رو", "qfmt": back, "afmt": reveal + front + supplements},
        ],
        "cloze": [
            {"name": "جای‌خالی", "qfmt": cloze_front,
             "afmt": cloze_front + '<hr id="answer">' + back + supplements},
        ],
    }
    names = {"basic": "عادی", "reverse": "دوطرفه", "cloze": "جای‌خالی"}
    return {
        kind: genanki.Model(
            3041056207310 + index,
            f"فلش‌کارت اکسل • {names[kind]}",
            fields=[{"name": name} for name in ("Front", "Back", "Extra", "Example", "Source", "FrontMedia")],
            templates=templates[kind],
            css=CSS,
            model_type=genanki.Model.CLOZE if kind == "cloze" else genanki.Model.FRONT_BACK,
        )
        for index, kind in enumerate(("basic", "reverse", "cloze"))
    }


def excel_column(index):
    horuf_sotoon = ""
    index += 1
    while index:
        index, baghimande = divmod(index - 1, 26)
        horuf_sotoon = chr(65 + baghimande) + horuf_sotoon
    return horuf_sotoon


class Progress:
    """وضعیت فعلی برای نمایش در پنجره، مستقل از گزارش متنی."""

    def __init__(self, send=None):
        self.send = send
        self.state = {
            "phase": 0, "detail": "در حال شروع برنامه", "detail_en": "Starting the converter", "fraction": 0.0,
            "files": None, "rows": None, "cards": 0, "written": False,
            "outcome": None, "rtl": False,
        }

    def update(self, **changes):
        self.state.update(changes)
        if self.send is not None:
            self.send(self.state.copy())


class DependencyError(RuntimeError):
    """نصب یا بارگذاری یکی از کتابخانه‌ها کامل نشد."""


def dependency_cache():
    local = os.environ.get("LOCALAPPDATA")
    if os.name == "nt" and local:
        base = Path(local)
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Caches"
    else:
        base = Path(os.environ.get("XDG_CACHE_HOME") or Path.home() / ".cache")
    interpreter = f"{sys.implementation.cache_tag}-{sysconfig.get_platform()}"
    return base / "ExcelToAnki" / interpreter


def install_requirement(destination, requirement, log):
    log.info("اجرای pip برای نصب «%s» در پوشهٔ اختصاصی برنامه.", requirement)
    destination.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="install-", dir=destination.parent) as temp:
        maghsad = Path(temp) / "packages"
        dastoor = [
            sys.executable, "-m", "pip", "install", "--disable-pip-version-check",
            "--no-input", "--retries", "2", "--timeout", "20",
            "--target", str(maghsad), requirement,
        ]
        try:
            natije = subprocess.run(
                dastoor, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                encoding="utf-8", errors="replace", timeout=240, check=False,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except subprocess.TimeoutExpired as exc:
            raise DependencyError(f"زمان نصب «{requirement}» تمام شد. ارتباط اینترنت را بررسی کنید.") from exc
        for khat_jari in natije.stdout.splitlines():

            log.info("جزئیات pip | %s", re.sub(r"https?://[^\s,]+", "[نشانی مخزن]", khat_jari))
        if natije.returncode:
            raise DependencyError(
                f"نصب «{requirement}» کامل نشد. اینترنت، دسترسی پوشه و وجود pip برای همین پایتون را بررسی کنید."
            )
        try:
            maghsad.rename(destination)
        except OSError:

            if not destination.is_dir():
                raise
            log.info("نسخهٔ نصب‌شده توسط اجرای هم‌زمان استفاده می‌شود.")
    log.info("نصب «%s» به پایان رسید.", requirement)


def load_dependency(module, requirement, log, progress):
    log.info("بررسی کتابخانهٔ «%s» در همین پایتون.", module)
    cached = dependency_cache() / requirement.replace("==", "-")
    if cached.is_dir():
        sys.path.insert(0, str(cached))
    try:
        loaded = importlib.import_module(module)
    except ImportError as exc:
        log.warning("بارگذاری «%s» ممکن نبود. جزئیات فنی: %s", module, exc)
        if cached.is_dir():
            raise DependencyError(
                f"نسخهٔ ذخیره‌شدهٔ «{module}» بارگذاری نشد. مسیر نصب برای بررسی: {cached}"
            ) from exc
        progress.update(detail=f"در حال نصب کتابخانهٔ {module}", detail_en=f"Installing {module}")
        install_requirement(cached, requirement, log)
        sys.path.insert(0, str(cached))
        importlib.invalidate_caches()
        try:
            loaded = importlib.import_module(module)
        except ImportError as exc:
            raise DependencyError(f"«{module}» پس از نصب باز نشد. جزئیات فنی: {exc}") from exc
    log.info("کتابخانهٔ «%s» آماده است.", module)
    return loaded


def prepare_dependencies(log, progress, graphical_persian):
    if sys.version_info < (3, 10):
        raise DependencyError("این برنامه به Python 3.10 یا جدیدتر نیاز دارد.")

    required = {"genanki": "genanki==0.13.1", "python_calamine": "python-calamine==0.6.1"}
    display = {"arabic_reshaper": "arabic-reshaper==3.0.0", "bidi": "python-bidi==0.6.7"}
    requirements = required | display if graphical_persian else required
    modules = {}
    for shomare_mored, (module, requirement) in enumerate(requirements.items()):
        progress.update(detail=f"بررسی کتابخانهٔ {module}", detail_en=f"Checking {module}",
                        fraction=shomare_mored / len(requirements))
        try:
            modules[module] = load_dependency(module, requirement, log, progress)
        except (DependencyError, OSError) as exc:
            if module in required:
                raise
            log.warning("آماده‌سازی متن فارسی پنجره کامل نشد. پنجره انگلیسی می‌ماند. جزئیات فنی: %s", exc)
    progress.update(rtl=display.keys() <= modules.keys())
    return modules["genanki"], modules["python_calamine"]


class Converter:
    def __init__(self, root, staging, genanki, log, progress):
        self.root = root
        self.staging = staging
        self.genanki = genanki
        self.log = log
        self.progress = progress
        self.models = make_models(genanki)
        self.decks = {}
        self.notes_seen = {}
        self.media_by_path = {}
        self.used_media = set()
        self.count = Counter()

    def locate_columns(self, header, offset, where, card_sheet):
        labels = {normalize_label(name): key for key, name in HEADERS.items()}
        columns, unknown = {}, []
        for index, raw in enumerate(header):
            label = cell_text(raw)
            key = labels.get(normalize_label(label))
            if key is None:
                if label:
                    unknown.append(f"{excel_column(index + offset)} ({label})")
                continue
            if key in columns:
                self.problem("%s | عنوان «%s» در ستون %s تکراری است.",
                             where, HEADERS[key], excel_column(index + offset))
                return None
            columns[key] = index

        if "front" not in columns:
            if card_sheet or columns:
                self.problem("%s | در ردیف ۱ ستون «روی کارت» پیدا نشد. عنوان‌های قالب اکسل را بررسی کنید.", where)
            else:
                self.log.info("%s | عنوان‌های قالب در ردیف ۱ پیدا نشد. از این برگه عبور شد.", where)
            return None

        for label in unknown:
            self.log.warning("%s | ستون %s خوانده نمی‌شود. املای عنوان را با قالب مقایسه کنید.", where, label)
        self.log.info("%s | ستون‌های شناسایی‌شده: %s", where, "، ".join(
            f"{excel_column(index + offset)} ({HEADERS[key]})" for key, index in columns.items()
        ))
        return columns

    def process_workbook(self, path, calamine):
        self.log.info("باز کردن فایل «%s».", path.name)
        self.progress.update(detail=f"در حال خواندن فایل «{path.name}»",
                             detail_en=f"Reading {path.name}" if path.name.isascii() else "Reading an Excel file",
                             rows=None)
        before = self.count["notes"]
        matched_before = self.count["sheets"]
        try:
            with calamine.CalamineWorkbook.from_path(str(path)) as workbook:
                for meta in workbook.sheets_metadata:
                    where = f"فایل «{path.name}» | برگه «{meta.name}»"
                    if meta.typ != calamine.SheetTypeEnum.WorkSheet:
                        self.log.info("%s | از برگهٔ غیرجدولی عبور شد.", where)
                        continue
                    if normalize_label(meta.name) in map(normalize_label, IGNORED_SHEETS):
                        self.log.info("%s | از برگهٔ راهنما یا نمونه‌ها عبور شد.", where)
                        continue
                    try:
                        self.process_sheet(workbook.get_sheet_by_name(meta.name), where)
                    except (calamine.CalamineError, OSError, ValueError, UnicodeError) as exc:
                        self.problem("%s | خواندن برگه ممکن نبود. جزئیات فنی: %s", where, exc)
        except calamine.PasswordError:
            self.problem("فایل «%s» رمزگذاری شده است. یک نسخهٔ بدون رمز ذخیره کنید.", path.name)
            return
        except (calamine.CalamineError, OSError, ValueError, UnicodeError) as exc:
            self.problem("فایل «%s» باز نشد. سالم بودن فایل و پسوند را بررسی کنید. جزئیات فنی: %s",
                         path.name, exc)
            return

        if self.count["sheets"] == matched_before:
            self.problem("فایل «%s» برگهٔ کارت قابل خواندن ندارد. عنوان‌ها را از قالب به ردیف ۱ منتقل کنید.", path.name)
        self.log.info("پایان فایل «%s» | %s یادداشت معتبر.", path.name, self.count["notes"] - before)

    def process_sheet(self, sheet, where):
        self.log.info("%s | خواندن ردیف ۱ و بررسی عنوان ستون‌ها.", where)
        card_sheet = normalize_label(sheet.name) == normalize_label("فلش‌کارت‌ها")
        if sheet.start is None or sheet.start[0] != 0:
            if card_sheet:
                self.problem("%s | ردیف ۱ خالی است. عنوان ستون‌ها را در همین ردیف بگذارید.", where)
            else:
                self.log.info("%s | ردیف ۱ خالی است. از برگه عبور شد.", where)
            return

        row_offset, column_offset = sheet.start
        header = sheet.to_python(nrows=1)[0]
        columns = self.locate_columns(header, column_offset, where, card_sheet)
        if columns is None:
            return

        self.count["sheets"] += 1
        before = self.count["notes"]
        rows = iter(sheet.iter_rows())
        next(rows, None)
        row_count = max(0, sheet.height - 1)
        self.progress.update(detail=where, detail_en="Checking rows in the current sheet", rows=row_count)
        last_update = time.monotonic()
        for number, row in enumerate(rows, start=row_offset + 2):
            if time.monotonic() - last_update >= 0.06:
                self.progress.update(rows=max(0, row_count - number + row_offset + 2),
                                     cards=self.count["cards"])
                last_update = time.monotonic()
            data = {key: cell_text(row[index]) for key, index in columns.items() if index < len(row)}
            if not any(data.values()):
                self.count["blank"] += 1
                continue
            location = f"{where} | ردیف {number}"
            self.log.info("%s | اعتبارسنجی فیلدهای کارت.", location)
            try:
                self.add_note(data, location)
            except RowError as exc:
                index = columns.get(exc.column)
                cell = f" {excel_column(index + column_offset)}{number}" if index is not None else ""
                self.problem("%s | ستون «%s»%s | %s", location, HEADERS[exc.column], cell, exc)
                self.count["bad_rows"] += 1
        self.progress.update(rows=0, cards=self.count["cards"])
        self.log.info("%s | پایان برگه | %s یادداشت معتبر.", where, self.count["notes"] - before)

    def problem(self, message, *args):
        self.count["errors"] += 1
        self.log.error(message, *args)

    def media(self, column, value, where):
        try:
            source = (self.root / value.replace("\\", "/")).resolve()
            if not source.is_relative_to(self.root) or Path(value).is_absolute():
                raise RowError(column, "مسیر رسانه باید نسبی و در پوشهٔ اسکریپت یا زیرپوشهٔ آن باشد.")
            if not source.is_file():
                raise RowError(column, f"فایل رسانه «{value}» پیدا نشد.")
            kind = MEDIA_FIELDS[column]
            suffix = source.suffix.lower()
            if suffix not in MEDIA_EXTENSIONS[kind]:
                valid = "، ".join(sorted(MEDIA_EXTENSIONS[kind]))
                raise RowError(column, f"پسوند «{suffix or 'خالی'}» پشتیبانی نمی‌شود. پسوندهای مجاز: {valid}")
            if source not in self.media_by_path:
                staged = self.staging / "media-copy"
                shutil.copyfile(source, staged)
                digest = hashlib.sha256()
                with staged.open("rb") as handle:
                    for part in iter(lambda: handle.read(1024 * 1024), b""):
                        digest.update(part)
                name = f"excel_anki_{digest.hexdigest()}{suffix}"
                staged.replace(self.staging / name)
                self.media_by_path[source] = name
        except (OSError, ValueError, RuntimeError) as exc:
            if isinstance(exc, RowError):
                raise
            raise RowError(column, f"آماده‌سازی فایل «{value}» ممکن نبود. جزئیات فنی: {exc}") from exc

        name = self.media_by_path[source]
        self.log.info("%s | رسانهٔ «%s» از ستون «%s» آماده شد.", where, value, HEADERS[column])
        if kind == "image":
            return f'<img src="{name}">', name
        return f"[sound:{name}]", name

    def add_note(self, data, where):
        for key, value in data.items():
            if CONTROL_CHARS.search(value):
                raise RowError(key, "مقدار سلول نویسهٔ کنترلی نامعتبر دارد. متن را پاک و دوباره وارد کنید.")

        kind_value = data.get("kind") or "عادی"
        kind = next((name for label, name in TYPES.items() if normalize_label(label) == normalize_label(kind_value)), None)
        if kind is None:
            raise RowError("kind", f"نوع «{kind_value}» شناخته نشد. عادی، دوطرفه یا جای‌خالی را انتخاب کنید.")

        front, back = data.get("front", ""), data.get("back", "")
        if kind == "cloze":
            self.check_cloze(front)
        elif not front and not (data.get("front_image") or data.get("front_audio")):
            raise RowError("front", "متن، تصویر یا صوت روی کارت را وارد کنید.")
        if kind != "cloze" and not back and not (data.get("back_image") or data.get("back_audio")):
            raise RowError("back", "متن، تصویر یا صوت پشت کارت را وارد کنید.")

        requested_deck = data.get("deck") or DEFAULT_DECK
        parts = [part.strip() for part in requested_deck.split("::")]
        if not all(parts) or '"' in requested_deck:
            raise RowError("deck", "نام هر بخش دسته را وارد کنید و از گیومهٔ انگلیسی استفاده نکنید.")
        deck_name = "::".join(parts)
        deck_key = unicodedata.normalize("NFC", deck_name).casefold()
        identity = data.get("id", "")
        if identity:
            identity = unicodedata.normalize("NFC", identity)
            dedup_key = ("id", identity)
            if dedup_key in self.notes_seen:
                raise RowError("id", f"شناسهٔ «{identity}» قبلاً ثبت شده است. {self.notes_seen[dedup_key]}")

        media = {}
        for column in MEDIA_FIELDS:
            if data.get(column):
                media[column] = self.media(column, data[column], where)

        if identity:
            note_key = ("id", kind, identity)
        else:
            note_key = dedup_key = (
                "auto", kind, deck_key, front, back,
                *(media.get(column, ("", ""))[1] for column in MEDIA_FIELDS),
            )
            if dedup_key in self.notes_seen:
                self.log.warning("%s | کارت با روی و پشت یکسان در همین دسته قبلاً ثبت شده است. %s",
                                 where, self.notes_seen[dedup_key])
                self.count["duplicates"] += 1
                return

        front_media = "".join(media.get(key, ("", ""))[0] for key in ("front_image", "front_audio"))
        back_media = "".join(media.get(key, ("", ""))[0] for key in ("back_image", "back_audio"))
        tags = dict.fromkeys(re.sub(r"\s+", "_", tag.strip())
                             for tag in re.split(r"[,،;؛\n]+", data.get("tags", "")) if tag.strip())
        fields = [
            as_html(front) if kind == "cloze" else as_html(front) + front_media,
            as_html(back) + back_media,
            as_html(data.get("extra", "")),
            as_html(data.get("example", "")),
            source_html(data.get("source", "")),
            front_media if kind == "cloze" else "",
        ]
        note = self.genanki.Note(
            model=self.models[kind], fields=fields, tags=list(tags),
            guid=self.genanki.guid_for(json.dumps(note_key, ensure_ascii=False)),
        )
        if deck_key not in self.decks:
            deck_id = int(hashlib.sha256(("excel_to_anki:" + deck_key).encode()).hexdigest()[:13], 16)
            self.decks[deck_key] = self.genanki.Deck(deck_id, deck_name)
            self.log.info("دستهٔ «%s» ساخته شد.", deck_name)
        deck = self.decks[deck_key]
        deck.add_note(note)
        self.notes_seen[dedup_key] = where
        self.used_media.update(name for _, name in media.values())
        self.count["notes"] += 1
        self.count["cards"] += len(note.cards)
        self.log.info("%s | یادداشت از نوع «%s» در دستهٔ «%s» ثبت شد. تعداد کارت: %s، برچسب: %s، رسانه: %s.",
                      where, kind_value, deck.name, len(note.cards), len(tags), len(media))

    @staticmethod
    def check_cloze(front):
        syntax_help = "از الگوی {{c1::پاسخ}} یا {{c1::پاسخ::راهنما}} با شمارهٔ ۱ تا ۹۹ به رقم انگلیسی استفاده کنید."
        tatabogh_ha = list(CLOZE.finditer(front))
        baghimande = CLOZE.sub("", front)
        if not tatabogh_ha or "{{" in baghimande or "}}" in baghimande:
            raise RowError("front", f"ساختار جای‌خالی معتبر نیست. {syntax_help}")
        for match in tatabogh_ha:
            answer, separator, hint = match[2].partition("::")
            if not answer.strip() or (separator and (not hint.strip() or "::" in hint)):
                raise RowError("front", f"متن پاسخ یا راهنمای جای‌خالی معتبر نیست. {syntax_help}")

    def write_package(self):
        names = sorted(self.used_media)
        database = self.staging / "collection.anki2"
        staged_package = self.staging / OUTPUT
        self.log.info("نوشتن پایگاه انکی برای %s دسته، %s یادداشت و %s کارت.",
                      len(self.decks), self.count["notes"], self.count["cards"])
        self.progress.update(phase=2, detail="نوشتن پایگاه کارت‌های انکی",
                             detail_en="Writing the Anki collection", fraction=0.0, rows=None)
        package = self.genanki.Package(list(self.decks.values()))
        timestamp = time.time()
        connection = sqlite3.connect(database)
        try:
            with connection:
                package.write_to_db(connection.cursor(), timestamp, itertools.count(int(timestamp * 1000)))
        finally:
            connection.close()

        self.log.info("بسته‌بندی پایگاه و %s فایل رسانه در «%s».", len(names), OUTPUT)
        self.progress.update(detail="فشرده‌سازی بسته و رسانه‌ها",
                             detail_en="Packaging the collection and media", fraction=0.45)
        with zipfile.ZipFile(staged_package, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            archive.write(database, "collection.anki2")
            archive.writestr("media", json.dumps(dict(enumerate(names))))
            for shomare_mored, nam_mored in enumerate(names):
                archive.write(self.staging / nam_mored, str(shomare_mored))
                if (shomare_mored + 1) % 25 == 0:
                    self.progress.update(detail=f"فایل‌های رسانهٔ باقی‌مانده: {len(names) - shomare_mored - 1}",
                                         detail_en=f"Media files remaining: {len(names) - shomare_mored - 1}",
                                         fraction=0.45 + 0.45 * (shomare_mored + 1) / len(names))

        self.progress.update(detail="ذخیرهٔ بستهٔ نهایی", detail_en="Saving the final package", fraction=0.95)
        final_path = self.root / OUTPUT
        staged_package.replace(final_path)
        self.progress.update(written=True, fraction=1.0)
        self.log.info("بستهٔ «%s» ذخیره شد. اندازه: %s بایت.", OUTPUT, final_path.stat().st_size)

    def summarize(self):
        self.log.info(
            "خلاصهٔ اجرا | فایل اکسل: %s | برگهٔ کارت: %s | یادداشت معتبر: %s | کارت: %s | "
            "ردیف خالی: %s | ردیف دارای خطا: %s | ردیف تکراری: %s | خطاهای ثبت‌شده: %s",
            *(self.count[key] for key in ("files", "sheets", "notes", "cards", "blank", "bad_rows", "duplicates", "errors")),
        )


def run(root, log, progress, graphical_persian):
    log.info("شروع اجرا | پوشهٔ ورودی و خروجی «%s».", root)
    genanki, python_calamine = prepare_dependencies(log, progress, graphical_persian)
    progress.update(phase=1, detail="پیدا کردن فایل‌های اکسل",
                    detail_en="Looking for Excel workbooks", fraction=0.0)
    log.info("جست‌وجوی فایل‌های %s در پوشهٔ اسکریپت.", "، ".join(sorted(EXCEL_EXTENSIONS)))
    files = []
    for path in sorted(root.iterdir(), key=lambda item: (item.name.casefold(), item.name)):
        if path.suffix.lower() not in EXCEL_EXTENSIONS or not path.is_file():
            continue
        if path.name.startswith("~$"):
            log.info("فایل موقت اکسل «%s» کنار گذاشته شد.", path.name)
            continue
        files.append(path)

    log.info("تعداد فایل‌های اکسل پیدا شده: %s.", len(files))
    progress.update(files=len(files))
    if not files:
        log.warning("فایل اکسل پیدا نشد. یک فایل پرشده را کنار اسکریپت قرار دهید.")
        report_no_package(root, log)
        return 1

    log.info("آماده‌سازی پوشهٔ موقت برای پایگاه و رسانه‌ها.")
    with tempfile.TemporaryDirectory(prefix=".excel_to_anki_", dir=root) as staging:
        converter = Converter(root, Path(staging), genanki, log, progress)
        converter.count["files"] = len(files)
        try:
            for completed, path in enumerate(files, 1):
                converter.process_workbook(path, python_calamine)
                progress.update(files=len(files) - completed, rows=None,
                                fraction=completed / len(files))
            if converter.count["notes"]:
                converter.write_package()
            else:
                log.warning("هیچ ردیف معتبری برای ساخت کارت پیدا نشد.")
                report_no_package(root, log)
        finally:
            converter.summarize()

    log.info("پوشهٔ موقت پاک شد.")
    return int(bool(converter.count["errors"] or not converter.count["notes"]))


def report_no_package(root, log):
    log.info("در این اجرا بسته‌ای ساخته نشد.")
    if (root / OUTPUT).exists():
        log.warning("بستهٔ «%s» در پوشه، متعلق به یک اجرای قبلی است.", OUTPUT)


def lock_log(handle):
    if os.name == "nt":
        import msvcrt
        msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
    else:
        import fcntl
        fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)


def execute(progress, display_note="", graphical_persian=False):
    root = Path(__file__).resolve().parent
    try:
        with (root / LOG).open("a+", encoding="utf-8-sig") as handle:
            handle.seek(0)
            try:
                lock_log(handle)
            except OSError:
                note = "گزارش در دسترس نیست. اگر اسکریپت در حال اجراست، تا پایان آن صبر کنید."
                progress.update(detail=note)
                print(note, file=sys.stderr)
                return 1
            handle.truncate(0)
            handle.seek(0)
            handler = logging.StreamHandler(handle)
            handler.setFormatter(PersianLogFormatter(
                "%(asctime)s | %(persian_level)s | %(message)s", "%Y-%m-%d %H:%M:%S"
            ))
            log = logging.getLogger("excel_to_anki")
            log.setLevel(logging.INFO)
            log.propagate = False
            log.addHandler(handler)
            try:
                if display_note:
                    log.warning("%s", display_note)
                kod_vaziyat = run(root, log, progress, graphical_persian)
            except DependencyError as exc:
                log.error("%s", exc)
                progress.update(detail=str(exc))
                report_no_package(root, log)
                kod_vaziyat = 1
            except (OSError, sqlite3.Error, zipfile.BadZipFile) as exc:
                log.error("عملیات کامل نشد. دسترسی نوشتن، فضای دیسک یا باز بودن فایل خروجی را بررسی کنید. "
                          "جزئیات فنی: %s", exc)
                kod_vaziyat = 1
            except KeyboardInterrupt:
                log.warning("اجرا توسط کاربر متوقف شد.")
                kod_vaziyat = 1
            except Exception:
                log.exception("اجرای برنامه به دلیل خطای پیش‌بینی‌نشده متوقف شد. جزئیات فنی در ادامه آمده است.")
                kod_vaziyat = 1
            finally:
                log.info("پایان اجرا.")
                log.removeHandler(handler)
                handler.close()
            return kod_vaziyat
    except OSError as exc:
        note = f"باز کردن یا نوشتن «{LOG}» ممکن نبود. مجوز پوشه را بررسی کنید."
        progress.update(detail=note)
        print(f"{note} جزئیات فنی: {exc}", file=sys.stderr)
        return 1


def persian_number(value):
    if value is None:
        return "—"
    return str(value).translate(str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹"))


class ProgressWindow:
    BACKGROUND = "#101b2a"
    CARD = "#19283b"
    TRACK = "#283c52"
    TEXT = "#f3f7fc"
    MUTED = "#b5c5d7"
    ACTIVE = "#72e0cb"
    SUCCESS = "#7de9a4"
    WARNING = "#ffca7b"
    ERROR = "#ffafaf"
    STAGES = ("آماده‌سازی", "خواندن اکسل", "ساخت بسته")

    def __init__(self, tk, root, events):
        from tkinter import font

        self.tk = tk
        family_names = set(font.families(root))
        self.font_family = next(
            (name for name in ("Tahoma", "Segoe UI", "Geeza Pro", "Noto Sans Arabic", "DejaVu Sans")
             if name in family_names),
            font.nametofont("TkDefaultFont", root=root).actual("family"),
        )
        probe = font.Font(root=root, family=self.font_family)
        self.can_shape = bool(probe.measure("ﺍﻧﮑﯽ"))
        self.shape = None
        self.bidi = None
        self.root = root
        self.events = events
        self.state = Progress().state.copy()
        self.shown = 0.0
        self.exit_code = 1
        self.phase_shifts = 0

        root.title("Excel to Anki")
        root.geometry("660x515")
        root.minsize(540, 500)
        root.configure(bg=self.BACKGROUND)
        root.protocol("WM_DELETE_WINDOW", self.close)

        body = tk.Frame(root, bg=self.BACKGROUND)
        body.pack(fill="both", expand=True, padx=30, pady=24)
        self.title = self.label(body, "Excel to Anki", 23, True)
        self.title.pack(fill="x")
        self.status = self.label(body, "", 12, color=self.MUTED)
        self.status.pack(fill="x", pady=(2, 18))

        phases = tk.Frame(body, bg=self.BACKGROUND)
        phases.pack(fill="x")
        self.phase_labels = []
        for _ in self.STAGES:
            badge = self.label(phases, "", 11, bold=True, bg=self.CARD)
            badge.configure(anchor="center", padx=8, pady=7)
            badge.pack(side="right" if self.can_shape else "left", fill="x", expand=True, padx=3)
            self.phase_labels.append(badge)

        self.bar = tk.Canvas(body, height=12, bg=self.BACKGROUND, highlightthickness=0, bd=0)
        self.bar.pack(fill="x", pady=(13, 17))

        stats = tk.Frame(body, bg=self.BACKGROUND)
        stats.pack(fill="x")
        self.values = {}
        self.captions = {}
        for key in ("files", "rows", "cards"):
            tile = tk.Frame(stats, bg=self.CARD, padx=7, pady=9)
            tile.pack(side="right" if self.can_shape else "left", fill="x", expand=True, padx=3)
            value = self.label(tile, "—", 20, bold=True, bg=self.CARD)
            value.configure(anchor="center")
            value.pack(fill="x")
            caption = self.label(tile, "", 10, color=self.MUTED, bg=self.CARD)
            caption.pack(anchor="center")
            self.captions[key] = caption
            self.values[key] = value

        self.detail = self.label(body, "", 11, color=self.MUTED)
        self.detail.configure(wraplength=540, height=3)
        self.detail.pack(fill="x", pady=6)
        body.bind("<Configure>", lambda event: self.detail.configure(wraplength=max(100, event.width)))
        self.finish_button = tk.Button(
            body, text="Close", command=self.close, state="disabled", width=10,
            bg=self.CARD, fg=self.TEXT, disabledforeground=self.MUTED, relief="flat",
            activebackground=self.TRACK, activeforeground=self.TEXT,
            font=(self.font_family, 11, "bold"), pady=4,
        )
        self.finish_button.pack(anchor="e", side="bottom")
        self.render()
        root.after(32, self.tick)

    def local(self, persian, english):
        if self.shape is None:
            return english
        try:
            visual = [self.bidi(self.shape(line), base_dir="R") for line in persian.splitlines()]
            return "\n".join(visual)
        except (AssertionError, ValueError):
            return english

    def label(self, parent, text, size, bold=False, color=None, bg=None):
        return self.tk.Label(
            parent, text=text, anchor="e" if self.can_shape else "w",
            justify="right" if self.can_shape else "left",
            fg=color or self.TEXT, bg=bg or self.BACKGROUND,
            font=(self.font_family, size, "bold" if bold else "normal"),
        )

    def close(self):
        if self.state["outcome"] is not None:
            self.root.destroy()

    def render(self):
        state = self.state
        if state["rtl"] and self.shape is None:
            from arabic_reshaper import ArabicReshaper
            from bidi.algorithm import get_display

            self.shape = ArabicReshaper(configuration={
                "delete_harakat": False, "shift_harakat_position": True,
            }).reshape
            self.bidi = get_display

        onvan = self.local("اکسل به فلش‌کارت انکی", "Excel to Anki")
        self.root.title(onvan)
        self.title.configure(text=onvan)
        self.captions["files"].configure(text=self.local("فایل‌های باقی‌مانده", "Files remaining"))
        self.captions["rows"].configure(text=self.local("ردیف‌های باقی‌مانده در برگه", "Rows left in this sheet"))
        self.captions["cards"].configure(text=self.local("کارت‌های ساخته‌شده", "Cards created"))
        self.finish_button.configure(text=self.local("بستن", "Close"))
        outcome, phase = state["outcome"], state["phase"]
        if outcome is None:
            khat_jari, color = self.local(f"مرحلهٔ {persian_number(phase + 1)} از ۳", f"Step {phase + 1} of 3"), self.ACTIVE
        elif outcome == "success":
            khat_jari, color = self.local("تبدیل کامل شد", "Conversion complete"), self.SUCCESS
        elif outcome == "partial":
            khat_jari, color = self.local("بسته ساخته شد · گزارش را بررسی کنید", "Package saved. Check the log."), self.WARNING
        else:
            khat_jari, color = self.local("تبدیل به بسته نرسید", "No new package was created"), self.ERROR
        self.status.configure(text=khat_jari, fg=color)
        english_stages = ("Setup", "Read Excel", "Build package")
        for shomare_mored, badge in enumerate(self.phase_labels):
            passed = shomare_mored < phase or outcome in {"success", "partial"}
            working = outcome is None and shomare_mored == phase
            matn_voroodi = self.local(self.STAGES[shomare_mored], english_stages[shomare_mored]) + ("  ✓" if passed else "")
            badge.configure(text=matn_voroodi, fg=self.ACTIVE if working or passed else self.MUTED,
                            bg="#163b40" if working else self.CARD)
        for kelid_dade, widget in self.values.items():
            meghdar = state[kelid_dade]
            if kelid_dade == "rows" and state["written"]:
                meghdar = 0
            widget.configure(text=self.local(persian_number(meghdar), "—" if meghdar is None else str(meghdar)))
        self.detail.configure(text=self.local(state["detail"], state["detail_en"]))
        if outcome is not None:
            self.exit_code = state["exit_code"]
            self.finish_button.configure(state="normal", bg=self.TRACK)
            self.finish_button.focus_set()

    def tick(self):
        changed = False
        while True:
            try:
                self.state = self.events.get_nowait()
                changed = True
            except queue.Empty:
                break
        if changed:
            self.render()

        state = self.state
        outcome = state["outcome"]
        maghsad = 1.0 if state["written"] else (state["phase"] + state["fraction"]) / len(self.STAGES)
        self.shown += (maghsad - self.shown) * 0.19
        if abs(maghsad - self.shown) < 0.003:
            self.shown = maghsad
        w = self.bar.winfo_width()
        noghte_payan = w * (1 - self.shown)
        self.bar.delete("all")
        self.bar.create_rectangle(0, 0, w, 12, fill=self.TRACK, width=0)
        accent = {"success": self.SUCCESS, "partial": self.WARNING, "failed": self.ERROR}.get(outcome, self.ACTIVE)
        self.bar.create_rectangle(noghte_payan, 0, w, 12, fill=accent, width=0)
        if outcome is None and w > 10:
            marker = (self.phase_shifts % 110) * (w / 110)
            self.bar.create_rectangle(max(0, w - marker - 34), 2, w - marker, 10,
                                      fill="#7ef4dc", width=0)
            self.phase_shifts += 1
        delay = 32 if outcome is None or self.shown != maghsad else 200
        self.root.after(delay, self.tick)


def run_with_window(tk, root):
    events = queue.SimpleQueue()
    window = ProgressWindow(tk, root, events)
    progress = Progress(events.put)

    def worker():
        kod_vaziyat = execute(progress, graphical_persian=window.can_shape)
        if progress.state["written"]:
            outcome = "partial" if kod_vaziyat else "success"
            detail = f"بستهٔ {OUTPUT} و گزارش فارسی {LOG} کنار اسکریپت ذخیره شدند."
            detail_en = f"{OUTPUT} and {LOG} were saved beside the script."
        else:
            outcome = "failed"
            detail = f"{progress.state['detail']}\nجزئیات را در {LOG} بررسی کنید."
            detail_en = f"See {LOG} beside the script for the detailed Persian report."
        progress.update(outcome=outcome, exit_code=kod_vaziyat, detail=detail, detail_en=detail_en)

    threading.Thread(target=worker, name="excel-to-anki").start()
    root.mainloop()
    return window.exit_code


def main():
    if "--no-gui" in sys.argv[1:]:
        return execute(Progress())

    try:
        import tkinter as tk
    except ImportError:
        return execute(Progress(), "Tkinter در این پایتون نصب نیست. تبدیل بدون پنجره اجرا می‌شود.")
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        return execute(Progress(), f"نمایش پنجره ممکن نبود. تبدیل بدون پنجره اجرا می‌شود. جزئیات فنی: {exc}")
    return run_with_window(tk, root)


if __name__ == "__main__":
    sys.exit(main())
