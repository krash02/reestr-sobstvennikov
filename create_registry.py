#!/usr/bin/env python3
"""Создание реестра собственников из выписок ЕГРН о переходе прав."""

from __future__ import annotations

import argparse
import csv
import json
import re
import subprocess
import sys
import tempfile
from copy import copy
from dataclasses import asdict, dataclass, field
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from fractions import Fraction
from pathlib import Path
from typing import Callable, Optional

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pypdf import PdfReader


DATE_RE = r"\d{2}\.\d{2}\.\d{4}"
RECORD_RE = re.compile(r"(?<!\d)2\.(\d+)\s+правообладатель:")
TRANSITION_LABEL = (
    "дата, номер и основание государственной регистрации "
    "перехода (прекращения) права:"
)
NAME_TOKEN = r"[A-Za-zА-Яа-яЁё]+(?:-[A-Za-zА-Яа-яЁё]+)*"
PERSON_RE = re.compile(
    rf"(?P<name>{NAME_TOKEN}(?:\s+{NAME_TOKEN}){{1,3}})\.?,\s*"
    rf"(?P<birth>{DATE_RE})"
)
# В текстовых слоях стороннего OCR запятая перед датой рождения бывает
# потеряна: «Козачевко Григорий Леонидович 20.05.1954».
PERSON_NOCOMMA_RE = re.compile(
    rf"(?P<name>{NAME_TOKEN}(?:\s+{NAME_TOKEN}){{1,3}})\s+(?P<birth>{DATE_RE})"
)
EMAIL_RE = re.compile(r"(?<![\w.-])[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}(?![\w.-])", re.I)
MIN_PAGE_TEXT_CHARS = 20
MIN_PDF_TEXT_CHARS = 100

OCR_DPI = 300
# Качество Windows OCR не монотонно по DPI: фрагмент, потерянный на одном
# разрешении, может прочитаться на другом. Повторный OCR пробует эти
# разрешения по очереди, пока разбор перестаёт быть деградированным.
OCR_RETRY_DPIS = (600, 450)
OCR_MIN_PAGE_SCORE = 30
OCR_CACHE_VERSION = "OCR_CACHE_V2"
OCR_CACHE_DIR = "_ocr_cache"

PS_OCR_SCRIPT = r"""
param([string]$Dir)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
[Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
[Windows.Globalization.Language, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null

$lang = New-Object Windows.Globalization.Language('ru')
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
if ($null -eq $engine) { $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages() }
if ($null -eq $engine) { exit 3 }

Add-Type -AssemblyName System.Runtime.WindowsRuntime
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1
})[0]
function Await($op, $resultType) {
    $method = $asTaskGeneric.MakeGenericMethod($resultType)
    $task = $method.Invoke($null, @($op))
    $task.Wait()
    return $task.Result
}

Get-ChildItem -Path $Dir -Filter '*.png' | ForEach-Object {
    $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($_.FullName)) ([Windows.Storage.StorageFile])
    $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
    $outFile = Join-Path $Dir ($_.BaseName + '.txt')
    $lines = $result.Lines | ForEach-Object { $_.Text }
    [System.IO.File]::WriteAllLines($outFile, $lines, [System.Text.Encoding]::UTF8)
}
exit 0
"""


@dataclass
class Person:
    name: str
    birth_date: str = ""
    document: str = ""
    snils: str = ""
    email: str = ""


@dataclass
class RightRecord:
    number: int
    active: bool
    persons: list[Person] = field(default_factory=list)
    entity: str = ""
    ownership_type: str = ""
    share: float = 1.0
    share_text: str = "1"
    registration: str = ""
    warnings: list[str] = field(default_factory=list)


@dataclass
class Extract:
    source: str
    statement_date: str = ""
    statement_number: str = ""
    cadastral_number: str = ""
    location: str = ""
    property_number: str = ""
    property_kind: str = ""
    floor: str = ""
    area: Optional[float] = None
    no_registered_rights: bool = False
    records: list[RightRecord] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    selected: bool = True
    status: str = "Обработана"
    ocr: bool = False


@dataclass
class HouseProperty:
    cadastral_number: str
    floor: str = ""
    property_number: str = ""
    property_kind: str = ""
    area: Optional[float] = None


@dataclass
class RegistryRow:
    values: list[object]
    source: str
    statement_date: str
    cadastral_number: str
    property_number: str
    warnings: list[str] = field(default_factory=list)


def clean_text(raw: str) -> str:
    """Удаляет реквизиты подписи и склеивает переносы строк PDF."""
    raw = raw.replace("\u00a0", " ").replace("\ufeff", " ")
    kept: list[str] = []
    skip_prefixes = (
        "полное наименование должности",
        "М.П.",
        "ДОКУМЕНТ ПОДПИСАН",
        "ЭЛЕКТРОННОЙ ПОДПИСЬЮ",
        "ЭЛЕКТРОННОЙ",
        "ЭЛЕКГРОННОЙ",
        "подписью",
        "Сертификат:",
        "Сертификат.",
        "Владелец:",
        "РЕГИСТРАЦИИ, КАДАСТРА И КАРТОГРАФИИ",
        "Действителен:",
        "госуслуги",
    )
    for original_line in raw.splitlines():
        line = original_line.strip()
        if not line:
            continue
        if re.fullmatch(r"Лист\s+\d+", line):
            continue
        if any(line.startswith(prefix) for prefix in skip_prefixes):
            continue
        kept.append(line)
    result = ""
    for line in kept:
        if not result:
            result = line
        elif result.endswith("-"):
            result += line
        else:
            result += " " + line
    result = re.sub(r"\s+", " ", result).strip()
    # В части выписок перед двоеточием стоит пробел («Кадастровый номер :»).
    result = re.sub(r"\s+:\s*", ": ", result)
    return result


def parse_date(value: str) -> datetime:
    return datetime.strptime(value, "%d.%m.%Y")


def normalize_person_name(value: str) -> str:
    value = re.sub(r"\s+", " ", value).strip(" ,;:")
    return value.title()


def normalize_snils(value: str) -> str:
    digits = re.sub(r"\D", "", value)
    if len(digits) == 11:
        return f"{digits[:3]}-{digits[3:6]}-{digits[6:9]} {digits[9:]}"
    return value.strip()


# Дата выдачи документа в OCR-сканах бывает искажена («2().04.2007»),
# а перед «выдан» стоит точка вместо запятой — документ не должен
# из-за этого захватывать остаток строки (сведения о правах и т.п.).
OCR_DATE_LIKE_RE = r"[\dA-Za-z()]{1,4}\s*\.\s*[\dA-Za-z()]{1,4}\s*\.\s*(?:19|20)\d{2}"


def extract_document(segment: str) -> str:
    match = re.search(
        r"(Паспорт\b.*?|Свидетельство о рождении\b.*?)"
        rf"(?=[.,]\s*выдан\s+(?:{DATE_RE}|{OCR_DATE_LIKE_RE})|$)",
        segment,
        re.I,
    )
    if not match:
        return ""
    document = match.group(1).strip(" ,;")
    document = re.sub(
        r"^Паспорт гражданина Российской Федерации",
        "Паспорт",
        document,
        flags=re.I,
    )
    # Серия паспорта РФ — две пары цифр через пробел; в OCR и части выписок слито.
    document = re.sub(
        r"(сери[яи])\s*(\d{2})\s*(\d{2})(?!\d)",
        r"\1 \2 \3",
        document,
        flags=re.I,
    )
    document = re.sub(r"№\s*", "номер ", document)
    # OCR читает знак «№» как латинское N/No или кириллическое «Мб».
    document = re.sub(r"\b(?:[Nn][Oo]?|[ММ][бb])(?=\s*\d)", "номер ", document)
    return re.sub(r"\s+", " ", document).strip()


def parse_persons(header: str) -> list[Person]:
    matches = list(PERSON_RE.finditer(header))
    if not matches:
        matches = list(PERSON_NOCOMMA_RE.finditer(header))
    persons: list[Person] = []
    for index, match in enumerate(matches):
        end = matches[index + 1].start() if index + 1 < len(matches) else len(header)
        segment = header[match.end():end]
        snils_match = re.search(
            r"СНИЛС\s*(\d{3}\s*-?\s*\d{3}\s*-?\s*\d{3}\s*-?\s*\d{2})",
            segment,
            re.I,
        )
        emails = list(dict.fromkeys(EMAIL_RE.findall(segment)))
        raw_name = match.group("name")
        name_tokens = raw_name.split()
        # Адресный хвост перед ФИО: «…г. Калуги Вурал Рыза, 21.11.1979» —
        # токен перед именем является городом и не часть фамилии.
        prefix = header[max(0, match.start() - 12):match.start()]
        if len(name_tokens) >= 3 and re.search(
            r"(?:г|гор)\.\s*$|(?:город|области|краю|округа|округе)\s*$",
            prefix,
            re.I,
        ):
            raw_name = " ".join(name_tokens[1:])
        # У второго собственника четырёхсловное совпадение может начинаться
        # с последнего слова адреса предыдущего собственника ("... краю", "... Волгограда").
        elif (
            len(name_tokens) == 4
            and match.start() > 0
            and not re.search(r"(?:оглы|оглу|кызы|гызы)$", name_tokens[-1], re.I)
        ):
            raw_name = " ".join(name_tokens[1:])
        persons.append(
            Person(
                name=normalize_person_name(raw_name),
                birth_date=match.group("birth"),
                document=extract_document(segment),
                snils=normalize_snils(snils_match.group(1)) if snils_match else "",
                email="; ".join(emails),
            )
        )
    return persons


def parse_entity(header: str) -> str:
    value = re.split(r",\s*ИНН\s*:|[;,]\s*ОГРН\s*:|,\s*ОГРН\s*:", header, maxsplit=1, flags=re.I)[0]
    value = re.sub(r"\s+", " ", value).strip(" ,;")
    inn_match = re.search(r"\bИНН\s*:\s*(\d+)", header, re.I)
    if inn_match:
        value = f"{value}, ИНН: {inn_match.group(1)}"
    return value


def parse_record(number: int, block: str) -> RightRecord:
    header_match = re.split(r"[cс]ведения о возможности", block, maxsplit=1, flags=re.I)
    header = header_match[0].strip()
    persons = parse_persons(header)
    entity = "" if persons else parse_entity(header)

    right_match = re.search(
        r"вид зарегистрированного права, доля в праве:\s*(.*?)\s*"
        r"сведения об осуществлении",
        block,
        re.I,
    )
    right_text = right_match.group(1).strip() if right_match else ""
    right_lower = right_text.lower()
    if "долевая" in right_lower:
        ownership_type = "Долевое"
    elif "совместная" in right_lower:
        ownership_type = "Совместное"
    else:
        ownership_type = "Индивидуальное"

    share_match = re.search(r"(\d+)\s*/\s*(\d+)", right_text)
    if share_match:
        numerator, denominator = map(int, share_match.groups())
        share = numerator / denominator
        share_text = f"{numerator}/{denominator}"
    else:
        share = 1.0
        share_text = "1"

    registration_date = re.search(rf"дата государственной регистрации права:\s*({DATE_RE})", block, re.I)
    registration_number = re.search(
        r"номер государственной регистрации права:\s*(.*?)\s*"
        r"дата, номер и основание государственной регистрации",
        block,
        re.I,
    )
    registration = ""
    if registration_number:
        registration = registration_number.group(1).strip(" ,;")
    if registration_date:
        registration = f"{registration} от {registration_date.group(1)}".strip()

    if TRANSITION_LABEL in block:
        transition_tail = block.rsplit(TRANSITION_LABEL, 1)[1]
        active = re.search(DATE_RE, transition_tail) is None
    else:
        transition_tail = ""
        active = False

    warnings: list[str] = []
    if not persons and not entity:
        warnings.append("Не удалось определить правообладателя")
    if entity and not re.search(r"\bИНН\s*:\s*\d+", header, re.I):
        warnings.append(f"Не найден ИНН организации: {entity}")
    if not right_match:
        warnings.append("Не удалось определить вид права и долю")
    if not registration_date or not registration_number:
        warnings.append("Не удалось полностью определить регистрацию права")
    if TRANSITION_LABEL not in block:
        warnings.append("Нет отметки о переходе/прекращении права; запись исключена как неопределённая")
    for person in persons:
        if not person.document:
            warnings.append(f"Не найден документ: {person.name}")
        if not person.snils:
            warnings.append(f"Не найден СНИЛС: {person.name}")

    return RightRecord(
        number=number,
        active=active,
        persons=persons,
        entity=entity,
        ownership_type=ownership_type,
        share=share,
        share_text=share_text,
        registration=registration,
        warnings=warnings,
    )


EGRN_FORMAT_MARKERS = (
    "сведения об основных характеристиках объекта недвижимости",
    "правообладатель (правообладатели)",
)
EGRN_RECORD_RE = re.compile(r"(?<![\d.,])1\.(\d{1,2})\s+\S")
NOT_A_PERSON_RE = re.compile(r"договор|свидетельство|собственность|решение|выписка", re.I)
OLD_NAME_RE = re.compile(r"\bстар(?:ое|ая|ый|ые)\b", re.I)


def is_egrn_svedeniya(text: str) -> bool:
    """Признак формата «Сведения из ЕГРН» (Госуслуги) вместо выписки о переходе прав."""
    lowered = text.lower()
    return any(marker in lowered for marker in EGRN_FORMAT_MARKERS)


def parse_egrn_record(number: int, block: str) -> RightRecord:
    """Разбирает запись 1.x формата «Сведения из ЕГРН».

    Записи идут в порядке от новой к старой; действующая запись содержит
    отметку «Право на недвижимость действующее» либо не имеет даты
    прекращения права после строки «Собственность, ...».
    """
    registration_match = re.search(
        rf"Собственность\s*,\s*(?:(?P<number>\d[\d:/\-]*)\s*,\s*)?(?P<date>{DATE_RE})",
        block,
        re.I,
    )
    head = block[: registration_match.start()] if registration_match else block
    persons = [
        person
        for person in parse_persons(head)
        if not NOT_A_PERSON_RE.search(person.name)
    ]
    entity = "" if persons else parse_entity(head)

    registration = ""
    if registration_match:
        reg_number = registration_match.group("number") or ""
        registration = f"{reg_number} от {registration_match.group('date')}".strip()

    active = "право на недвижимость действующее" in block.lower()
    if not active and registration_match:
        tail = re.split(
            r"сведения о невозможности|ограничени[ея] прав|получатель выписки",
            block[registration_match.end():],
            maxsplit=1,
            flags=re.I,
        )[0]
        # Основание регистрации (договор с датой) не является датой прекращения права.
        tail = re.sub(
            rf"договор\s+[\w\-]+(?:\s+[\w\-]+){0,2}\s*,\s*{DATE_RE}",
            " ",
            tail,
            flags=re.I,
        )
        active = re.search(rf"(?<![\d.,/:]){DATE_RE}(?![\d./:])", tail) is None

    warnings: list[str] = []
    if not persons and not entity:
        warnings.append("Не удалось определить правообладателя")
    if not registration_match:
        warnings.append("Не удалось определить регистрацию права")
    elif not registration_match.group("number"):
        warnings.append("Не найден номер государственной регистрации права")
    for person in persons:
        if not person.document:
            warnings.append(f"Не найден документ: {person.name}")
        if not person.snils:
            warnings.append(f"Не найден СНИЛС: {person.name}")

    return RightRecord(
        number=number,
        active=active,
        persons=persons,
        entity=entity,
        ownership_type="Индивидуальное",
        share=1.0,
        share_text="1",
        registration=registration,
        warnings=warnings,
    )


def squash_text(text: str) -> str:
    """Текст без пробелов и пунктуации — для устойчивых к OCR маркеров."""
    return re.sub(r"[^0-9a-zа-яё]+", "", text.lower())


def is_egrn_object(text: str, from_ocr: bool = False) -> bool:
    """Признак формата «Выписка из ЕГРН об объекте недвижимости».

    В отличие от выписки о переходе прав, содержит только актуальных
    правообладателей: раздел «1 Правообладатель (правообладатели)» и
    «2 Вид, номер, дата и время государственной регистрации права».
    Маркеры проверяются и без пробелов/пунктуации: в OCR-сканах и в
    текстовых слоях стороннего OCR встречаются «Вид. номер»,
    «П равообладатель» и т.п.
    """
    lowered = text.lower()
    if "об объекте недвижимости" in lowered and "вид, номер, дата и время" in lowered:
        return True
    squashed = squash_text(text)
    return "правообладательправообладатели" in squashed and (
        "видномердатаивремя" in squashed
        or "сведенияозарегистрированныхправах" in squashed
    )


OBJECT_RIGHT_RE = re.compile(
    # Двоеточие в разделителе: OCR выдаёт «Собственность права: 50:11:...».
    rf"(?P<kind>[А-Яа-яЁёA-Za-z][А-Яа-яЁёA-Za-z ]*?)[\s,:]+"
    # Доля может стоять перед номером регистрации:
    # «Общая долевая собственность, 61/100 50-50-62/138/2010-278 28.01.2011».
    rf"(?:(?P<share>\d+\s*/\s*\d+)[\s,]+)?"
    rf"(?:(?P<number>[^\s,]*-[^\s,]+)[\s,]+)?"
    rf"(?P<date>{DATE_RE})"
    rf"(?:\s+\d{{1,2}}:\d{{2}}(?::\d{{2}})?)?",
    re.I,
)


def parse_object_records(text: str) -> list[RightRecord]:
    """Разбирает разделы правообладателей формата «об объекте недвижимости».

    Записи «1.1», «1.2» — правообладатели, «2.1», «2.2» — их права.
    Все записи этого формата действующие. Если право одно, а владельцев
    несколько (совместная собственность), они объединяются в одну запись.
    Секции «1 Правообладатель» и «2 Вид, номер, дата…» повторяются
    для каждого правообладателя — собираем их все.
    """
    holder_sections = list(
        re.finditer(
            r"1\s+Правообладатель\s*\([^)]*\)\s*:(.*?)"
            r"(?=2\s+Вид\s*,\s*номер\s*,\s*дата|$)",
            text,
            re.I,
        )
    )
    if not holder_sections:
        return []
    holder_blocks = [
        block.strip()
        for section in holder_sections
        for block in re.split(r"(?<![\d.,])1\.\d{1,2}\s+", section.group(1))
        if block.strip()
    ]
    rights: list[tuple[re.Match, str]] = []
    right_sections = list(
        re.finditer(
            r"2\s+Вид\s*,\s*номер\s*,\s*дата\s+и\s+время\s+государственной\s+"
            r"регистрации(?:\s+права)?\s*:?(.*?)(?=3\s+Сведения|$)",
            text,
            re.I,
        )
    )
    right_blocks = [
        block.strip()
        for section in right_sections
        for block in re.split(r"(?<![\d.,])2\.\d{1,2}\s+", section.group(1))
        if block.strip()
    ]
    rights = [
        (match, block)
        for block in right_blocks
        if (match := OBJECT_RIGHT_RE.search(block))
    ]

    def registration_of(index: int) -> tuple[str, str, str]:
        if not rights:
            return "", "Индивидуальное", "1"
        match, block = rights[index] if index < len(rights) else rights[0]
        kind_lower = match.group("kind").lower()
        if "долевая" in kind_lower:
            ownership_type = "Долевое"
        elif "совместная" in kind_lower:
            ownership_type = "Совместное"
        else:
            ownership_type = "Индивидуальное"
        share_text = "1"
        # Доля не должна совпадать с фрагментом номера регистрации
        # (50/117/2025-4, 50-50/001-50/062/005/2016-5849/3).
        if match.group("share"):
            share_text = re.sub(r"\s+", "", match.group("share"))
        else:
            share_match = re.search(r"(?<![\d:/-])(\d+)\s*/\s*(\d+)(?![\d/])", block)
            if share_match:
                share_text = f"{share_match.group(1)}/{share_match.group(2)}"
        number = (match.group("number") or "").strip(" ,;")
        registration = f"{number} от {match.group('date')}".strip()
        return registration, ownership_type, share_text

    holders: list[tuple[list[Person], str]] = []
    for block in holder_blocks:
        block_persons = parse_persons(block)
        block_entity = "" if block_persons else parse_entity(block)
        holders.append((block_persons, block_entity))
    persons = [person for block_persons, _ in holders for person in block_persons]
    entities = [entity for _, entity in holders if entity]
    if not persons and not entities:
        return []
    warnings: list[str] = []
    for person in persons:
        if not person.document:
            warnings.append(f"Не найден документ: {person.name}")
        if not person.snils:
            warnings.append(f"Не найден СНИЛС: {person.name}")
    for entity in entities:
        if not re.search(r"\bИНН\s*:\s*\d+", entity, re.I):
            warnings.append(f"Не найден ИНН организации: {entity}")
    if not rights:
        warnings.append("Не удалось определить регистрацию права")

    # Права и держатели идут парами (1.1+2.1, 1.2+2.2, …): каждой паре —
    # своя запись со своим видом права и долей. Совместная пара супругов
    # при этом остаётся одной записью: оба человека в одном блоке держателя.
    # Когда счёт не совпадает (например, два владельца на одно совместное
    # право), все объединяются в одну запись.
    if len(rights) == len(holder_blocks) and len(rights) > 1:
        records = []
        for index, (block_persons, block_entity) in enumerate(holders):
            registration, ownership_type, share_text = registration_of(index)
            records.append(
                RightRecord(
                    number=index + 1,
                    active=True,
                    persons=block_persons,
                    entity=block_entity,
                    ownership_type=ownership_type,
                    share=float(Fraction(share_text)),
                    share_text=share_text,
                    registration=registration,
                    warnings=list(warnings),
                )
            )
        return records
    registration, ownership_type, share_text = registration_of(0)
    return [
        RightRecord(
            number=1,
            active=True,
            persons=persons,
            entity="" if persons else " / ".join(entities),
            ownership_type=ownership_type,
            share=float(Fraction(share_text)),
            share_text=share_text,
            registration=registration,
            warnings=warnings,
        )
    ]


OCR_RIGHT_RE = re.compile(
    r"(?P<kind>Общая\s+совместная\s+собственность|Общая\s+долевая\s+собственность|Собственность)"
    rf"(?P<between>[^.;]{{0,60}}?)(?P<date>{DATE_RE})",
    re.I,
)
GOSLUGI_STATUS_RE = re.compile(
    r"Право\s+на\s+недвижимость\s*[:.]?\s*действующ\w*",
    re.I,
)
GOSLUGI_RIGHT_RE = re.compile(
    # Между видом права и датой могут быть доля, пометка «в совместной
    # собственности» и длинный номер регистрации — лимит шире OCR_RIGHT_RE.
    r"(?P<kind>Общая\s+совместная\s+собственность|Общая\s+долевая\s+собственность|Собственность)"
    rf"(?P<between>[^.;]{{0,90}}?)(?P<date>{DATE_RE})",
    re.I,
)


def parse_ocr_gosuslugi_records(tail: str) -> list[RightRecord]:
    """Табличный формат Госуслуг в OCR: строка на каждого правообладателя.

    У каждого лица свой сегмент с видом права, долей, номером и датой
    регистрации, а также статусом «Право на недвижимость действующее».
    Строки без этого статуса — прекращённые права, в реестр не идут.
    Право «в совместной собственности» объединяет владельца с супругом,
    у которого в сегменте нет своего права.
    """
    if not re.search(r"Право\s+на\s+недвижимость", tail, re.I):
        return []
    candidates: list[tuple[int, int, str, str]] = []
    for regex in (PERSON_RE, OCR_PERSON_RE):
        for match in regex.finditer(tail):
            candidates.append(
                (match.start(), match.end(), match.group("name"), match.group("birth"))
            )
    candidates.sort(key=lambda item: item[0])
    matches: list[tuple[int, int, str, str]] = []
    for candidate in candidates:
        # Дубли одного совпадения от двух шаблонов перекрываются.
        if matches and candidate[0] < matches[-1][1]:
            continue
        matches.append(candidate)

    entries: list[dict] = []
    for index, (start, end, raw_name, birth) in enumerate(matches):
        name_tokens = raw_name.split()
        # Четырёхсловное совпадение обычно захватывает мусорное слово
        # перед фамилией (обрывки e-mail, «данные» и т.п.).
        if len(name_tokens) == 4 and not re.search(
            r"(?:оглы|оглу|кызы|гызы)$", name_tokens[-1], re.I
        ):
            raw_name = " ".join(name_tokens[1:])
        name = normalize_person_name(raw_name)
        if NOT_A_PERSON_RE.search(name):
            continue
        birth_date = birth if re.fullmatch(DATE_RE, birth) else clean_ocr_birth(birth)
        entries.append({"pos": start, "end": end, "name": name, "birth": birth_date})
    # Сегменты строим только по реальным лицам: мусорные совпадения
    # («его законного Собственность») не должны обрезать соседний сегмент.
    for index, entry in enumerate(entries):
        segment = tail[entry["end"]:entries[index + 1]["pos"] if index + 1 < len(entries) else len(tail)]
        snils_match = re.search(
            r"СНИЛС\s*(\d{3}\s*-?\s*\d{3}\s*-?\s*\d{3}\s*-?\s*\d{2})",
            segment,
            re.I,
        )
        entry["person"] = Person(
            name=entry["name"],
            birth_date=entry["birth"],
            document=extract_document(segment),
            snils=normalize_snils(snils_match.group(1)) if snils_match else "",
            email="; ".join(dict.fromkeys(EMAIL_RE.findall(segment))),
        )
        entry["right"] = GOSLUGI_RIGHT_RE.search(segment)
        entry["segment"] = segment

    pending = [entry for entry in entries if entry["right"] is None]
    records: list[RightRecord] = []
    spouse_assigned = False
    for entry in entries:
        right_match = entry["right"]
        if right_match is None:
            continue
        segment = entry["segment"]
        # Прекращённое право (без статуса «действующее») — в реестр не идёт.
        if not GOSLUGI_STATUS_RE.search(segment):
            continue
        kind_lower = right_match.group("kind").lower()
        between = right_match.group("between")
        joint = "совместной собственности" in between.lower()
        if "совместная" in kind_lower or joint:
            ownership_type = "Совместное"
        elif "долевая" in kind_lower:
            ownership_type = "Долевое"
        else:
            ownership_type = "Индивидуальное"
        share_text = "1"
        if ownership_type != "Индивидуальное":
            share_match = re.search(r"(?<![\d:/-])(\d+)\s*/\s*(\d+)(?![\d/])", between)
            if share_match:
                share_text = f"{share_match.group(1)}/{share_match.group(2)}"
        number_match = re.search(
            r"\d{2}:\d{2}:\d{5,}:\d+(?:-[\d/-]+)?|\d{2}-\d{2}-[\d/]+-[\d-]+",
            between,
        )
        number = number_match.group(0) if number_match else ""
        registration = f"{number} от {right_match.group('date')}".strip()
        persons = [entry["person"]]
        if joint and pending and not spouse_assigned:
            persons = sorted(
                persons + [item["person"] for item in pending],
                key=lambda person: next(
                    item["pos"] for item in entries if item["person"] is person
                ),
            )
            spouse_assigned = True
        warnings: list[str] = []
        if registration.startswith("от "):
            warnings.append("Не найден номер государственной регистрации права")
        for person in persons:
            if not person.document:
                warnings.append(f"Не найден документ: {person.name}")
            if not person.snils:
                warnings.append(f"Не найден СНИЛС: {person.name}")
        records.append(
            RightRecord(
                number=len(records) + 1,
                active=True,
                persons=persons,
                entity="",
                ownership_type=ownership_type,
                share=float(Fraction(share_text)),
                share_text=share_text,
                registration=registration,
                warnings=warnings,
            )
        )
    return records


OCR_PERSON_RE = re.compile(
    rf"(?P<name>{NAME_TOKEN}(?:\s+{NAME_TOKEN}){{1,3}})\s*,\s*"
    rf"(?P<birth>"
    rf"[0-9A-Za-zА-Яа-яЁё()\s]{{0,8}}?\d{{1,2}}\s*\.\s*[\dA-Za-z()]{{1,5}}\s*\.\s*(?:19|20)\d{{2}}"
    # Дата частично потеряна OCR: «2 1 .1987» (день и год читаются, месяц нет).
    rf"|\d(?:\s*\d)?\s*\.\s*(?:19|20)\d{{2}}"
    rf")"
)


def repair_ocr_dates(text: str) -> str:
    """Чинит типичные ошибки OCR внутри дат: «З 1.01.1983», «21.()2.1986»."""
    text = re.sub(r"(?<=[,;]\s)[Зз](?=\s*\d)", "3", text)
    text = re.sub(r"\(\)(?=\s*\d\s*\.\s*\d{4})", "0", text)
    text = re.sub(r"(?<=\d)\s+(?=\d\s*\.\s*\d{2}\s*\.\s*\d{4})", "", text)
    return text


def clean_ocr_birth(raw: str) -> str:
    """Приводит распознанную с ошибками дату рождения к ДД.ММ.ГГГГ или пусто."""
    compact = re.sub(r"\s+", "", raw).replace("()", "0")
    match = re.fullmatch(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", compact)
    if not match:
        return ""
    day, month, year = int(match.group(1)), int(match.group(2)), match.group(3)
    if not (1 <= day <= 31 and 1 <= month <= 12):
        return ""
    return f"{day:02d}.{month:02d}.{year}"


def parse_ocr_object_records(text: str) -> list[RightRecord]:
    """Разбор OCR-скана выписки «об объекте недвижимости» (только актуальные права).

    При OCR таблица читается построчно: сначала заголовки и номера колонок
    (1.1, 2.1, ...), затем значения — разбор по блокам 1.1/2.1 невозможен.
    Правообладатели и право ищутся целиком в разделе «Сведения
    о зарегистрированных правах» (после получателя выписки из раздела 1).
    """
    parts = re.split(r"сведения\s+о\s+зарегистрированных\s+правах", text, maxsplit=1, flags=re.I)
    tail = repair_ocr_dates(parts[1] if len(parts) == 2 else text)
    gosuslugi_records = parse_ocr_gosuslugi_records(tail)
    if gosuslugi_records:
        return gosuslugi_records

    persons: list[Person] = []
    seen: set[str] = set()
    for person in parse_persons(tail):
        if NOT_A_PERSON_RE.search(person.name):
            continue
        key = person.name.lower()
        if key not in seen:
            seen.add(key)
            persons.append(person)
    warnings: list[str] = []
    for match in OCR_PERSON_RE.finditer(tail):
        raw_name = match.group("name")
        name_tokens = raw_name.split()
        # Четырёхсловное совпадение обычно захватывает мусорное слово
        # перед фамилией (обрывки e-mail, «данные» и т.п.).
        if len(name_tokens) == 4 and not re.search(r"(?:оглы|оглу|кызы|гызы)$", name_tokens[-1], re.I):
            raw_name = " ".join(name_tokens[1:])
        name = normalize_person_name(raw_name)
        if NOT_A_PERSON_RE.search(name) or name.lower() in seen:
            continue
        birth = clean_ocr_birth(match.group("birth"))
        warnings.append(f"Дата рождения распознана с ошибками OCR: {name} — {match.group('birth').strip()}")
        seen.add(name.lower())
        end = match.end()
        next_match = OCR_PERSON_RE.search(tail, end)
        segment = tail[end: next_match.start() if next_match else len(tail)]
        snils_match = re.search(
            r"СНИЛС\s*(\d{3}\s*-?\s*\d{3}\s*-?\s*\d{3}\s*-?\s*\d{2})",
            segment,
            re.I,
        )
        persons.append(
            Person(
                name=name,
                birth_date=birth,
                document=extract_document(segment),
                snils=normalize_snils(snils_match.group(1)) if snils_match else "",
                email="; ".join(dict.fromkeys(EMAIL_RE.findall(segment))),
            )
        )
    if not persons:
        # Правообладатель — организация: у неё нет даты рождения, поэтому
        # персонные шаблоны не срабатывают. Ищем наименование перед ИНН.
        inn_match = re.search(r"ИНН\s*:?\s*(\d{10,12})", tail, re.I)
        if not inn_match:
            return []
        prefix = tail[:inn_match.start()]
        prefix = re.split(r"правообладатель|сведения о возможности", prefix, flags=re.I)[-1]
        # OCR таблицы читает построчно: перед названием остаются номера колонок.
        prefix = re.sub(r"\b\d\.\d\.?\b", " ", prefix)
        entity = re.sub(r"\s+", " ", prefix).strip(" ,;:")
        if not entity:
            return []
        entity = f"{entity}, ИНН: {inn_match.group(1)}"
        warnings.append(f"Наименование организации распознано OCR: {entity}")
    else:
        entity = ""

    registration = ""
    ownership_type = "Индивидуальное"
    share_text = "1"
    right_match = OCR_RIGHT_RE.search(tail)
    if right_match:
        kind_lower = right_match.group("kind").lower()
        if "совместная" in kind_lower:
            ownership_type = "Совместное"
        elif "долевая" in kind_lower:
            ownership_type = "Долевое"
        number_match = re.search(
            r"\d{2}:\d{2}:\d{5,}:\d+(?:-[\d/]+)?|\d{2}-\d{2}-[\d/]+-[\d-]+",
            right_match.group("between"),
        )
        number = number_match.group(0) if number_match else ""
        registration = f"{number} от {right_match.group('date')}".strip()
        if ownership_type == "Долевое":
            share_match = re.search(r"(?<![\d:/])(\d+)\s*/\s*(\d+)(?![\d/])", right_match.group("between"))
            if share_match:
                share_text = f"{share_match.group(1)}/{share_match.group(2)}"

    if not right_match:
        warnings.append("Не удалось определить регистрацию права")
    elif registration.startswith("от "):
        warnings.append("Не найден номер государственной регистрации права")
    for person in persons:
        if not person.document:
            warnings.append(f"Не найден документ: {person.name}")
        if not person.snils:
            warnings.append(f"Не найден СНИЛС: {person.name}")

    return [
        RightRecord(
            number=1,
            active=True,
            persons=persons,
            entity=entity,
            ownership_type=ownership_type,
            share=float(Fraction(share_text)),
            share_text=share_text,
            registration=registration,
            warnings=warnings,
        )
    ]


def parse_extract_text(raw: str, source: str, from_ocr: bool = False) -> Extract:
    text = clean_text(raw)
    # В повреждённых текстовых слоях и OCR номера разбиты пробелами
    # вокруг двоеточий («50: 11 :0020213 :7998»), а даты — пробелом
    # перед точкой («06.11 .2024г.») — склеиваем обратно.
    text = re.sub(r"(?<=\d)\s*:\s*(?=\d)", ":", text)
    text = re.sub(r"(?<=\d)\s+\.(?=\d{4})", ".", text)
    if from_ocr:
        text = repair_ocr_dates(text)
    result = Extract(source=source)
    egrn_format = is_egrn_svedeniya(text)
    object_format = is_egrn_object(text, from_ocr)

    date_match = re.search(rf"({DATE_RE})г?\.\s*№\s*(КУВИ-[^\s]+)", text, re.I)
    actual_match = re.search(rf"Данные актуальны на\s*({DATE_RE})", text, re.I)
    if date_match:
        result.statement_date = date_match.group(1)
        result.statement_number = date_match.group(2)
    elif actual_match:
        result.statement_date = actual_match.group(1)
    else:
        # В OCR-сканах дата выписки отпечатана на каждом листе с «г.»,
        # а первая дата в тексте — дата присвоения кадастрового номера.
        issued_match = re.search(rf"({DATE_RE})\s*г\.", text)
        if issued_match:
            result.statement_date = issued_match.group(1)
        else:
            fallback_date = re.search(DATE_RE, text)
            if fallback_date:
                result.statement_date = fallback_date.group(0)

    cadastral_match = re.search(r"Кадастровый номер:\s*([\d:]+)", text, re.I)
    if cadastral_match:
        result.cadastral_number = cadastral_match.group(1)
    if not result.cadastral_number:
        # Формат «Сведения из ЕГРН»: значение идёт через пробел без двоеточия,
        # а в повреждённом текстовом слое вместо «:» встречается «~».
        fallback_match = re.search(
            r"Кадастровый номер[\s:]*(\d{2}[:~]\d{2}[:~]\d{5,}[:~]\d+)",
            text,
            re.I,
        )
        if fallback_match:
            result.cadastral_number = fallback_match.group(1).replace("~", ":")
    if not result.cadastral_number:
        # Иногда подпись «Кадастровый номер» искажена («Кадастровый н омер»),
        # но сам номер читается — ищем его без привязки к метке.
        matches = re.findall(r"(?<![\d:])(\d{2}:\d{2}:\d{5,}:\d+)(?![\d:])", text)
        if matches:
            result.cadastral_number = max(set(matches), key=matches.count)

    location_match = re.search(
        r"Местоположение:\s*(.*?)\s*2 Зарегистрировано:",
        text,
        re.I,
    )
    if location_match:
        result.location = location_match.group(1).strip(" ,;")
    else:
        # Объектные выписки бывают с «Адрес:» и с «Местоположение:»;
        # значение заканчивается перед «Площадь:» либо «Площадь, м2:».
        # Шаблон применяем и без признаков объектного формата: в сильно
        # искажённых текстовых слоях маркеры формата не читаются.
        address_match = re.search(
            # «Площадь» может быть искажена OCR («Площа;1ь», «Пло ща; 1ь»).
            r"(?:Адрес|Местоположение)\s*:\s*(.*?)\s*П\s*л\s*о\s*щ\s*а(?:\S\s?){0,6}\s*[,:]",
            text,
            re.I,
        )
        if address_match:
            result.location = address_match.group(1).strip(" ,;")
    if result.location and not result.property_number:
        property_match = re.search(
            r"\b(кв(?:артира)?|пом(?:ещ(?:ение)?)?|офис)\b\s*\.?\s*"
            r"(?:(?:номер|[NnНН№])\s*[:.]?\s*)*"
            r"(.+)$",
            result.location,
            re.I,
        )
        if property_match:
            result.property_number = property_match.group(2).strip(" ,;")
            result.property_kind = "Жилое" if property_match.group(1).lower() in {"кв", "квартира"} else "Нежилое"

    area_match = re.search(r"площадь\s*(\d+(?:[.,]\d+)?)\s*кв\.\s*м", text, re.I)
    if area_match:
        result.area = float(area_match.group(1).replace(",", "."))
    if object_format and result.area is None:
        area_fallback = re.search(r"Площадь\s*:\s*(\d+(?:[.,]\d+)?)", text, re.I)
        if area_fallback:
            result.area = float(area_fallback.group(1).replace(",", "."))

    floor_match = re.search(r"(\d+(?:\s*,\s*\d+)*)\s*этаж", result.location, re.I)
    if floor_match:
        result.floor = re.sub(r"\s+", "", floor_match.group(1))

    # Формат «Сведения из ЕГРН» (Госуслуги): адрес и характеристики
    # идут значениями таблицы, отдельно от подписей колонок.
    # Фолбэки только для табличных форматов: в обычных выписках «кв. N»
    # встречается в адресах собственников и даёт ложные совпадения.
    # По той же причине поиск ограничен характеристиками объекта —
    # адреса в блоке правообладателей не рассматриваются.
    if (egrn_format or object_format) and not result.property_number:
        head = re.split(r"правообладатель", text, maxsplit=1, flags=re.I)[0]
        flat_match = re.search(r"\bкв\s*\.?\s*([0-9]+[A-Za-zА-Яа-яЁё]*)\b", head, re.I)
        if flat_match:
            result.property_number = flat_match.group(1)
            result.property_kind = "Жилое"
        else:
            # Нежилые помещения нередко обозначены римскими цифрами.
            room_match = re.search(r"\bпом\b\s*\.?\s*([A-Za-zА-Яа-яЁё0-9()]+)\b", head, re.I)
            if room_match:
                result.property_number = room_match.group(1).strip(" ,;")
                result.property_kind = "Нежилое"
    if egrn_format and not result.floor:
        floor_fallback = re.search(r"\b(\d{1,2})\s*Этаж\b", text, re.I)
        if floor_fallback:
            result.floor = floor_fallback.group(1)
    if egrn_format and result.area is None:
        area_fallback = re.search(r"Этаж\s+(\d+(?:[.,]\d+)?)\s+(?:Жилое|Нежилое)", text, re.I)
        if area_fallback:
            result.area = float(area_fallback.group(1).replace(",", "."))

    result.no_registered_rights = bool(
        re.search(r"отсутствие в ЕГРН записей о\s*зарегистрированных правах", text, re.I)
        or re.search(r"Уведомление об отсутствии", text, re.I)
        # Особые отметки выписки об объекте: «Сведения, необходимые для
        # заполнения разделов: 2 - Сведения о зарегистрированных правах; …,
        # отсутствуют» — раздел 2 не формируется, зарегистрированных прав нет.
        or re.search(
            r"необходимые для заполнения раздел\w*:[^.]*\b2\s*-\s*Сведения о зарегистрированных правах[^.]*отсутствуют",
            text,
            re.I,
        )
    )

    registration_section = re.split(r"2 Зарегистрировано\s*:", text, maxsplit=1, flags=re.I)
    if len(registration_section) == 2:
        records_text = re.split(r"3 Получатель выписки", registration_section[1], maxsplit=1, flags=re.I)[0]
        matches = list(RECORD_RE.finditer(records_text))
        for index, match in enumerate(matches):
            end = matches[index + 1].start() if index + 1 < len(matches) else len(records_text)
            block = records_text[match.end():end].strip()
            result.records.append(parse_record(int(match.group(1)), block))
    elif object_format:
        result.records.extend(parse_object_records(text))
        if not result.records and from_ocr:
            result.records.extend(parse_ocr_object_records(text))
    elif egrn_format:
        matches = list(EGRN_RECORD_RE.finditer(text))
        for index, match in enumerate(matches):
            end = matches[index + 1].start() if index + 1 < len(matches) else len(text)
            block = text[match.end():end].strip()
            result.records.append(parse_egrn_record(int(match.group(1)), block))

    if not result.cadastral_number:
        result.warnings.append("Не найден кадастровый номер")
    if not result.statement_date:
        result.warnings.append("Не найдена дата выписки")
    if not result.no_registered_rights and not result.records:
        result.warnings.append("Не найдены записи о правах")
    if not result.no_registered_rights and not any(record.active for record in result.records):
        result.warnings.append("Не найдено действующих правообладателей")
    if not result.property_number and not result.no_registered_rights:
        result.warnings.append("Не удалось определить номер помещения")
    return result


def parse_pdf(path: Path) -> Extract:
    try:
        reader = PdfReader(path)
        raw = "\n".join((page.extract_text() or "") for page in reader.pages)
        result = parse_extract_text(raw, path.name)
    except Exception as exc:
        result = Extract(source=path.name, selected=False, status="Ошибка чтения")
        result.warnings.append(f"{type(exc).__name__}: {exc}")
    return result


def parse_house_row(segment: str, cadastral_number: str) -> HouseProperty:
    designation_match = re.search(r"\b(Жилое|Нежилое)\b", segment, re.I)
    prefix = segment[:designation_match.start()].strip() if designation_match else segment.strip()
    suffix = segment[designation_match.end():] if designation_match else ""
    property_kind = designation_match.group(1).title() if designation_match else ""

    floor = ""
    property_number = ""
    if "данные отсутствуют" not in prefix.lower():
        floor_match = re.match(
            r"(?P<floor>-?\d+(?:\s*,\s*(?:-?\d+|подвал\w*|цок\w*|тех\.?\s*этаж\w*))*|подвал\w*|цок\w*|тех\.?\s*этаж\w*)\s+"
            r"(?P<property>.+)$",
            prefix,
            re.I,
        )
        if floor_match:
            floor = re.sub(r"\s*,\s*", ", ", floor_match.group("floor").strip())
            property_number = floor_match.group("property").strip(" ,;")
        else:
            property_number = prefix.strip(" ,;")

    area_match = re.search(
        r"(?:данные отсутствуют|назначения|квартира|комната)\s+(\d+(?:[.,]\d+)?)",
        suffix,
        re.I,
    )
    area = float(area_match.group(1).replace(",", ".")) if area_match else None
    return HouseProperty(
        cadastral_number=cadastral_number,
        floor=floor,
        property_number=property_number,
        property_kind=property_kind,
        area=area,
    )


def parse_house_pdf(path: Path) -> dict[str, HouseProperty]:
    """Читает раздел 7 выписки на здание: этаж, номер, назначение, площадь."""
    reader = PdfReader(path)
    row_start = re.compile(r"(?<![\d:])(\d{1,3})\s+(\d{2}:\d{2}:\d{7}:\d+)\s+")
    properties: dict[str, HouseProperty] = {}
    for page in reader.pages:
        text = clean_text(page.extract_text() or "")
        matches = list(row_start.finditer(text))
        for index, match in enumerate(matches):
            end = matches[index + 1].start() if index + 1 < len(matches) else len(text)
            segment = text[match.end():end].strip()
            cadastral_number = match.group(2)
            properties[cadastral_number] = parse_house_row(segment, cadastral_number)
    if not properties:
        raise ValueError("В файле сведений о доме не найдена таблица помещений")
    missing_area = sum(item.area is None for item in properties.values())
    if missing_area:
        print(f"Внимание: у {missing_area} помещений в файле дома не распознана площадь", file=sys.stderr)
    return properties


CADASTRAL_RE = re.compile(r"^\d{2}:\d{2}:\d{5,}:\d+$")
HOUSE_TABLE_EXTENSIONS = {".xlsx", ".xlsm", ".csv"}


def clean_cell(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def read_table_rows(path: Path) -> list[list[str]]:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            return [
                [clean_cell(cell) for cell in row]
                for row in workbook.active.iter_rows(values_only=True)
            ]
        finally:
            workbook.close()
    if suffix == ".csv":
        text = None
        for encoding in ("utf-8-sig", "cp1251"):
            try:
                text = path.read_text(encoding=encoding)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            text = path.read_text(encoding="utf-8", errors="replace")
        try:
            dialect = csv.Sniffer().sniff(text[:4096], delimiters=";,\t")
        except csv.Error:
            dialect = csv.excel
        return [
            [clean_cell(cell) for cell in row]
            for row in csv.reader(text.splitlines(), dialect)
        ]
    raise ValueError(
        f"Неподдерживаемый формат файла сведений о помещениях: {path.name}. "
        "Поддерживаются PDF, XLSX и CSV."
    )


def parse_house_table(path: Path) -> dict[str, HouseProperty]:
    """Читает таблицу (xlsx/csv) с привязкой кадастровых номеров к помещениям.

    Обязательные колонки: кадастровый номер и номер помещения;
    этаж, назначение и площадь подхватываются при наличии. Строки-дубликаты
    по кадастровому номеру (несколько собственников) учитываются один раз.
    """
    rows = read_table_rows(path)
    columns: dict[str, int] = {}
    header_index: Optional[int] = None
    for index, row in enumerate(rows[:15]):
        lowered = [cell.lower() for cell in row]
        cadastral_col = next(
            (i for i, cell in enumerate(lowered) if "кадастров" in cell),
            None,
        )
        if cadastral_col is None:
            continue
        header_index = index
        columns["cadastral"] = cadastral_col
        for i, cell in enumerate(lowered):
            if i == cadastral_col or not cell:
                continue
            if "этаж" in cell:
                columns.setdefault("floor", i)
            elif "назначен" in cell or "вид помещ" in cell:
                columns.setdefault("kind", i)
            elif "площад" in cell:
                columns.setdefault("area", i)
            elif "помещ" in cell or "квартир" in cell or "комнат" in cell:
                columns.setdefault("number", i)
        break
    if header_index is None:
        raise ValueError(
            f"В файле {path.name} не найдена строка заголовков с колонкой "
            "«Кадастровый номер»"
        )
    if "number" not in columns:
        raise ValueError(
            f"В файле {path.name} не найдена колонка с номером помещения "
            "(ожидается заголовок вроде «№ помещения»)"
        )

    def cell(row: list[str], key: str) -> str:
        column = columns.get(key)
        if column is None or column >= len(row):
            return ""
        return row[column]

    properties: dict[str, HouseProperty] = {}
    duplicates = 0
    for row in rows[header_index + 1:]:
        cadastral_number = cell(row, "cadastral").strip()
        if not CADASTRAL_RE.match(cadastral_number):
            continue
        if cadastral_number in properties:
            duplicates += 1
            continue
        area = None
        area_match = re.search(r"\d+(?:[.,]\d+)?", cell(row, "area"))
        if area_match:
            area = float(area_match.group(0).replace(",", "."))
        kind = cell(row, "kind")
        kind = kind.title() if kind.lower() in {"жилое", "нежилое"} else ""
        properties[cadastral_number] = HouseProperty(
            cadastral_number=cadastral_number,
            floor=cell(row, "floor"),
            property_number=cell(row, "number").strip(" ,;"),
            property_kind=kind,
            area=area,
        )
    if not properties:
        raise ValueError(
            f"В файле {path.name} не найдено ни одной строки с кадастровым номером"
        )
    if duplicates:
        print(
            f"Внимание: {duplicates} повторных строк с теми же кадастровыми номерами "
            "пропущены (несколько собственников одного помещения)",
            file=sys.stderr,
        )
    return properties


def parse_house_source(path: Path) -> dict[str, HouseProperty]:
    """Сведения о помещениях дома из выписки PDF либо таблицы xlsx/csv."""
    if path.suffix.lower() == ".pdf":
        return parse_house_pdf(path)
    if path.suffix.lower() in HOUSE_TABLE_EXTENSIONS:
        return parse_house_table(path)
    raise ValueError(
        f"Неподдерживаемый формат файла сведений о доме: {path.name}. "
        "Поддерживаются PDF, XLSX и CSV."
    )


def normalize_property_number(value: str) -> str:
    return re.sub(r"[^0-9a-zа-яё]+", "", value.lower())


def is_scanned_pdf(path: Path) -> bool:
    """Проверяет, что в PDF нет текстового слоя (скан без распознавания)."""
    try:
        reader = PdfReader(path)
    except Exception:
        return False
    text_lengths = [
        len(re.sub(r"\s+", "", page.extract_text() or ""))
        for page in reader.pages
    ]
    if not text_lengths or any(length < MIN_PAGE_TEXT_CHARS for length in text_lengths):
        return True
    return sum(text_lengths) < MIN_PDF_TEXT_CHARS


def find_scanned_pdfs(pdf_paths: list[Path]) -> list[str]:
    return [path.name for path in pdf_paths if is_scanned_pdf(path)]


def ocr_score(text: str) -> int:
    """Количество длинных слов — используется для выбора поворота страницы.

    Перевёрнутый текст распознаётся обрывочно, поэтому слова от 5 букв
    отличают правильную ориентацию лучше, чем любые слова от 3 букв.
    """
    return len(re.findall(r"[A-Za-zА-Яа-яЁё]{5,}", text))


def run_ps_ocr(directory: Path) -> bool:
    """Запускает Windows.Media.Ocr над всеми *.png в папке; рядом создаёт *.txt."""
    script_path = directory / "_ocr_helper.ps1"
    script_path.write_text(PS_OCR_SCRIPT, encoding="utf-8")
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        completed = subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(script_path),
                str(directory),
            ],
            capture_output=True,
            timeout=900,
            creationflags=creationflags,
        )
    except (OSError, subprocess.SubprocessError):
        return False
    if completed.returncode != 0:
        return False
    return any(directory.glob("*.txt"))


def ocr_pdf(pdf_path: Path, dpi: int = OCR_DPI) -> Optional[str]:
    """Распознаёт скан через Windows.Media.Ocr; возвращает текст или None."""
    try:
        import pymupdf
    except ImportError:
        return None
    try:
        document = pymupdf.open(pdf_path)
    except Exception:
        return None
    with tempfile.TemporaryDirectory(prefix="registry_ocr_") as temporary:
        workdir = Path(temporary)
        rotations: dict[int, int] = {}
        for index, page in enumerate(document):
            variants = (0, 90, 180, 270) if index == 0 else (0,)
            for rotation in variants:
                page.set_rotation(rotation)
                page.get_pixmap(dpi=dpi).save(workdir / f"p{index:03d}_r{rotation}.png")
        if not run_ps_ocr(workdir):
            return None

        def read(page_index: int, rotation: int) -> str:
            text_path = workdir / f"p{page_index:03d}_r{rotation}.txt"
            if not text_path.is_file():
                return ""
            return text_path.read_text(encoding="utf-8-sig")

        best_rotation = max((0, 90, 180, 270), key=lambda rotation: ocr_score(read(0, rotation)))
        if ocr_score(read(0, best_rotation)) < OCR_MIN_PAGE_SCORE:
            return None
        rotations[0] = best_rotation

        retry_pages: list[int] = []
        for index in range(1, len(document)):
            if ocr_score(read(index, 0)) >= OCR_MIN_PAGE_SCORE:
                rotations[index] = 0
            else:
                retry_pages.append(index)
        if retry_pages:
            for index in retry_pages:
                page = document[index]
                for rotation in (90, 180, 270):
                    page.set_rotation(rotation)
                    page.get_pixmap(dpi=dpi).save(workdir / f"p{index:03d}_r{rotation}.png")
            if not run_ps_ocr(workdir):
                return None
            for index in retry_pages:
                rotations[index] = max(
                    (0, 90, 180, 270),
                    key=lambda rotation: ocr_score(read(index, rotation)),
                )
        pages_text = [read(index, rotations[index]) for index in range(len(document))]
    text = "\n".join(pages_text)
    if ocr_score(text) < MIN_PDF_TEXT_CHARS:
        return None
    return text


def ocr_pdf_cached(pdf_path: Path, cache_dir: Path) -> Optional[str]:
    """OCR с кэшем: повторный запуск не распознаёт файл заново."""
    try:
        cache_dir.mkdir(exist_ok=True)
    except OSError:
        return ocr_pdf(pdf_path)
    cache_file = cache_dir / f"{pdf_path.name}.txt"
    stat = pdf_path.stat()
    marker = f"{OCR_CACHE_VERSION}|{pdf_path.name}|{stat.st_size}|{int(stat.st_mtime)}"
    if cache_file.is_file():
        cached = cache_file.read_text(encoding="utf-8-sig")
        first_line, _, body = cached.partition("\n")
        if first_line.strip() == marker:
            return body
    text = ocr_pdf(pdf_path)
    if text:
        try:
            cache_file.write_text(f"{marker}\n{text}", encoding="utf-8")
        except OSError:
            pass
    return text


def document_number_len(document: str) -> int:
    """Длина цифрового номера документа; 0, если номера нет."""
    match = re.search(r"номер\s*(\d+)", document)
    return len(match.group(1)) if match else 0


def ocr_needs_retry(extract: Extract) -> bool:
    """Признаки деградации OCR-разбора, которые повторный OCR может исправить.

    Качество Windows OCR не монотонно по DPI: на базовом разрешении один
    фрагмент может прочитаться хуже («Мб 15804» вместо «№2615804», потеря
    месяца в дате рождения), а на повышенном — лучше. Повторный OCR
    делается только для таких файлов, иначе бы проход удвоил
    время обработки всех сканов.
    """
    if not extract.records:
        return not extract.no_registered_rights and "Не найдены записи о правах" in extract.warnings
    for record in extract.records:
        for person in record.persons:
            if not person.birth_date:
                return True
            if person.document and 0 < document_number_len(person.document) < 6:
                return True
    return False


def improve_ocr_extract(base: Extract, retry: Extract, retry_dpi: int) -> Extract:
    """Уточняет разбор базового OCR данными повторного OCR (по совпадению ФИО).

    Повторный OCR целиком заменяет результат только если базовый вообще не
    нашёл записи о правах. Иначе из него берутся отдельные поля: пустые у
    базового дата рождения и СНИЛС, номер паспорта короче 6 цифр.
    """
    if not base.records and retry.records:
        retry.ocr = True
        retry.warnings.append(
            f"Использован повторный OCR с разрешением {retry_dpi} DPI"
        )
        return retry
    retry_persons: dict[str, Person] = {}
    for record in retry.records:
        for person in record.persons:
            retry_persons[person.name.lower()] = person
    refined: list[str] = []
    for record in base.records:
        for person in record.persons:
            other = retry_persons.get(person.name.lower())
            if other is None:
                continue
            if not person.birth_date and other.birth_date:
                person.birth_date = other.birth_date
                refined.append(f"дата рождения {person.name}")
            if 0 < document_number_len(person.document) < 6 <= document_number_len(other.document):
                person.document = other.document
                refined.append(f"документ {person.name}")
            if not person.snils and other.snils:
                person.snils = other.snils
                refined.append(f"СНИЛС {person.name}")
    if refined:
        base.warnings.append(
            f"Уточнено повторным OCR с разрешением {retry_dpi} DPI: " + ", ".join(refined)
        )
    return base


def extract_parse_score(extract: Extract) -> tuple:
    """Качество разбора выписки: записи, действующие права, минимум дефектов."""
    records = extract.records
    persons = [person for record in records for person in record.persons]
    defects = sum(
        (not person.birth_date)
        + (not person.document)
        + (not person.snils)
        + (bool(person.document) and 0 < document_number_len(person.document) < 6)
        for person in persons
    )
    return (bool(records), any(record.active for record in records), -defects, len(records))


def refine_ocr_extract(path: Path, extract: Extract) -> Extract:
    """Повторный OCR на других разрешениях, пока разбор деградирован."""
    for retry_dpi in OCR_RETRY_DPIS:
        if not ocr_needs_retry(extract):
            break
        retry_text = ocr_pdf(path, dpi=retry_dpi)
        if retry_text:
            retry_extract = parse_extract_text(retry_text, path.name, from_ocr=True)
            extract = improve_ocr_extract(extract, retry_extract, retry_dpi)
    return extract


def select_latest(extracts: list[Extract]) -> list[Extract]:
    """Оставляет одну последнюю выписку для каждого помещения.

    Группировка по кадастровому номеру; если он не распознан
    (например, после OCR) — по номеру помещения.
    """
    groups: dict[str, list[Extract]] = {}
    for extract in extracts:
        if extract.cadastral_number:
            key = extract.cadastral_number
        elif extract.property_number:
            key = f"__prop__{normalize_property_number(extract.property_number)}"
        else:
            key = f"__source__{extract.source}"
        groups.setdefault(key, []).append(extract)
    # Объединяем группу без кадастрового номера (например, OCR-выписку)
    # с группой того же помещения, у которой кадастровый номер известен.
    by_property: dict[tuple[str, str], set[str]] = {}
    for key, group in groups.items():
        for extract in group:
            if extract.property_number:
                prop_key = (
                    extract.property_kind,
                    normalize_property_number(extract.property_number),
                )
                by_property.setdefault(prop_key, set()).add(key)
    for keys in by_property.values():
        if len(keys) < 2:
            continue
        cadastral_keys = sorted(key for key in keys if not key.startswith("__"))
        orphan_keys = sorted(key for key in keys if key.startswith("__"))
        # Группы с разными кадастровыми номерами не объединяем:
        # это разные объекты с совпадающим номером помещения.
        if cadastral_keys and orphan_keys:
            for key in orphan_keys:
                groups[cadastral_keys[0]].extend(groups.pop(key))
        elif not cadastral_keys and len(orphan_keys) > 1:
            for key in orphan_keys[1:]:
                groups[orphan_keys[0]].extend(groups.pop(key))
    for group in groups.values():
        if len(group) == 1:
            continue

        def date_of(item: Extract) -> datetime:
            return parse_date(item.statement_date) if item.statement_date else datetime.min

        def is_unparsed(item: Extract) -> bool:
            # Выписка не разобрана: чтение упало или записи о правах не найдены
            # там, где они должны быть (типично для неудачного OCR скана).
            return (
                not item.no_registered_rights
                and not item.records
                and (
                    item.status == "Ошибка чтения"
                    or "Не найдены записи о правах" in item.warnings
                )
            )

        pool = list(group)
        old_named = [item for item in pool if OLD_NAME_RE.search(item.source)]
        fresh = [item for item in pool if not OLD_NAME_RE.search(item.source)]
        # Файлы, помеченные в имени как старые («старое.pdf»), никогда не
        # выигрывают отбор, если есть хотя бы одна другая выписка.
        demoted = old_named if fresh else []
        pool = fresh if fresh else pool

        parseable = [item for item in pool if not is_unparsed(item)]
        unparsed = [item for item in pool if is_unparsed(item)]
        if not parseable:
            # Ни одна выписка группы не разобрана — выбирать нечего.
            for item in pool + demoted:
                item.selected = False
                item.status = "Не удалось разобрать выписку: требуется ручная проверка"
            continue
        best = max(parseable, key=lambda item: (date_of(item), item.source.lower()))
        # Запрет «старого»: если неразобранная выписка новее лучшей
        # разобранной (или её дата неизвестна), данные группы могут быть
        # устаревшими — помещение не включается в реестр до ручной проверки.
        blocking = [
            item
            for item in unparsed
            if not item.statement_date or date_of(item) >= date_of(best)
        ]
        if blocking:
            names = ", ".join(item.source for item in blocking)
            for item in parseable:
                item.selected = False
                item.status = f"Заблокирована: не разобрана выписка {names}, которая может быть новее"
            for item in unparsed:
                item.selected = False
                item.status = "Не удалось разобрать выписку (возможно, она новейшая): требуется ручная проверка"
            for item in demoted:
                item.selected = False
                item.status = "Пропущена: имя файла помечено как старое"
            continue
        ordered = sorted(
            parseable,
            key=lambda item: (date_of(item), item.source.lower()),
            reverse=True,
        )
        winner = ordered[0]
        for duplicate in ordered[1:]:
            duplicate.selected = False
            duplicate.status = f"Пропущена: есть более новая выписка {winner.source}"
        for item in unparsed:
            item.selected = False
            item.status = f"Пропущена: не удалось разобрать; актуальная выписка {winner.source}"
        for item in demoted:
            item.selected = False
            if date_of(item) > date_of(winner):
                item.status = (
                    "Пропущена: имя файла помечено как старое, хотя дата выписки "
                    f"новее выбранной ({winner.source}): проверьте вручную"
                )
            else:
                item.status = (
                    f"Пропущена: есть более новая выписка {winner.source} "
                    "(имя файла помечено как старое)"
                )
    return extracts


def backfill_cadastral_numbers(extracts: list[Extract], house_properties: dict[str, HouseProperty]) -> None:
    """Восстанавливает кадастровый номер, не прочитанный из выписки (OCR-скан).

    Источники по приоритету: другая выписка на то же помещение (например,
    более старая, с текстовым слоем), затем сведения о доме — если номер
    помещения встречается там однажды. Источник фиксируется в предупреждениях.
    """

    def same_property(kind_a: str, number_a: str, kind_b: str, number_b: str) -> bool:
        return (
            normalize_property_number(number_a) == normalize_property_number(number_b)
            and (not kind_a or not kind_b or kind_a == kind_b)
        )

    for extract in extracts:
        if extract.cadastral_number or not extract.property_number:
            continue
        recovered = ""
        origin = ""
        for other in extracts:
            if other is extract or not other.cadastral_number or not other.property_number:
                continue
            if same_property(extract.property_kind, extract.property_number, other.property_kind, other.property_number):
                recovered = other.cadastral_number
                origin = f"выписки {other.source}"
                break
        if not recovered:
            matches = [
                house_property
                for house_property in house_properties.values()
                if house_property.property_number
                and same_property(extract.property_kind, extract.property_number, house_property.property_kind, house_property.property_number)
            ]
            if len(matches) == 1:
                recovered = matches[0].cadastral_number
                origin = "сведений о доме"
        if recovered:
            extract.cadastral_number = recovered
            extract.warnings = [
                warning for warning in extract.warnings if warning != "Не найден кадастровый номер"
            ]
            extract.warnings.append(f"Кадастровый номер восстановлен из {origin}: {recovered}")


REG_NUMBER_CLEAN_RE = re.compile(r"\d{2}:\d{2}:\d{5,}:\d+-\d{2}/\d+/\d{4}-\d+")
REG_NUMBER_ANCHOR_RE = re.compile(
    r"([0-9A-Za-zА-Яа-яЁё\s:]{10,45}\d\s*-\s*\d{2}\s*[\d/\s]{3,15}?\d{4}\s*-\s*\d+)\s*$"
)
OCR_DIGIT_LOOKALIKES = str.maketrans(
    {"З": "3", "з": "3", "О": "0", "о": "0", "I": "1", "l": "1", "|": "1", "S": "5"}
)


def clean_registration_number(raw: str) -> str:
    """Склеивает разорванный OCR номер регистрации до канонического вида."""
    cleaned = re.sub(r"\s+", "", raw).translate(OCR_DIGIT_LOOKALIKES)
    match = REG_NUMBER_CLEAN_RE.search(cleaned)
    return match.group(0) if match else ""


def recover_registration_numbers(extracts: list[Extract], input_dir: Path) -> None:
    """Восстанавливает номер регистрации права по текстовому слою PDF.

    Windows OCR табличной верстки часто теряет среднюю колонку с номером
    («Собственность 21.11.2025» вместо «Собственность 50:11:…-2 21.11.2025»),
    а во встроенном текстовом слое (в т.ч. от стороннего OCR) номер читается,
    хотя и разорван пробелами. Номер ищется строго перед датой регистрации
    записи и проверяется на совпадение с кадастровым номером помещения.
    """
    cache: dict[str, str] = {}
    for extract in extracts:
        if not extract.selected:
            continue
        needy = [
            record
            for record in extract.records
            if record.registration.startswith("от ")
        ]
        if not needy:
            continue
        source_path = input_dir / extract.source
        if not source_path.is_file():
            continue
        if extract.source not in cache:
            try:
                reader = PdfReader(source_path)
                cache[extract.source] = "\n".join((page.extract_text() or "") for page in reader.pages)
            except Exception:
                cache[extract.source] = ""
        flat = re.sub(r"\s+", " ", cache[extract.source])
        if not flat.strip():
            continue
        for record in needy:
            date = record.registration[3:]
            found: list[str] = []
            for date_match in re.finditer(re.escape(date), flat):
                window = flat[max(0, date_match.start() - 70):date_match.start()]
                anchor = REG_NUMBER_ANCHOR_RE.search(window)
                if not anchor:
                    continue
                number = clean_registration_number(anchor.group(1))
                if not number:
                    continue
                if extract.cadastral_number and not number.startswith(extract.cadastral_number):
                    continue
                if number not in found:
                    found.append(number)
            if len(found) == 1:
                record.registration = f"{found[0]} от {date}"
                record.warnings = [
                    warning
                    for warning in record.warnings
                    if warning != "Не найден номер государственной регистрации права"
                ]
                extract.warnings.append(
                    f"Номер регистрации права восстановлен из текстового слоя: {found[0]}"
                )


def join_person_values(persons: list[Person], attribute: str, missing: str = "не указан") -> str:
    return " / ".join((getattr(person, attribute) or missing) for person in persons)


def natural_key(value: str) -> tuple:
    return tuple(int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", value))


def calculate_owned_area(area: Optional[float], share: Optional[float]) -> Optional[float]:
    if area is None or share is None:
        return None
    owned_area = Decimal(str(area)) * Decimal(str(share))
    return float(owned_area.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def normalize_floor(value: str) -> str:
    parts = []
    for part in value.split(","):
        part = part.strip()
        if re.fullmatch(r"-?\d+", part):
            part = str(int(part))
        parts.append(part)
    return ", ".join(parts)


def normalize_property_display(value: object) -> object:
    text = re.sub(r"^(?:(?:номер|[NnНН№])\s*[:.]?\s*)+", "", str(value), flags=re.I).strip(" ,;")
    return int(text) if text.isdigit() else text


def property_order(value: object) -> tuple:
    text = str(value).strip() if value is not None else ""
    if not text:
        return 2, ()
    if text.isdigit():
        return 0, int(text)
    return 1, natural_key(text)


def apply_neighbor_floors(rows: list[RegistryRow]) -> None:
    """Заполняет и исправляет этаж по соседним квартирам внутри подъезда.

    Подъезды разделяются по сбросу этажа (после 9 этажа идёт 1-й).
    Внутри подъезда вычисляется типовое число квартир на этаже;
    если серия квартир одного этажа неполная, пропуск на её краю
    относится к этому этажу (кв. 6–9 на 3-м этаже при 5 квартирах
    на этаже -> кв. 10 тоже на 3-м). Пустой этаж между одинаковыми
    этажами соседей заполняется всегда. Явно отличающийся этаж
    (расхождение на 4 и более — опечатка или ошибка OCR) исправляется,
    если соседи согласны. Все изменения попадают в предупреждения.
    """
    apartments: dict[int, list[RegistryRow]] = {}
    for row in rows:
        if str(row.values[7]) != "Жилое":
            continue
        number = row.values[6]
        if isinstance(number, str) and number.strip().isdigit():
            number = int(number.strip())
        if isinstance(number, int):
            apartments.setdefault(number, []).append(row)

    floor_by_number: dict[int, str] = {}
    for number, apartment_rows in apartments.items():
        for row in apartment_rows:
            floor = str(row.values[5] or "").strip()
            if floor:
                floor_by_number[number] = floor
                break

    def as_int(value: str) -> Optional[int]:
        try:
            return int(value)
        except ValueError:
            return None

    # Разбиваем квартиры на подъезды: на границе подъезда этаж сбрасывается.
    # Ограничение этажа <= 3 отсекает ложные границы от ошибочных этажей
    # (например, опечатка «16» вместо «6» не должна создавать новый подъезд).
    segments: list[list[int]] = [[]]
    previous_floor: Optional[int] = None
    for number in sorted(apartments):
        floor = as_int(floor_by_number.get(number, ""))
        if (
            floor is not None
            and previous_floor is not None
            and floor < previous_floor
            and floor <= 3
        ):
            segments.append([])
        segments[-1].append(number)
        if floor is not None:
            previous_floor = floor

    def typical_per_floor(segment: list[int]) -> Optional[int]:
        """Мода длин непрерывных серий одинаковых этажей (>= 2)."""
        lengths: list[int] = []
        index = 0
        while index < len(segment):
            floor = floor_by_number.get(segment[index], "")
            if not floor:
                index += 1
                continue
            start = index
            while (
                index + 1 < len(segment)
                and segment[index + 1] == segment[index] + 1
                and floor_by_number.get(segment[index + 1], "") == floor
            ):
                index += 1
            lengths.append(index - start + 1)
            index += 1
        lengths = [length for length in lengths if length >= 2]
        if not lengths:
            return None
        counts = {length: lengths.count(length) for length in set(lengths)}
        best = max(counts.values())
        leaders = [length for length, count in counts.items() if count == best]
        # При равенстве берём бОльшую длину: пропуски только укорачивают серии.
        return max(leaders)

    def run_left(number: int) -> tuple[str, int]:
        floor = floor_by_number.get(number - 1, "")
        if not floor:
            return "", 0
        count = 0
        current = number - 1
        while floor_by_number.get(current, "") == floor:
            count += 1
            current -= 1
        return floor, count

    def run_right(number: int) -> tuple[str, int]:
        floor = floor_by_number.get(number + 1, "")
        if not floor:
            return "", 0
        count = 0
        current = number + 1
        while floor_by_number.get(current, "") == floor:
            count += 1
            current += 1
        return floor, count

    decisions: list[tuple[RegistryRow, str, str]] = []
    # Заполнение итеративно: заполненная квартира достраивает серию этажа
    # и может разблокировать соседние пропуски.
    for _ in range(10):
        changed = False
        for segment in segments:
            segment_set = set(segment)
            typical = typical_per_floor(segment)
            for number in segment:
                if floor_by_number.get(number):
                    continue
                left_floor, left_count = run_left(number) if number - 1 in segment_set else ("", 0)
                right_floor, right_count = run_right(number) if number + 1 in segment_set else ("", 0)
                fill = ""
                if left_floor and left_floor == right_floor:
                    fill = left_floor
                elif typical:
                    left_ok = bool(left_floor) and left_count < typical
                    right_ok = bool(right_floor) and right_count < typical
                    if left_ok != right_ok:
                        fill = left_floor if left_ok else right_floor
                if fill:
                    floor_by_number[number] = fill
                    for row in apartments[number]:
                        decisions.append((row, fill, f"Этаж заполнен по соседним квартирам: {fill}"))
                    changed = True
        if not changed:
            break

    # Исправление явных опечаток: соседи согласны, а этаж сильно отличается.
    for segment in segments:
        segment_set = set(segment)
        for number in segment:
            left_floor = floor_by_number.get(number - 1, "") if number - 1 in segment_set else ""
            right_floor = floor_by_number.get(number + 1, "") if number + 1 in segment_set else ""
            if not left_floor or left_floor != right_floor:
                continue
            for row in apartments[number]:
                current = str(row.values[5] or "").strip()
                if current and current != left_floor:
                    gap_left = as_int(current)
                    gap_right = as_int(left_floor)
                    if gap_left is not None and gap_right is not None and abs(gap_left - gap_right) >= 4:
                        decisions.append((
                            row,
                            left_floor,
                            f"Этаж исправлен по соседним квартирам: было {current}, стало {left_floor}",
                        ))
    for row, floor, warning in decisions:
        row.values[5] = floor
        row.warnings.append(warning)

    # Несколько выписок на одну квартиру могут давать разные этажи.
    for number, apartment_rows in apartments.items():
        floors = {
            str(row.values[5]).strip()
            for row in apartment_rows
            if str(row.values[5] or "").strip()
        }
        if len(floors) > 1:
            for row in apartment_rows:
                row.warnings.append(
                    f"Этажи кв. {number} различаются между выписками: {' / '.join(sorted(floors))}"
                )


def make_rows(extracts: list[Extract], house_properties: dict[str, HouseProperty]) -> list[RegistryRow]:
    rows: list[RegistryRow] = []
    number_groups: dict[str, list[HouseProperty]] = {}
    for house_property in house_properties.values():
        key = normalize_property_number(house_property.property_number)
        if key:
            number_groups.setdefault(key, []).append(house_property)
    unique_numbers = {key: group[0] for key, group in number_groups.items() if len(group) == 1}

    for extract in extracts:
        if not extract.selected:
            continue
        house_property = house_properties.get(extract.cadastral_number)
        if house_property is None:
            house_property = unique_numbers.get(normalize_property_number(extract.property_number))
        if house_property and house_property.property_number:
            extract.warnings = [
                warning for warning in extract.warnings
                if warning != "Не удалось определить номер помещения"
            ]
        if extract.no_registered_rights or (
            extract.records and not any(record.active for record in extract.records)
        ):
            # Помещение включается в реестр без сведений о собственнике,
            # регистрации, виде и доле в праве: либо право не оформлено,
            # либо все записи о правах прекращены (действующего собственника нет).
            # Неразобранная выписка (записей нет вовсе) строки не создаёт.
            if extract.no_registered_rights:
                warnings = ["Зарегистрированные права отсутствуют: строка без сведений о собственнике"]
            else:
                warnings = ["Нет действующих правообладателей: строка без сведений о собственнике"]
            if house_property is None:
                warnings.append("Помещение не найдено в файле сведений о доме")
            elif house_property.area is None:
                warnings.append("Площадь не распознана в файле сведений о доме")
            cadastral_number = extract.cadastral_number or (
                house_property.cadastral_number if house_property else ""
            )
            values = [
                "", "", "", "", "",
                normalize_floor(house_property.floor if house_property else extract.floor),
                normalize_property_display(
                    extract.property_number or (house_property.property_number if house_property else "")
                ),
                (house_property.property_kind if house_property and house_property.property_kind else extract.property_kind),
                cadastral_number,
                "",
                "",
                None,
                house_property.area if house_property else extract.area,
                None,
            ]
            rows.append(
                RegistryRow(
                    values=values,
                    source=extract.source,
                    statement_date=extract.statement_date,
                    cadastral_number=cadastral_number,
                    property_number=str(values[6]),
                    warnings=warnings,
                )
            )
            continue
        for record in extract.records:
            if not record.active:
                continue
            if record.persons:
                names = join_person_values(record.persons, "name", "")
                births = join_person_values(record.persons, "birth_date", "")
                documents = join_person_values(record.persons, "document")
                snils = join_person_values(record.persons, "snils")
                emails = join_person_values(record.persons, "email")
            else:
                names = record.entity
                births = documents = snils = emails = ""
            warnings = list(record.warnings)
            if house_property is None:
                warnings.append("Помещение не найдено в файле сведений о доме")
            elif house_property.area is None:
                warnings.append("Площадь не распознана в файле сведений о доме")
            if extract.ocr:
                warnings.append("Выписка распознана OCR: требуется проверка данных")
            cadastral_number = extract.cadastral_number or (
                house_property.cadastral_number if house_property else ""
            )
            values: list[object] = [
                names,
                births,
                documents,
                snils,
                emails,
                normalize_floor(house_property.floor if house_property else extract.floor),
                normalize_property_display(
                    extract.property_number or (house_property.property_number if house_property else "")
                ),
                (house_property.property_kind if house_property and house_property.property_kind else extract.property_kind),
                cadastral_number,
                record.registration,
                record.ownership_type,
                record.share,
                house_property.area if house_property else extract.area,
                None,
            ]
            rows.append(
                RegistryRow(
                    values=values,
                    source=extract.source,
                    statement_date=extract.statement_date,
                    cadastral_number=cadastral_number,
                    property_number=str(values[6]),
                    warnings=warnings,
                )
            )

    # Один собственник может иметь несколько действующих записей на доли
    # в одном помещении. В реестре он должен быть представлен одной строкой.
    merged_rows: dict[tuple[str, str], RegistryRow] = {}
    for row in rows:
        key = (row.cadastral_number, str(row.values[0]))
        existing = merged_rows.get(key)
        if existing is None:
            merged_rows[key] = row
            continue
        if row.values[9] == existing.values[9]:
            continue
        existing.values[9] = f"{existing.values[9]}\n{row.values[9]}"
        existing.values[11] = round(float(existing.values[11]) + float(row.values[11]), 12)
        for column in (1, 2, 3):
            if row.values[column]:
                existing.values[column] = row.values[column]
        if row.values[4] and row.values[4] != "не указан":
            existing.values[4] = row.values[4]
        existing.warnings = list(dict.fromkeys(existing.warnings + row.warnings))

    rows = list(merged_rows.values())
    apply_neighbor_floors(rows)
    rows.sort(
        key=lambda row: (
            0 if str(row.values[7]) == "Жилое" else 1,
            property_order(row.values[6]),
            natural_key(str(row.values[0])),
            str(row.values[9]),
        )
    )
    return rows


def floor_cell_value(value: object) -> object:
    """Этаж для записи в Excel: простые номера этажей — числами;
    подвалы, техэтажи и перечисления («подвал», «1, Подвальный», «1, 2»)
    остаются текстом, пустое значение — пустой ячейкой."""
    text = str(value or "").strip()
    if not text:
        return None
    if re.fullmatch(r"-?\d+", text):
        return int(text)
    return text


def copy_cell_style(source, target) -> None:
    if source.has_style:
        target._style = copy(source._style)
    target.number_format = source.number_format
    target.alignment = copy(source.alignment)
    target.protection = copy(source.protection)


def write_workbook(
    template_path: Path,
    output_path: Path,
    extracts: list[Extract],
    rows: list[RegistryRow],
) -> None:
    workbook = load_workbook(template_path)
    sheet = workbook.active
    if sheet.max_column < 14:
        raise ValueError("В образце должно быть не менее 14 столбцов (A:N)")
    if sheet.max_column > 14:
        sheet.delete_cols(15, sheet.max_column - 14)

    style_source = [copy(sheet.cell(2, column)._style) for column in range(1, 15)]
    alignment_source = [copy(sheet.cell(2, column).alignment) for column in range(1, 15)]
    number_formats = [sheet.cell(2, column).number_format for column in range(1, 15)]
    if sheet.max_row > 1:
        sheet.delete_rows(2, sheet.max_row - 1)

    for row_index, registry_row in enumerate(rows, start=2):
        for column in range(1, 15):
            cell = sheet.cell(row_index, column)
            cell._style = copy(style_source[column - 1])
            cell.alignment = copy(alignment_source[column - 1])
            cell.number_format = number_formats[column - 1]
            value = registry_row.values[column - 1]
            cell.value = floor_cell_value(value) if column == 6 else value
        sheet.cell(row_index, 12).number_format = "# ??/??"
        sheet.cell(row_index, 13).number_format = "0.0"
        sheet.cell(row_index, 14).value = calculate_owned_area(
            registry_row.values[12],
            registry_row.values[11],
        )
        sheet.cell(row_index, 14).number_format = "0.00"
        sheet.row_dimensions[row_index].height = 32

    last_row = max(1, len(rows) + 1)
    sheet.auto_filter.ref = f"A1:N{last_row}"
    sheet.freeze_panes = "A2"
    sheet.sheet_view.topLeftCell = "A1"
    sheet.sheet_view.selection[0].activeCell = "A2"
    sheet.sheet_view.selection[0].sqref = "A2"
    sheet.print_title_rows = "1:1"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet["F1"].comment = Comment("Этаж обычно отсутствует в выписках о переходе прав; заполните при наличии сведений.", "Kimi")
    sheet["M1"].comment = Comment("Площадь заполняется из сведений о доме или выписки.", "Kimi")
    sheet["N1"].comment = Comment("Площадь помещения × доля в праве; результат сохранён числом.", "Kimi")

    control_name = "Контроль"
    if control_name in workbook.sheetnames:
        del workbook[control_name]
    control = workbook.create_sheet(control_name)
    headers = ["Файл", "Дата выписки", "Кадастровый номер", "Помещение", "Статус", "Предупреждения"]
    control.append(headers)
    for extract in sorted(extracts, key=lambda item: natural_key(item.source)):
        if not extract.selected:
            status = extract.status
        elif extract.no_registered_rights:
            status = "Зарегистрированные права отсутствуют"
        elif not extract.records:
            status = "Не удалось разобрать выписку"
        elif not any(record.active for record in extract.records):
            status = "Нет действующих правообладателей"
        elif extract.ocr:
            status = "Обработана (OCR)"
        else:
            status = "Обработана"
        control.append([
            extract.source,
            extract.statement_date,
            extract.cadastral_number,
            extract.property_number,
            status,
            "; ".join(extract.warnings),
        ])
    for registry_row in rows:
        if registry_row.warnings:
            control.append([
                registry_row.source,
                registry_row.statement_date,
                registry_row.cadastral_number,
                registry_row.property_number,
                "Требуется проверка строки реестра",
                "; ".join(registry_row.warnings),
            ])
    control.freeze_panes = "A2"
    control.auto_filter.ref = f"A1:F{control.max_row}"
    widths = [42, 16, 26, 28, 48, 90]
    for index, width in enumerate(widths, start=1):
        control.column_dimensions[get_column_letter(index)].width = width
    for cell in control[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    control.row_dimensions[1].height = 32
    for row in control.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    workbook.active = 0
    sheet.sheet_view.tabSelected = True
    control.sheet_view.tabSelected = False
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary = output_path.with_name(output_path.stem + ".tmp.xlsx")
    workbook.save(temporary)
    temporary.replace(output_path)


def create_registry(
    input_dir: Path,
    house_path: Path,
    template_path: Path,
    output_path: Path,
    progress: Optional[Callable[[str, int, int, str], None]] = None,
) -> dict:
    def report(stage: str, current: int = 0, total: int = 0, detail: str = "") -> None:
        if progress:
            progress(stage, current, total, detail)

    pdf_paths = sorted(input_dir.glob("*.pdf"), key=lambda path: natural_key(path.name))
    if not pdf_paths:
        raise ValueError(f"В папке нет PDF-файлов: {input_dir}")
    if not template_path.is_file():
        raise ValueError(f"Не найден образец реестра: {template_path}")
    report("Поиск сканов для OCR", 0, 1)
    scanned_paths = [path for path in pdf_paths if is_scanned_pdf(path)]
    ocr_texts: dict[Path, str] = {}
    ocr_failed: list[str] = []
    for index, path in enumerate(scanned_paths, start=1):
        report("Распознавание сканов (OCR)", index, len(scanned_paths), path.name)
        text = ocr_pdf_cached(path, input_dir / OCR_CACHE_DIR)
        if text:
            ocr_texts[path] = text
        else:
            ocr_failed.append(path.name)
    if ocr_failed:
        file_list = "\n".join(f"- {name}" for name in ocr_failed)
        raise ValueError(
            "Не удалось автоматически распознать текст в файлах:\n"
            f"{file_list}\n"
            "Требуется Windows 10+ с русским языком распознавания и пакет PyMuPDF. "
            "Либо выполните OCR этих файлов вручную и запустите программу снова."
        )
    report("Чтение сведений о доме", 0, 1, house_path.name)
    house_properties = parse_house_source(house_path)
    extracts: list[Extract] = []
    for index, path in enumerate(pdf_paths, start=1):
        report("Разбор выписок", index, len(pdf_paths), path.name)
        if path in ocr_texts:
            extract = parse_extract_text(ocr_texts[path], path.name, from_ocr=True)
            extract.ocr = True
            extract = refine_ocr_extract(path, extract)
        else:
            extract = parse_pdf(path)
            # Текстовый слой, встроенный сторонним OCR, может разбираться
            # хуже собственного распознавания — тогда уходим в свой OCR.
            if ocr_needs_retry(extract):
                ocr_text = ocr_pdf_cached(path, input_dir / OCR_CACHE_DIR)
                if ocr_text:
                    ocr_extract = parse_extract_text(ocr_text, path.name, from_ocr=True)
                    ocr_extract.ocr = True
                    ocr_extract = refine_ocr_extract(path, ocr_extract)
                    if extract_parse_score(ocr_extract) > extract_parse_score(extract):
                        ocr_extract.warnings.append(
                            "Встроенный текстовый слой распознан плохо: использован OCR"
                        )
                        winner, loser = ocr_extract, extract
                        extract = winner
                    else:
                        winner, loser = extract, ocr_extract
                    # Дополняем победивший разбор идентификаторами из
                    # проигравшего: текстовый слой мог сохранить кадастровый
                    # номер и адрес, которые потерял OCR скана.
                    for field_name in (
                        "cadastral_number",
                        "property_number",
                        "property_kind",
                        "location",
                        "floor",
                    ):
                        if not getattr(winner, field_name):
                            value = getattr(loser, field_name)
                            if value:
                                setattr(winner, field_name, value)
                    if winner.area is None:
                        winner.area = loser.area
        extracts.append(extract)
    select_latest(extracts)
    backfill_cadastral_numbers(extracts, house_properties)
    recover_registration_numbers(extracts, input_dir)
    report("Формирование строк реестра", 0, 1)
    rows = make_rows(extracts, house_properties)
    if not rows:
        raise ValueError("Не удалось сформировать ни одной строки реестра")
    report("Запись файла Excel", 0, 1, output_path.name)
    write_workbook(template_path, output_path, extracts, rows)
    return {
        "output": str(output_path.resolve()),
        "pdf_count": len(pdf_paths),
        "selected_extracts": sum(item.selected for item in extracts),
        "house_properties": len(house_properties),
        "active_rows": len(rows),
        "properties": len({row.cadastral_number for row in rows}),
        "rows_with_area": sum(row.values[12] is not None for row in rows),
        "rows_with_floor": sum(bool(row.values[5]) for row in rows),
        "warnings": sum(bool(item.warnings) for item in extracts) + sum(bool(row.warnings) for row in rows),
        "no_registered_rights": [item.source for item in extracts if item.selected and item.no_registered_rights],
        "duplicates": [item.source for item in extracts if not item.selected],
        "ocr_files": sorted(path.name for path in ocr_texts),
    }


def run_gui() -> None:
    import queue
    import threading
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Создание реестра собственников")
    root.withdraw()
    house_path = filedialog.askopenfilename(
        title="Выберите файл со сведениями о доме (PDF) или таблицу помещений (XLSX, CSV)",
        filetypes=[
            ("Сведения о доме", "*.pdf *.xlsx *.xlsm *.csv"),
            ("PDF", "*.pdf"),
            ("Excel", "*.xlsx *.xlsm"),
            ("CSV", "*.csv"),
        ],
    )
    if not house_path:
        root.destroy()
        return
    input_dir = filedialog.askdirectory(title="Выберите папку со скачанными выписками PDF")
    if not input_dir:
        root.destroy()
        return
    output = filedialog.asksaveasfilename(
        title="Сохранить реестр",
        defaultextension=".xlsx",
        initialfile="Реестр собственников.xlsx",
        filetypes=[("Excel", "*.xlsx")],
    )
    if not output:
        root.destroy()
        return

    root.deiconify()
    root.geometry("580x170")
    root.resizable(False, False)
    stage_var = tk.StringVar(value="Подготовка…")
    detail_var = tk.StringVar()
    ttk.Label(root, textvariable=stage_var, font=("Segoe UI", 10, "bold")).pack(
        anchor="w", padx=12, pady=(12, 4)
    )
    bar = ttk.Progressbar(root, length=556, mode="determinate")
    bar.pack(padx=12)
    ttk.Label(root, textvariable=detail_var, foreground="#555555").pack(
        anchor="w", padx=12, pady=(4, 0)
    )
    close_button = ttk.Button(root, text="Закрыть", command=root.destroy, state="disabled")
    close_button.pack(pady=10)

    messages: queue.Queue = queue.Queue()

    def worker() -> None:
        template = Path(__file__).resolve().parent / "template.xlsx"
        try:
            summary = create_registry(
                Path(input_dir),
                Path(house_path),
                template,
                Path(output),
                progress=lambda stage, current, total, detail: messages.put(
                    ("progress", stage, current, total, detail)
                ),
            )
            messages.put(("done", summary))
        except Exception as exc:
            messages.put(("error", exc))

    def poll() -> None:
        try:
            while True:
                message = messages.get_nowait()
                kind = message[0]
                if kind == "progress":
                    _, stage, current, total, detail = message
                    stage_var.set(f"{stage} ({current}/{total})" if total else stage)
                    detail_var.set(detail)
                    if total:
                        bar["maximum"] = total
                        bar["value"] = current
                elif kind == "done":
                    summary = message[1]
                    bar["value"] = bar["maximum"]
                    stage_var.set("Реестр создан")
                    detail_var.set(
                        f"Выписок: {summary['selected_extracts']}, "
                        f"строк реестра: {summary['active_rows']}, "
                        f"предупреждений: {summary['warnings']}"
                    )
                    close_button["state"] = "normal"
                    messagebox.showinfo(
                        "Реестр создан",
                        f"Обработано выписок: {summary['selected_extracts']}\n"
                        f"Строк реестра: {summary['active_rows']}\n"
                        f"Строк с площадью: {summary['rows_with_area']}\n"
                        f"Файл: {summary['output']}",
                    )
                    return
                elif kind == "error":
                    stage_var.set("Ошибка")
                    detail_var.set(str(message[1]))
                    close_button["state"] = "normal"
                    messagebox.showerror("Ошибка", str(message[1]))
                    return
        except queue.Empty:
            pass
        root.after(100, poll)

    threading.Thread(target=worker, daemon=True).start()
    poll()
    root.mainloop()


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", nargs="?", type=Path, help="Папка с выписками PDF")
    parser.add_argument("--house", type=Path, help="PDF со сведениями о доме или таблица помещений (XLSX, CSV): кадастровый номер, номер помещения, этаж, площадь")
    parser.add_argument("--template", type=Path, help="Образец реестра .xlsx (по умолчанию template.xlsx рядом с программой)")
    parser.add_argument("--output", type=Path, help="Итоговый файл .xlsx")
    parser.add_argument("--summary", type=Path, help="Необязательный JSON со статистикой обработки")
    args = parser.parse_args()

    if not args.input:
        run_gui()
        return
    if not args.house or not args.output:
        parser.error("При запуске из командной строки укажите --house и --output")
    template = args.template or Path(__file__).resolve().parent / "template.xlsx"
    try:
        summary = create_registry(args.input, args.house, template, args.output)
    except ValueError as exc:
        parser.exit(1, f"{exc}\n")
    text = json.dumps(summary, ensure_ascii=False, indent=2)
    print(text)
    if args.summary:
        args.summary.write_text(text, encoding="utf-8")


if __name__ == "__main__":
    main()
