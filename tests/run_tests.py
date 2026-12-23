#!/usr/bin/env python3
"""Регрессионная проверка всех эталонных домов проекта."""

from pathlib import Path
from tempfile import TemporaryDirectory
import re
import sys

from openpyxl import load_workbook
from pypdf import PdfWriter

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT))

import create_registry  # noqa: E402


def compare_with_expected(actual_path: Path, expected_path: Path) -> int:
    actual_book = load_workbook(actual_path, data_only=False)
    expected_book = load_workbook(expected_path, data_only=False)
    actual = actual_book["Sheet1"]
    expected = expected_book["Sheet1"]

    assert actual_book.sheetnames == ["Sheet1", "Контроль"]
    assert actual_book.index(actual_book.active) == 0
    assert actual.max_row == expected.max_row, (actual.max_row, expected.max_row)
    assert actual.max_column == expected.max_column == 14
    assert actual.freeze_panes == "A2"
    assert actual.sheet_view.topLeftCell == "A1"
    assert actual.sheet_view.selection[0].activeCell == "A2"
    assert actual.sheet_view.selection[0].sqref == "A2"

    for column in range(1, 15):
        assert actual.cell(1, column).value == expected.cell(1, column).value, column
    previous_order = None
    found_apartment_61 = False
    for row in range(2, expected.max_row + 1):
        for column in range(1, 14):
            assert actual.cell(row, column).value == expected.cell(row, column).value, (row, column)
        property_value = actual.cell(row, 7).value
        if str(property_value).isdigit():
            assert isinstance(property_value, int), (row, property_value)
        current_order = (
            0 if actual.cell(row, 8).value == "Жилое" else 1,
            create_registry.property_order(property_value),
        )
        if previous_order is not None:
            assert current_order >= previous_order, row
        previous_order = current_order
        if property_value == 61 and actual.cell(row, 8).value == "Жилое":
            found_apartment_61 = True
        assert actual.cell(row, 12).number_format == "# ??/??", row
        floor = str(actual.cell(row, 6).value or "")
        assert not any(re.fullmatch(r"-?0\d+", part.strip()) for part in floor.split(",")), row
        owned_area = actual.cell(row, 14).value
        expected_area = create_registry.calculate_owned_area(
            actual.cell(row, 13).value,
            actual.cell(row, 12).value,
        )
        assert owned_area == expected_area, (row, 14, owned_area, expected_area)
    assert found_apartment_61
    return expected.max_row - 1


def run_case(case_dir: Path) -> tuple[str, int]:
    input_dir = case_dir / "input" / "Выписки"
    house_files = list((case_dir / "input").glob("*.pdf"))
    expected_files = list((case_dir / "expected").glob("*.xlsx"))
    assert input_dir.is_dir(), f"Нет папки выписок: {input_dir}"
    assert len(house_files) == 1, f"Нужен один PDF сведений о доме: {case_dir}"
    assert len(expected_files) == 1, f"Нужен один эталонный реестр: {case_dir}"

    actual_path = case_dir / "_actual.xlsx"
    try:
        create_registry.create_registry(
            input_dir,
            house_files[0],
            PROJECT_ROOT / "template.xlsx",
            actual_path,
        )
        rows = compare_with_expected(actual_path, expected_files[0])
    finally:
        actual_path.unlink(missing_ok=True)
    return case_dir.name, rows


def check_scanned_detection() -> None:
    with TemporaryDirectory() as temporary:
        temp_dir = Path(temporary)
        input_dir = temp_dir / "Выписки"
        input_dir.mkdir()
        scanned_path = input_dir / "скан без OCR.pdf"
        writer = PdfWriter()
        writer.add_blank_page(width=200, height=200)
        with scanned_path.open("wb") as output:
            writer.write(output)

        assert create_registry.find_scanned_pdfs([scanned_path]) == [scanned_path.name]
        try:
            create_registry.create_registry(
                input_dir,
                PROJECT_ROOT / "cases" / "001_Ленина_38Б" / "input" / "Сведения о доме.pdf",
                PROJECT_ROOT / "template.xlsx",
                temp_dir / "result.xlsx",
            )
        except ValueError as exc:
            message = str(exc)
            assert scanned_path.name in message
            assert "Не удалось автоматически распознать текст" in message
        else:
            raise AssertionError("Программа не остановилась на PDF без текстового слоя")


def check_latest_extract_selection() -> None:
    old = create_registry.Extract(
        source="старая выписка.pdf",
        statement_date="01.01.2024",
        cadastral_number="50:00:0000000:1",
    )
    latest = create_registry.Extract(
        source="новая выписка.pdf",
        statement_date="02.01.2024",
        cadastral_number="50:00:0000000:1",
    )
    create_registry.select_latest([old, latest])
    assert latest.selected
    assert not old.selected
    assert latest.source in old.status

    apartment = create_registry.Extract(
        source="квартира 26.pdf",
        statement_date="14.08.2024",
        cadastral_number="50:00:0000000:26",
        property_number="26",
        property_kind="Жилое",
        floor="6",
    )
    basement = create_registry.Extract(
        source="помещение 26 в подвале.pdf",
        statement_date="14.08.2024",
        cadastral_number="50:00:0000000:2600",
        property_number="26",
        property_kind="Нежилое",
        floor="подвал",
    )
    create_registry.select_latest([apartment, basement])
    assert apartment.selected and basement.selected

    first_office = create_registry.Extract(
        source="пом. 92.pdf",
        statement_date="14.08.2024",
        cadastral_number="50:11:0010203:8008",
        property_number="92",
        property_kind="Нежилое",
    )
    second_office = create_registry.Extract(
        source="пом. офис 92.pdf",
        statement_date="14.08.2024",
        cadastral_number="50:11:0050502:1947",
        property_number="92",
        property_kind="Нежилое",
    )
    create_registry.select_latest([first_office, second_office])
    assert first_office.selected and second_office.selected


def check_floor_normalization() -> None:
    assert create_registry.normalize_floor("01") == "1"
    assert create_registry.normalize_floor("02, 03") == "2, 3"
    assert create_registry.normalize_floor("1, 2") == "1, 2"
    assert create_registry.normalize_floor("подвал") == "подвал"
    assert create_registry.normalize_floor("1, Подвальный") == "1, Подвальный"


def check_property_numbers() -> None:
    designations = [
        ("кв", "61", "Жилое"),
        ("кв.", "61", "Жилое"),
        ("квартира", "61", "Жилое"),
        ("пом", "26", "Нежилое"),
        ("пом.", "26", "Нежилое"),
        ("помещение", "26", "Нежилое"),
        ("офис", "№XXIII", "Нежилое"),
    ]
    markers = ["", "номер ", "N ", "Н ", "№"]
    for designation, number, expected_kind in designations:
        for marker in markers:
            text = (
                "Местоположение: Московская область, город Красногорск, улица Ленина, дом 38 Б, "
                f"{designation} {marker}{number} 2 Зарегистрировано:"
            )
            extract = create_registry.parse_extract_text(text, "test.pdf")
            expected_number = number.lstrip("№")
            assert extract.property_number == expected_number, (designation, marker, extract.property_number)
            assert extract.property_kind == expected_kind, (designation, marker, extract.property_kind)
    assert create_registry.normalize_property_display("61") == 61
    assert create_registry.normalize_property_display("№XXIII") == "XXIII"
    assert create_registry.normalize_property_display("номер 61") == 61
    assert create_registry.normalize_property_display("N 61") == 61
    assert create_registry.normalize_property_display("Н 61") == 61
    assert create_registry.property_order(2) < create_registry.property_order(10)
    assert create_registry.property_order(10) < create_registry.property_order("17Б")
    assert create_registry.property_order("17Б") < create_registry.property_order(None)


def check_person_name_normalization() -> None:
    assert create_registry.normalize_person_name("иванов иван иванович") == "Иванов Иван Иванович"
    assert create_registry.normalize_person_name("ИВАНОВ ИВАН ИВАНОВИЧ") == "Иванов Иван Иванович"
    assert create_registry.normalize_person_name("Иванов Иван Иванович") == "Иванов Иван Иванович"
    assert create_registry.normalize_person_name("ИВАНОВ Иван иВАНОВИЧ") == "Иванов Иван Иванович"


def check_entity_inn() -> None:
    entity = create_registry.parse_entity(
        'Общество с ограниченной ответственностью "Тест", ИНН: 7702000406, ОГРН: 1027700159497'
    )
    assert entity == 'Общество с ограниченной ответственностью "Тест", ИНН: 7702000406'
    without_inn = create_registry.parse_entity('Муниципальное образование "Тест"')
    assert without_inn == 'Муниципальное образование "Тест"'


def check_no_active_rights_row() -> None:
    house = {
        "50:00:0000000:45": create_registry.HouseProperty(
            cadastral_number="50:00:0000000:45",
            floor="13",
            property_number="45",
            property_kind="Жилое",
            area=130.6,
        )
    }
    inactive = create_registry.Extract(
        source="45.pdf",
        statement_date="16.04.2024",
        cadastral_number="50:00:0000000:45",
        property_number="45",
        property_kind="Жилое",
        records=[create_registry.RightRecord(number=1, active=False, entity='ООО "Тест"')],
    )
    rows = create_registry.make_rows([inactive], house)
    assert len(rows) == 1, rows
    assert rows[0].values[0] == ""
    assert rows[0].values[6] == 45
    assert rows[0].values[11] is None
    assert rows[0].values[12] == 130.6
    # Неразобранная выписка (записей нет) строку без собственника не создаёт.
    unparsed = create_registry.Extract(
        source="broken.pdf",
        statement_date="16.04.2024",
        cadastral_number="50:00:0000000:45",
        property_number="45",
    )
    assert create_registry.make_rows([unparsed], house) == []


def check_cadastral_backfill() -> None:
    house = {
        "50:00:0000000:152": create_registry.HouseProperty(
            cadastral_number="50:00:0000000:152",
            floor="15",
            property_number="152",
            property_kind="Жилое",
            area=87.8,
        )
    }
    old = create_registry.Extract(
        source="75 старое.pdf",
        cadastral_number="50:00:0000000:75",
        property_number="75",
        property_kind="Жилое",
    )
    scan = create_registry.Extract(
        source="75.pdf",
        property_number="75",
        property_kind="Жилое",
        warnings=["Не найден кадастровый номер"],
    )
    lonely = create_registry.Extract(
        source="152.pdf",
        property_number="152",
        property_kind="Жилое",
        warnings=["Не найден кадастровый номер"],
    )
    create_registry.backfill_cadastral_numbers([scan, old, lonely], house)
    assert scan.cadastral_number == "50:00:0000000:75"
    assert "75 старое.pdf" in scan.warnings[-1]
    assert "Не найден кадастровый номер" not in scan.warnings
    assert lonely.cadastral_number == "50:00:0000000:152"
    assert "сведений о доме" in lonely.warnings[-1]
    # У двух помещений с одинаковым номером из сведений о доме не восстанавливаем.
    house["50:00:0000000:999"] = create_registry.HouseProperty(
        cadastral_number="50:00:0000000:999",
        floor="1",
        property_number="152",
        property_kind="Жилое",
        area=50.0,
    )
    ambiguous = create_registry.Extract(source="дубль.pdf", property_number="152", property_kind="Жилое")
    create_registry.backfill_cadastral_numbers([ambiguous], house)
    assert not ambiguous.cadastral_number


def check_house_area_variants() -> None:
    row = create_registry.parse_house_row("13 142 Жилое квартира Квартира 87", "50:11:0020213:10060")
    assert row.area == 87.0
    assert row.floor == "13" and row.property_number == "142"
    typical = create_registry.parse_house_row(
        "06 18 Жилое квартира данные отсутствуют 90.5", "50:11:0020213:10000"
    )
    assert typical.area == 90.5
    nonresident = create_registry.parse_house_row("-1 XVIII Нежилое данные отсутствуют 727.3", "50:11:0020213:10140")
    assert nonresident.area == 727.3


def check_floor_cell_values() -> None:
    assert create_registry.floor_cell_value("13") == 13
    assert create_registry.floor_cell_value("-1") == -1
    assert create_registry.floor_cell_value("подвал") == "подвал"
    assert create_registry.floor_cell_value("1, Подвальный") == "1, Подвальный"
    assert create_registry.floor_cell_value("1, 2") == "1, 2"
    assert create_registry.floor_cell_value("") is None
    assert create_registry.floor_cell_value(None) is None


def check_document_format() -> None:
    # OCR-слитая серия и латинское N → канонический вид.
    assert create_registry.extract_document(
        "Паспорт гражданина Российской Федерации серия 4624 N2615804, выдан 29.05.2024"
    ) == "Паспорт серия 46 24 номер 2615804"
    # Уже разбитая серия и № не меняются.
    assert create_registry.extract_document(
        "Паспорт серия 46 20 №931160, выдан 26.12.2020"
    ) == "Паспорт серия 46 20 номер 931160"
    # No + пробел тоже считается «№».
    assert create_registry.extract_document(
        "Паспорт серия 9207 N2100659, выдан 20.04.2007"
    ) == "Паспорт серия 92 07 номер 2100659"
    # Искажённая OCR дата выдачи и точка перед «выдан» не должны
    # приводить к захвату остатка строки в документ.
    assert create_registry.extract_document(
        "Паспорт гражданина Российской Федерации серия 9207 N2100659. выдан 2().04.2007, УВД "
        "ПРИВОЛЖСКОГО РАЙОНА Г. КАЗАНИ данные отсутствуют Собственность 50: 29.07.2024"
    ) == "Паспорт серия 92 07 номер 2100659"
    # «№», прочитанное OCR как «Мб».
    assert create_registry.extract_document(
        "Паспорт гражданина Российской Федерации серия 4624 Мб 15804, выдан 29.05.2024"
    ) == "Паспорт серия 46 24 номер 15804"


def check_neighbor_floors() -> None:
    def make_row(number: int, floor: str) -> "create_registry.RegistryRow":
        values: list[object] = [
            "Иванов Иван Иванович", "", "", "", "", floor, number, "Жилое",
            "50:00:0000000:1", "", "Индивидуальное", 1.0, 50.0, None,
        ]
        return create_registry.RegistryRow(
            values=values,
            source="test.pdf",
            statement_date="",
            cadastral_number="50:00:0000000:1",
            property_number=str(number),
        )

    rows = [
        make_row(1, "2"), make_row(2, "2"), make_row(3, ""), make_row(4, "2"),
        make_row(17, "6"), make_row(18, "16"), make_row(19, "6"),
        make_row(21, "7"), make_row(22, ""), make_row(23, "7"),
        make_row(30, "5"), make_row(31, "5"), make_row(32, "6"),
    ]
    create_registry.apply_neighbor_floors(rows)
    assert rows[2].values[5] == "2"
    assert any("Этаж заполнен" in warning for warning in rows[2].warnings)
    assert rows[5].values[5] == "6"
    assert any("Этаж исправлен" in warning for warning in rows[5].warnings)
    assert rows[8].values[5] == "7"
    # Граница этажей: соседи не согласны — ничего не меняем.
    assert rows[10].values[5] == "5"
    assert rows[12].values[5] == "6"

    # Подъезд с 5 квартирами на этаже: серия 6–9 на 3-м этаже неполная,
    # значит кв. 10 тоже на 3-м этаже, хотя соседи (9 и 11) не согласны.
    tower = [make_row(number, "2") for number in range(1, 6)]
    tower += [make_row(number, "3") for number in range(6, 10)]
    tower.append(make_row(10, ""))
    tower += [make_row(number, "4") for number in range(11, 16)]
    tower += [make_row(number, "5") for number in range(16, 21)]
    # Второй подъезд со сбросом этажа: 3 квартиры на этаже.
    tower += [make_row(number, "1") for number in range(21, 24)]
    tower += [make_row(number, "2") for number in range(24, 26)]
    tower.append(make_row(26, ""))
    tower += [make_row(number, "3") for number in range(27, 30)]
    tower += [make_row(number, "4") for number in range(30, 33)]
    create_registry.apply_neighbor_floors(tower)
    assert tower[9].values[5] == "3", tower[9].values[5]
    assert tower[25].values[5] == "2", tower[25].values[5]


def main() -> None:
    cases_root = PROJECT_ROOT / "cases"
    case_dirs = sorted(path for path in cases_root.iterdir() if path.is_dir()) if cases_root.is_dir() else []
    house_pdf = cases_root / "001_Ленина_38Б" / "input" / "Сведения о доме.pdf"
    if house_pdf.is_file():
        check_scanned_detection()
    check_latest_extract_selection()
    check_floor_normalization()
    check_property_numbers()
    check_person_name_normalization()
    check_entity_inn()
    check_no_active_rights_row()
    check_cadastral_backfill()
    check_house_area_variants()
    check_floor_cell_values()
    check_document_format()
    check_neighbor_floors()
    print("PASS: OCR, выписки, этажи, номера, ФИО и организации")
    total_rows = 0
    for case_dir in case_dirs:
        name, rows = run_case(case_dir)
        total_rows += rows
        print(f"PASS: {name}; строк сверено: {rows}")
    if not case_dirs:
        print("Папка cases не найдена: пропуск проверок на эталонных домах")
    print(f"Все проверки пройдены: домов {len(case_dirs)}, строк {total_rows}")


if __name__ == "__main__":
    main()
