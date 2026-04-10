from __future__ import annotations

import argparse
import re
from pathlib import Path

import pandas as pd
from docx import Document
from odf import teletype, text
from odf.opendocument import load as load_odt
from tqdm import tqdm

try:
    import win32com.client  # type: ignore
    import win32com.client.gencache  # type: ignore
except ImportError:  # pragma: no cover
    win32com = None


SECTION_ALIASES = {
    "Жалобы": "Жалобы",
    "Анамнез": "Анамнез",
    "Неврологический статус": "Неврологический статус",
    "Заключение": "Заключение",
    "Диагноз": "Заключение",
    "Основной диагноз": "Заключение",
    "Рекомендации": "Рекомендации",
    "Рекомендовано": "Рекомендации",
    "Противосудорожная терапия": "Противосудорожная терапия",
}

OUTPUT_COLUMNS = [
    "Источник файла",
    "ФИО",
    "Дата рождения",
    "Дата приема",
    "Признак эпилепсии",
    "Жалобы",
    "Анамнез",
    "Неврологический статус",
    "Заключение",
    "Рекомендации",
    "Ошибка",
]


def read_doc_win32(file_path: Path) -> str | None:
    if win32com is None:
        raise RuntimeError("Для чтения .doc требуется pywin32 и Microsoft Word на Windows.")

    word_app = None
    try:
        win32com.client.gencache.EnsureModule(  # type: ignore[attr-defined]
            "{00020905-0000-0000-C000-000000000046}",
            0,
            8,
            4,
        )
        word_app = win32com.client.Dispatch("Word.Application")  # type: ignore[attr-defined]
        word_app.Visible = False
        document = word_app.Documents.Open(str(file_path.resolve()))
        text_content = document.Range().Text
        document.Close(False)
        return text_content
    finally:
        if word_app is not None:
            word_app.Quit()


def read_docx(file_path: Path) -> str:
    document = Document(file_path)
    return "\n".join(paragraph.text for paragraph in document.paragraphs)


def read_odt(file_path: Path) -> str:
    document = load_odt(file_path)
    paragraphs = document.getElementsByType(text.P)
    return "\n".join(teletype.extractText(paragraph) for paragraph in paragraphs)


def read_document(file_path: Path) -> str | None:
    suffix = file_path.suffix.lower()
    if suffix == ".doc":
        return read_doc_win32(file_path)
    if suffix == ".docx":
        return read_docx(file_path)
    if suffix == ".odt":
        return read_odt(file_path)
    return None


def normalize_text(raw_text: str | None) -> str:
    if not raw_text:
        return ""

    text_value = raw_text.replace("\r\n", "\n").replace("\r", "\n")
    text_value = text_value.replace("\x07", "").replace("\x0b", "\n")
    text_value = re.sub(r"\n{3,}", "\n\n", text_value)
    return text_value.strip()


def parse_sections(text_value: str) -> dict[str, str]:
    pattern = re.compile(
        r"^\s*(" + "|".join(re.escape(key) for key in SECTION_ALIASES) + r")\s*:?",
        re.IGNORECASE | re.MULTILINE,
    )
    matches = list(pattern.finditer(text_value))
    parsed_data: dict[str, str] = {}

    if not matches:
        parsed_data["preamble"] = text_value.strip()
        return parsed_data

    parsed_data["preamble"] = text_value[: matches[0].start()].strip()

    for index, match in enumerate(matches):
        start_pos = match.end()
        end_pos = matches[index + 1].start() if index + 1 < len(matches) else len(text_value)
        content = text_value[start_pos:end_pos].strip()

        header_found = match.group(1)
        canonical_header = SECTION_ALIASES.get(header_found.capitalize(), header_found.capitalize())

        if canonical_header in parsed_data:
            parsed_data[canonical_header] = f"{parsed_data[canonical_header]}\n{content}".strip()
        else:
            parsed_data[canonical_header] = content

    return parsed_data


def detect_epilepsy(conclusion_text: str) -> str:
    if not conclusion_text:
        return "Нет данных"

    lowered = conclusion_text.lower()
    positive_keywords = [
        "эпилепс",
        "эпилептиформная",
        "эпи.",
        "эписиндром",
        "судорожный синдром",
        "генерализованный приступ",
    ]
    negative_patterns = [
        r"не выявлено",
        r"данных за .* нет",
        r"исключена",
        r"отсутствуют",
        r"не зарегистрировано",
        r"убедительных данных",
    ]

    if any(re.search(pattern, lowered) for pattern in negative_patterns):
        return "Нет"
    if any(keyword in lowered for keyword in positive_keywords):
        return "Да"
    return "Нет"


def extract_patient_metadata(preamble_text: str) -> tuple[str, str, str]:
    fio = "Не найдено"
    birth_date = "Не найдено"
    visit_date = "Не найдено"

    prefixed_name = re.search(
        r"(?:Пациент|Пациентка|Обследуемый|Обследуемая|Ф\.?И\.?О\.?)\s*:?\s+"
        r"([А-ЯЁ][а-яё]+(?:\s+[А-ЯЁ][а-яё]+){1,2})",
        preamble_text,
        re.IGNORECASE,
    )
    if prefixed_name:
        fio = prefixed_name.group(1).strip()
    else:
        full_name = re.search(r"([А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+)", preamble_text)
        if full_name:
            fio = full_name.group(1).strip()

    birth_date_match = re.search(r"(\d{2}\.\d{2}\.\d{4})\s*г\.?р[\.,]?", preamble_text, re.IGNORECASE)
    if birth_date_match:
        birth_date = birth_date_match.group(1)

    all_dates = re.findall(r"\d{2}\.\d{2}\.(?:\d{4}|\d{2})\b", preamble_text)
    candidate_dates = [value for value in all_dates if value != birth_date]
    if candidate_dates:
        visit_date = candidate_dates[0]

    return fio, birth_date, visit_date


def collect_documents(input_dir: Path) -> list[Path]:
    return sorted(
        path
        for path in input_dir.iterdir()
        if path.is_file() and path.suffix.lower() in {".doc", ".docx", ".odt"}
    )


def process_documents(input_dir: Path, output_path: Path) -> pd.DataFrame:
    documents = collect_documents(input_dir)
    if not documents:
        raise FileNotFoundError(f"В папке '{input_dir}' не найдено документов .doc, .docx или .odt.")

    records: list[dict[str, str]] = []

    for file_path in tqdm(documents, desc="Обработка документов"):
        record = {"Источник файла": file_path.name}
        try:
            raw_text = read_document(file_path)
            if not raw_text:
                record["Ошибка"] = "Не удалось прочитать текст документа."
                records.append(record)
                continue

            normalized_text = normalize_text(raw_text)
            structured_data = parse_sections(normalized_text)
            preamble = structured_data.get("preamble", "")
            fio, birth_date, visit_date = extract_patient_metadata(preamble)
            conclusion = structured_data.get("Заключение", "")

            record.update(
                {
                    "ФИО": fio,
                    "Дата рождения": birth_date,
                    "Дата приема": visit_date,
                    "Признак эпилепсии": detect_epilepsy(conclusion),
                    "Жалобы": structured_data.get("Жалобы", ""),
                    "Анамнез": structured_data.get("Анамнез", ""),
                    "Неврологический статус": structured_data.get("Неврологический статус", ""),
                    "Заключение": conclusion,
                    "Рекомендации": structured_data.get("Рекомендации", ""),
                    "Ошибка": "",
                }
            )
        except Exception as error:
            record["Ошибка"] = str(error)
        records.append(record)

    dataframe = pd.DataFrame(records).reindex(columns=OUTPUT_COLUMNS)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    dataframe.to_csv(output_path, index=False, encoding="utf-8-sig")
    return dataframe


def main() -> None:
    parser = argparse.ArgumentParser(description="Парсинг медицинских документов в структурированный CSV.")
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=Path(__file__).resolve().parents[1] / "data" / "raw" / "documents",
        help="Папка с документами .doc, .docx, .odt.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).resolve().parents[1] / "data" / "processed" / "parsed_documents.csv",
        help="Путь к выходному CSV-файлу.",
    )
    args = parser.parse_args()

    dataframe = process_documents(args.input_dir, args.output)
    print(f"Обработано документов: {len(dataframe)}")
    print(f"Результат сохранен в: {args.output}")


if __name__ == "__main__":
    main()
