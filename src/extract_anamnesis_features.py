from __future__ import annotations

import argparse
import re
from pathlib import Path

import pandas as pd


def unique_join(values: list[str], separator: str = " ") -> str:
    unique_values: list[str] = []
    for value in values:
        cleaned = value.strip()
        if cleaned and cleaned not in unique_values:
            unique_values.append(cleaned)
    return separator.join(unique_values).strip()


def clean_text_footer(text_value: str) -> str:
    if not isinstance(text_value, str) or not text_value.strip():
        return ""

    lines = text_value.split("\n")
    boundary_index = len(lines)
    footer_keywords = re.compile(
        r"^\s*(врач|заведующ|эпилептолог|невролог|консультант|специалист|м\.н\.с|зав\.)",
        re.IGNORECASE,
    )

    for index in range(len(lines) - 1, -1, -1):
        stripped_line = lines[index].strip()
        if not stripped_line or footer_keywords.search(stripped_line):
            boundary_index = index
        else:
            break

    return "\n".join(lines[:boundary_index]).strip()


def split_sentences(text_value: str) -> list[str]:
    if not isinstance(text_value, str):
        return []
    return [item.strip() for item in re.split(r"(?<=[.?!])\s+(?=[А-ЯЁ])", text_value) if item.strip()]


def extract_contextual_info(text_value: str) -> dict[str, str]:
    empty_result = {
        "pregnancy": "",
        "tbi": "",
        "febrile_seizures": "",
        "family_history": "",
    }
    if not isinstance(text_value, str):
        return empty_result

    keywords = {
        "pregnancy": [
            r"\bперинатальн",
            r"антенатальн",
            r"\bбеременност",
            r"\bгестаци",
            r"\bрод(ы|ов|ами|овая)\b",
            r"\bродил(ась|ся)\b",
            r"кесарев",
            r"\bапгар\b",
            r"\bасфикси",
            r"токсикоз",
            r"угроза прерывания",
        ],
        "tbi": [
            r"\b([ЗО]?ЧМТ)\b",
            r"\bсгм\b",
            r"сотрясени",
            r"травм.{1,8}головы",
            r"перелом.{1,15}(черепа|кости|головы)",
            r"кефалогематома",
        ],
        "febrile_seizures": [r"фебрильные судороги"],
        "family_history": [
            r"\bнаследственн",
            r"семейн(ому|ый) анамнезу?",
            r"\bматер(и|ь)\b",
            r"\bотца\b",
            r"\bсестр(ы|а)\b",
            r"\bбрат(а|)\b",
            r"\bдвоюродн",
            r"родствен",
        ],
    }
    family_history_context = [r"эпилепси", r"судорог"]
    extracted = {key: [] for key in keywords}

    for sentence in split_sentences(text_value):
        for category, patterns in keywords.items():
            if any(re.search(pattern, sentence, re.IGNORECASE) for pattern in patterns):
                if category == "family_history":
                    if re.search(r"\bнаследственн|семейн(ому|ый) анамнезу?", sentence, re.IGNORECASE) or re.search(
                        "|".join(family_history_context),
                        sentence,
                        re.IGNORECASE,
                    ):
                        extracted[category].append(sentence)
                else:
                    extracted[category].append(sentence)

    return {key: unique_join(values) for key, values in extracted.items()}


def extract_research_info(text_value: str) -> dict[str, str]:
    empty_result = {
        "mrt": "",
        "eeg": "",
        "uzi": "",
        "echokg": "",
        "hmecg": "",
        "ecg": "",
        "blood_test": "",
        "urine_test": "",
        "concentration_test": "",
    }
    if not isinstance(text_value, str):
        return empty_result

    specific_keywords = {
        "mrt": (r"\bМРТ\b", r"\bМРА\b"),
        "eeg": (r"\bЭЭГ\b", r"ВЭЭГМ", r"Видео-ЭЭГ", r"видео-ЭЭГ", r"видео ЭЭГ"),
        "uzi": (r"\bУЗИ\b", r"\bУЗДГ\b"),
        "echokg": (r"Эхо-КГ", r"ЭхоКГ", r"ЭХО-КГ"),
        "hmecg": (r"ХМ-ЭКГ",),
        "ecg": (r"\bЭКГ\b",),
        "blood_test": (r"анализ.? крови", r"\bОАК\b", r"\bБАК\b", r"\bБХК\b"),
        "urine_test": (r"анализ.? мочи", r"\bОАМ\b"),
    }
    extracted = {key: [] for key in empty_result}

    for line in text_value.split("\n"):
        stripped_line = line.strip()
        if not stripped_line:
            continue

        for sentence in split_sentences(stripped_line):
            for key, patterns in specific_keywords.items():
                if any(re.search(pattern, sentence, re.IGNORECASE) for pattern in patterns):
                    extracted[key].append(sentence)
            if re.search(r"анализ", sentence, re.IGNORECASE) and re.search(r"концентрац", sentence, re.IGNORECASE):
                extracted["concentration_test"].append(sentence)

    return {key: unique_join(values, separator="\n") for key, values in extracted.items()}


def read_input_table(input_path: Path) -> pd.DataFrame:
    if input_path.suffix.lower() == ".csv":
        return pd.read_csv(input_path)
    if input_path.suffix.lower() in {".xlsx", ".xls"}:
        return pd.read_excel(input_path)
    raise ValueError(f"Неподдерживаемый формат входного файла: {input_path.suffix}")


def enrich_dataframe(dataframe: pd.DataFrame) -> pd.DataFrame:
    dataframe = dataframe.copy()

    for column in ["Заключение", "Рекомендации"]:
        if column in dataframe.columns:
            dataframe[column] = dataframe[column].apply(clean_text_footer)

    required_columns = ["Анамнез", "Неврологический статус"]
    missing_columns = [column for column in required_columns if column not in dataframe.columns]
    if missing_columns:
        raise ValueError(f"Входной файл не содержит обязательные столбцы: {', '.join(missing_columns)}")

    results: list[dict[str, str]] = []

    for _, row in dataframe.iterrows():
        anamnesis_text = str(row.get("Анамнез", ""))
        neurostatus_text = str(row.get("Неврологический статус", ""))

        context = extract_contextual_info(anamnesis_text)
        research_from_anamnesis = extract_research_info(anamnesis_text)
        research_from_neurostatus = extract_research_info(neurostatus_text)

        combined_research = {}
        for key in research_from_anamnesis:
            combined_research[key] = unique_join(
                [research_from_anamnesis.get(key, ""), research_from_neurostatus.get(key, "")],
                separator="\n",
            )

        results.append({**context, **combined_research})

    extracted_df = pd.DataFrame(results)
    title_map = {
        "pregnancy": "Информация по беременности",
        "tbi": "Информация по ЧМТ",
        "febrile_seizures": "Информация по фебрильным судорогам",
        "family_history": "Информация по семейному анамнезу",
        "mrt": "МРТ",
        "eeg": "ЭЭГ",
        "uzi": "УЗИ",
        "echokg": "Эхо-КГ",
        "hmecg": "ХМ-ЭКГ",
        "ecg": "ЭКГ",
        "blood_test": "Анализы крови",
        "urine_test": "Анализы мочи",
        "concentration_test": "Концентрация препаратов",
    }

    for key, title in title_map.items():
        if key in extracted_df.columns:
            dataframe[title] = extracted_df[key]

    return dataframe


def process_medical_data(input_path: Path, output_path: Path) -> pd.DataFrame:
    dataframe = read_input_table(input_path)
    enriched = enrich_dataframe(dataframe)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    enriched.to_excel(output_path, index=False, engine="openpyxl")
    return enriched


def main() -> None:
    parser = argparse.ArgumentParser(description="Извлечение признаков из анамнеза и исследований.")
    parser.add_argument(
        "--input",
        type=Path,
        default=Path(__file__).resolve().parents[1] / "data" / "processed" / "parsed_documents.csv",
        help="Путь к входному CSV/XLSX-файлу.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).resolve().parents[1] / "reports" / "medical_documents_enriched.xlsx",
        help="Путь к выходному Excel-файлу.",
    )
    args = parser.parse_args()

    enriched = process_medical_data(args.input, args.output)
    print(f"Обработано записей: {len(enriched)}")
    print(f"Результат сохранен в: {args.output}")


if __name__ == "__main__":
    main()
