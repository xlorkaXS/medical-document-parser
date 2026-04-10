from __future__ import annotations

from pathlib import Path

from extract_anamnesis_features import process_medical_data
from generate_sample_documents import generate_sample_documents
from parse_documents import process_documents


def main() -> None:
    project_root = Path(__file__).resolve().parents[1]
    documents_dir = project_root / "data" / "raw" / "documents"
    parsed_output = project_root / "data" / "processed" / "parsed_documents.csv"
    report_output = project_root / "reports" / "medical_documents_enriched.xlsx"

    created_files = generate_sample_documents(documents_dir)
    print(f"Синтетических документов создано: {len(created_files)}")

    parsed_dataframe = process_documents(documents_dir, parsed_output)
    print(f"Документов распознано: {len(parsed_dataframe)}")

    enriched_dataframe = process_medical_data(parsed_output, report_output)
    print(f"Строк в итоговом отчете: {len(enriched_dataframe)}")

    print(f"CSV сохранен в: {parsed_output}")
    print(f"Excel-отчет сохранен в: {report_output}")


if __name__ == "__main__":
    main()
