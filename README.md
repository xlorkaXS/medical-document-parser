# Извлечение структурированных данных из медицинских документов

Демо-проект по обработке медицинских заключений и формированию структурированного датасета из документов форматов `.doc`, `.docx` и `.odt`.

Репозиторий показывает подход к:

- чтению документов разных форматов;
- выделению разделов `Жалобы`, `Анамнез`, `Неврологический статус`, `Заключение`, `Рекомендации`;
- извлечению базовых метаданных пациента из преамбулы документа;
- формированию табличного датасета для последующей аналитики;
- извлечению признаков из анамнеза и упоминаний исследований.

Для воспроизводимости в репозитории используются синтетические примеры документов.

## Что внутри

```text
.
|-- data/
|   |-- raw/
|   |   `-- documents/
|   `-- processed/
|-- reports/
|-- src/
|   |-- extract_anamnesis_features.py
|   |-- generate_sample_documents.py
|   |-- parse_documents.py
|   `-- run_demo.py
|-- requirements.txt
`-- README.md
```

## Быстрый старт

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python src/run_demo.py
```

## Пошаговый запуск

### 1. Генерация синтетических документов

```bash
python src/generate_sample_documents.py ^
  --output-dir data/raw/documents
```

### 2. Первичный парсинг документов в CSV

```bash
python src/parse_documents.py ^
  --input-dir data/raw/documents ^
  --output data/processed/parsed_documents.csv
```

### 3. Извлечение признаков из анамнеза и исследований

```bash
python src/extract_anamnesis_features.py ^
  --input data/processed/parsed_documents.csv ^
  --output reports/medical_documents_enriched.xlsx
```

## Результаты

После запуска пайплайна будут созданы:

- `data/raw/documents/*.docx`
- `data/raw/documents/*.odt`
- `data/processed/parsed_documents.csv`
- `reports/medical_documents_enriched.xlsx`

## Особенности

- Поддержка `.doc` реализована через `pywin32` и Microsoft Word на Windows.
- В демо-наборе используются `.docx` и `.odt`, чтобы проект можно было запустить без рабочих данных.
- Все документы и результаты в репозитории синтетические.

## Технологии

- Python
- pandas
- python-docx
- odfpy
- openpyxl
- pywin32
- regex
