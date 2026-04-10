from __future__ import annotations

import argparse
from pathlib import Path

from docx import Document
from odf.opendocument import OpenDocumentText
from odf.text import P


SAMPLE_DOCUMENTS = [
    {
        "filename": "patient_001.docx",
        "content": """12.03.2026
Пациент: Иванов Иван Иванович 15.04.1998 г.р.
Дата приема: 12.03.2026

Жалобы:
Эпизоды кратковременной потери сознания, головная боль, утомляемость.

Анамнез:
Беременность у матери протекала с выраженным токсикозом, роды срочные. В возрасте 7 лет перенес сотрясение головного мозга после падения. В детстве отмечались фебрильные судороги. По семейному анамнезу у матери были судорожные приступы. МРТ головного мозга без очаговой патологии. ЭЭГ с эпилептиформной активностью в височных отделах. Общий анализ крови без значимых отклонений.

Неврологический статус:
Сознание ясное. Очаговой неврологической симптоматики нет. Рекомендовано видео-ЭЭГ наблюдение.

Заключение:
Вероятна фокальная эпилепсия с редкими приступами.

Рекомендации:
Контроль ЭЭГ, консультация эпилептолога, повторный прием через 3 месяца.

Врач-невролог Петров П.П.
Зав. отд.
""",
    },
    {
        "filename": "patient_002.docx",
        "content": """05.02.2026
Пациентка: Смирнова Анна Сергеевна 22.08.2004 г.р.
Дата приема: 05.02.2026

Жалобы:
Головокружение, тревожность, эпизоды слабости.

Анамнез:
Беременность и роды без особенностей. Ранее значимых неврологических событий не отмечалось. Выполнено УЗИ сосудов шеи без значимых изменений. ЭКГ без острой патологии. Анализ мочи без отклонений.

Неврологический статус:
Менингеальные симптомы отрицательные. Координаторные пробы выполняет удовлетворительно.

Заключение:
Данных за эпилепсию не выявлено. Более вероятны вегетативные проявления на фоне тревожного расстройства.

Рекомендации:
Повторная консультация невролога, дневник симптомов.

Врач-невролог Соколова И.И.
Зав. отд.
""",
    },
    {
        "filename": "patient_003.odt",
        "content": """18.01.2026
Пациент: Кузнецов Артем Олегович 03.11.2012 г.р.
Дата приема: 18.01.2026

Жалобы:
Ночные эпизоды замирания, подергивания в правой руке.

Анамнез:
Беременность протекала с угрозой прерывания, ребенок рожден путем кесарева сечения. В 2 года перенес кефалогематому. У двоюродного брата отмечались судороги. Видео-ЭЭГ мониторинг выявил регионарную эпилептиформную активность. МРТ головного мозга без структурных изменений. Выполнялся анализ концентрации препарата в крови.

Неврологический статус:
Контактен, инструкции выполняет. Патологических рефлексов нет.

Заключение:
Клиническая картина соответствует эпилепсии детского возраста.

Рекомендации:
Динамический контроль, повторное ЭЭГ-исследование и коррекция терапии по уровню концентрации препарата.

Врач-эпилептолог Орлова Е.В.
Зав. отд.
""",
    },
]


def write_docx(path: Path, content: str) -> None:
    document = Document()
    for paragraph in content.strip().split("\n\n"):
        document.add_paragraph(paragraph)
    document.save(path)


def write_odt(path: Path, content: str) -> None:
    document = OpenDocumentText()
    for paragraph in content.strip().split("\n\n"):
        document.text.addElement(P(text=paragraph))
    document.save(str(path))


def generate_sample_documents(output_dir: Path) -> list[Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    created_files: list[Path] = []

    for sample in SAMPLE_DOCUMENTS:
        target = output_dir / sample["filename"]
        if target.suffix.lower() == ".docx":
            write_docx(target, sample["content"])
        elif target.suffix.lower() == ".odt":
            write_odt(target, sample["content"])
        else:
            raise ValueError(f"Неподдерживаемый формат демонстрационного файла: {target.suffix}")
        created_files.append(target)

    return created_files


def main() -> None:
    parser = argparse.ArgumentParser(description="Генерация синтетических медицинских документов.")
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path(__file__).resolve().parents[1] / "data" / "raw" / "documents",
        help="Папка для сохранения синтетических документов.",
    )
    args = parser.parse_args()

    created_files = generate_sample_documents(args.output_dir)
    print(f"Создано файлов: {len(created_files)}")
    for path in created_files:
        print(path)


if __name__ == "__main__":
    main()
