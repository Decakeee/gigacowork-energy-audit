"""Проверяет опубликованный PDF, его оглавление, ссылки выпуска и байты вложений."""
import argparse
import sys
from pathlib import Path
from urllib.parse import unquote

import pymupdf

from build_report import AGENT_VERSION, QUESTIONS, REPORT_ATTACHMENTS, ROOT, SECTIONS, TAG, URL, attachment_bytes, read


def check(path):
    with pymupdf.open(path) as doc:
        pages = len(SECTIONS)
        if len(doc) != pages or [row[2] for row in doc.get_toc()] != list(range(1, pages + 1)):
            raise ValueError("Оглавление должно вести на каждую страницу документа.")
        if set(doc.embfile_names()) != set(REPORT_ATTACHMENTS):
            raise ValueError("Неверный состав вложений PDF.")
        for name, source in REPORT_ATTACHMENTS.items():
            if doc.embfile_get(name) != attachment_bytes(source):
                raise ValueError(f"Вложение {name} отличается от файла в протоколе.")
        cover = doc[0].get_text()
        if f"ВЕРСИЯ {TAG[1:]}" not in cover or f"сборка агента {AGENT_VERSION}" not in cover:
            raise ValueError("Обложка относится к другому комплекту или другой сборке агента.")
        pilot = " ".join(doc[-2].get_text().split())
        if len(QUESTIONS) < 5 or any(part not in pilot for row in QUESTIONS for part in row):
            raise ValueError("В PDF отсутствует вопрос заказчику, адресат или допущение до ответа.")
        motivation = " ".join(doc[-1].get_text().split())
        answers = read("docs/мотивация.json")
        if len(answers) != 3 or any(h.upper() not in motivation or b not in motivation for h, b in answers):
            raise ValueError("В PDF должны присутствовать все три ответа кандидата о мотивации.")
        submission = (ROOT / "docs/Сдача.md").read_text(encoding="utf-8")
        if any(body not in submission for _, body in answers):
            raise ValueError("Текст мотивации на GitHub отличается от версии для сдачи.")
        targets = {unquote(link["uri"]) for page in doc for link in page.get_links() if "uri" in link}
        if f"{URL}/releases/tag/{TAG}" not in targets:
            raise ValueError("В PDF отсутствует ссылка на текущий выпуск.")
        for kind in ("tree", "blob"):
            prefix = f"{URL}/{kind}/{TAG}/"
            for target in targets:
                if target.startswith(prefix) and not (ROOT / target[len(prefix):]).exists():
                    raise ValueError(f"Ссылка ведёт на отсутствующий материал: {target}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("path", nargs="?", type=Path, default=ROOT / "submission/03-report.pdf")
    args = parser.parse_args()
    check(args.path)
    sys.stdout.reconfigure(encoding="utf-8")
    print("Проверены страницы, вопросы заказчику, мотивация кандидата, ссылки выпуска и вложения PDF.")
