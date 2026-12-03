"""Подтверждает получение XLSX по одному нажатию. Сетевых запросов не выполняет."""
import argparse
from datetime import datetime, timezone
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import time
from zipfile import BadZipFile, ZipFile

from native_delivery import native_filename


def receipt(directory, card, clicked_at, timeout=120):
    if not native_filename(card) or clicked_at.utcoffset() is None or timeout <= 0:
        raise ValueError("Нужны имя карточки, время нажатия с часовым поясом и положительный срок.")
    if not directory.is_dir():
        raise ValueError("Не найден каталог загрузок.")
    start = clicked_at.timestamp()
    if start > time.time() + 1:
        raise ValueError("Время нажатия оказалось в будущем.")
    path = directory / card
    deadline = start + timeout
    while True:
        try:
            before = path.stat()
            if before.st_mtime < start:
                raise ValueError("Файл с таким именем существовал до нажатия.")
            if before.st_mtime > deadline:
                return None
            data = path.read_bytes()
            after = path.stat()
            if before.st_mtime_ns == after.st_mtime_ns and before.st_size == len(data):
                with ZipFile(BytesIO(data)) as book:
                    if "xl/workbook.xml" in book.namelist() and book.testzip() is None:
                        return {"download_name": card, "clicked_utc": clicked_at.astimezone(timezone.utc).isoformat(),
                                "source_bytes": len(data),
                                "source_sha256": sha256(data).hexdigest(),
                                "downloaded_utc": datetime.fromtimestamp(after.st_mtime, timezone.utc).isoformat()}
        except (FileNotFoundError, PermissionError, BadZipFile):
            pass
        remaining = deadline - time.time()
        if remaining <= 0:
            return None
        time.sleep(min(0.25, remaining))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("card", help="Точное имя уникальной карточки")
    parser.add_argument("clicked_at", help="Время первого нажатия, ISO 8601 с часовым поясом")
    parser.add_argument("--downloads", type=Path, default=Path.home() / "Downloads")
    parser.add_argument("--timeout", type=float, default=120)
    parser.add_argument("--save", type=Path, help="Сохранить квитанцию в отдельный JSON UTF-8")
    parser.add_argument("--task-id", help="Идентификатор наблюдаемой задачи GigaCowork")
    args = parser.parse_args()
    if args.save and not (args.task_id or "").strip():
        parser.error("Для сохранения квитанции укажите --task-id.")
    try:
        result = receipt(args.downloads, args.card, datetime.fromisoformat(args.clicked_at.replace("Z", "+00:00")), args.timeout)
    except (ValueError, OSError) as exc:
        parser.exit(2, str(exc) + "\n")
    if args.save and result is not None:
        result["task_id"] = args.task_id.strip()
        with args.save.open("x", encoding="utf-8") as output:
            json.dump(result, output, ensure_ascii=False, indent=2)
    print(json.dumps(result, ensure_ascii=False))
    raise SystemExit(0 if result is not None else 1)
