"""Паспорт расчёта в дополнительных свойствах книги Excel."""
import hashlib
import json
from pathlib import Path

from openpyxl.packaging.custom import StringProperty

PROPERTY_NAME = "EnergyAudit.Manifest.v1"
ENGINE_FILES = ("inputs.py", "provenance.py", "reconcile.py", "report.py", "rules.py")


def sha256(data):
    return hashlib.sha256(data).hexdigest()


def manifest(inputs, config_bytes):
    """Фиксирует байты источников и конфигурации, а также фактическую редакцию ядра."""
    root = Path(__file__).resolve().parent
    files = {name: sha256((root / name).read_text(encoding="utf-8").encode("utf-8"))
             for name in ENGINE_FILES}
    components = json.dumps(files, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return {"schema": 1, "algorithm_sha256": sha256(components),
            "inputs": inputs, "config_sha256": sha256(config_bytes)}


def embed(book, data):
    value = json.dumps(data, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    book.custom_doc_props.append(StringProperty(name=PROPERTY_NAME, value=value))


def retrieve(book):
    """Отсутствующий, повреждённый или неоднозначный паспорт нельзя подтвердить."""
    matches = [p for p in book.custom_doc_props if p.name == PROPERTY_NAME]
    if len(matches) != 1 or not isinstance(matches[0], StringProperty):
        raise ValueError("Не найден единственный текстовый паспорт EnergyAudit.Manifest.v1.")
    value = json.loads(matches[0].value)
    if not isinstance(value, dict) or type(value.get("schema")) is not int or value["schema"] != 1:
        raise ValueError("Неизвестный формат паспорта расчёта.")
    return value
