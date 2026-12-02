"""Точка входа навыка: три вложения XLSX в произвольном порядке и каталог результата."""
import argparse
import json
import sys
from pathlib import Path
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException

from inputs import ROLES, number, read_input
from provenance import manifest, sha256
from report import create_report
from response import ACTIONS, facts


def run(files, output_dir, config=None):
    if len(files) != 3 or len({p.resolve() for p in files}) != 3:
        raise ValueError("Нужны три разных файла XLSX: начисления, нормативы и магазины.")
    roles, input_hashes = {}, {}
    for path in files:
        if path.suffix.lower() != ".xlsx":
            raise ValueError(f"{path.name}: нужен формат XLSX.")
        snapshot = path.read_bytes()
        role, records = read_input(path, content=snapshot)
        if role in roles:
            raise ValueError(f"Две книги имеют роль «{ROLES[role]}».")
        roles[role] = records
        input_hashes[role] = {"name": path.name, "sha256": sha256(snapshot)}
    if not roles["charges"]:
        raise ValueError("Выгрузка начислений пуста.")
    config = config or Path(__file__).resolve().parents[1] / "references" / "thresholds.json"
    config_bytes = config.read_bytes()
    settings = json.loads(config_bytes.decode("utf-8-sig"))
    if not isinstance(settings, dict):
        raise ValueError("Конфигурация порогов должна быть объектом JSON.")
    thresholds = tuple(number(settings.get(k)) for k in ("consumption_pct", "net_amount_pct"))
    if any(n is None or n < 0 for n in thresholds):
        raise ValueError("Пороги в справочнике должны быть неотрицательными числами.")
    target = output_dir / "Сверка.xlsx"
    if target.resolve() in {p.resolve() for p in files}:
        raise ValueError("Путь результата совпадает с одним из вложений.")
    return create_report(roles, target, thresholds, manifest(input_hashes, config_bytes))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("files", metavar="XLSX", nargs=3, type=Path)
    parser.add_argument("--output-dir", required=True, type=Path, help="Каталог результата")
    parser.add_argument("--save-summary", action="store_true", help="Сохранить JSON для проверки черновика ответа")
    args = parser.parse_args()
    try:
        result = run(args.files, args.output_dir)
        if args.save_summary:
            path = args.output_dir / "Сверка.json"
            result["facts"] = facts(result)
            result["allowed_advice"] = ACTIONS
            path.write_text(json.dumps(result, ensure_ascii=False), encoding="utf-8")
    except (OSError, ValueError, BadZipFile, InvalidFileException, KeyError) as error:
        print(json.dumps({"error": str(error)}, ensure_ascii=False), file=sys.stderr)
        return 2
    print(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
