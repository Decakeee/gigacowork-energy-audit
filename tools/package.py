"""Сборка двух архивов сдачи. Состав навыка задан явно."""
import argparse
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_STORED, ZipFile, ZipInfo

ROOT = Path(__file__).resolve().parents[1]
SKILL = ["SKILL.md", "scripts/inputs.py", "scripts/rules.py", "scripts/report.py", "scripts/provenance.py",
         "scripts/reconcile.py", "scripts/response.py", "scripts/native_check.py", "references/thresholds.json"]
PRIMARY_DATA = {
    "": ("Магазины.xlsx", "Начисления.xlsx", "Нормативы.xlsx"),
    "Магазины": ("Операции.xlsx", "Планы.xlsx", "Точки.xlsx"),
    "Месяц": ("Нормативы.xlsx", "Счета.xlsx", "Точки.xlsx"),
}
PRIMARY_GENERATORS = ("generate.py", "generate_monthly.py", "generate_stores.py")


def archive(items):
    buf = BytesIO()
    with ZipFile(buf, "w") as out:
        for name, value in items:
            info = ZipInfo(name, date_time=(2024, 1, 1, 0, 0, 0))
            info.create_system = 3
            info.compress_type = ZIP_STORED
            info.external_attr = 0o644 << 16
            out.writestr(info, value)
    return buf.getvalue()


def build(dest):
    dest.mkdir(parents=True, exist_ok=True)
    inner = archive((f, (ROOT/"skill"/f).read_bytes()) for f in SKILL)
    agent = [("electricity-audit.zip", inner)]
    agent += [(f, (ROOT/"agent"/f).read_bytes()) for f in ("system-prompt.txt", "Установка.md")]
    (dest/"01-agent.zip").write_bytes(archive(agent))
    # Дополнительные эксперименты не должны менять байты основного комплекта кандидата.
    fixtures = ROOT / "fixtures"
    inputs = [fixtures / group / "Вход" / name for group, names in PRIMARY_DATA.items() for name in names]
    references = [fixtures / group / "Эталон.xlsx" for group in PRIMARY_DATA]
    items = sorted(inputs + references)
    items.extend(fixtures / name for name in PRIMARY_GENERATORS)
    (dest/"02-test-data.zip").write_bytes(archive((p.relative_to(ROOT/"fixtures").as_posix(), p.read_bytes()) for p in items))


def build_winter(path):
    """Отдельный архив для контрольного прогона на отложенной зимней пачке."""
    root = ROOT / "fixtures"
    data = root / "Зима"
    inputs = sorted((data / "Вход").glob("*.xlsx"))
    if len(inputs) != 3:
        raise ValueError("Для зимнего прогона нужны три входные книги.")
    files = [root / "generate_winter.py", root / "generate.py", data / "Разметка.tsv", data / "Эталон.xlsx", *inputs]
    parts = [(p.relative_to(root).as_posix(), p.read_bytes()) for p in files]
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(archive(parts))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=ROOT/"build/submission")
    parser.add_argument("--winter", type=Path, help="Дополнительно собрать отдельный зимний набор по указанному пути")
    args = parser.parse_args()
    build(args.out)
    if args.winter:
        build_winter(args.winter)
