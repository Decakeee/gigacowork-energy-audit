"""Сборка двух архивов сдачи. Состав навыка задан явно."""
import argparse
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_STORED, ZipFile, ZipInfo

ROOT = Path(__file__).resolve().parents[1]
SKILL = ["SKILL.md", "scripts/inputs.py", "scripts/rules.py", "scripts/report.py", "scripts/provenance.py",
         "scripts/reconcile.py", "scripts/response.py", "references/thresholds.json"]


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
    items = sorted((ROOT/"fixtures").rglob("*.xlsx")) + sorted((ROOT/"fixtures").glob("generate*.py"))
    (dest/"02-test-data.zip").write_bytes(archive((p.relative_to(ROOT/"fixtures").as_posix(), p.read_bytes()) for p in items))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=ROOT/"build/submission")
    build(parser.parse_args().out)
