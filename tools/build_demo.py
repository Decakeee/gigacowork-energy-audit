"""Собирает автономную версию демонстрации для статического хостинга."""

from __future__ import annotations

import argparse
import base64
import hashlib
import io
import shutil
import tarfile
import urllib.request
from pathlib import Path
from zipfile import ZipFile
import json

ROOT = Path(__file__).resolve().parents[1]
VERSION = "0.27.7"
ARCHIVE = f"https://registry.npmjs.org/pyodide/-/pyodide-{VERSION}.tgz"
SHA512 = "RUSVJlhQdfWfgO9hVHCiXoG+nVZQRS5D9FzgpLJ/VcgGBLSAKoPL8kTiOikxbHQm1kRISeWUBdulEgO26qpSRA=="
RUNTIME_FILES = (
    "pyodide.js",
    "pyodide.asm.js",
    "pyodide.asm.wasm",
    "python_stdlib.zip",
    "pyodide-lock.json",
)
LICENSES = {
    "Pyodide-LICENSE.txt": (
        f"https://raw.githubusercontent.com/pyodide/pyodide/{VERSION}/LICENSE",
        "1f256ecad192880510e84ad60474eab7589218784b9a50bc7ceee34c2b91f1d5",
    ),
    "CPython-LICENSE.txt": (
        "https://raw.githubusercontent.com/python/cpython/v3.12.7/LICENSE",
        "3b2f81fe21d181c499c59a256c8e1968455d6689d269aa85373bfb6af41da3bf",
    ),
}


WHEELS = {
    "openpyxl.whl": ("https://files.pythonhosted.org/packages/c0/da/977ded879c29cbd04de313843e76868e6e13408a94ed6b987245dc7c8506/openpyxl-3.1.5-py2.py3-none-any.whl", "5282c12b107bffeef825f4617dc029afaf41d0ea60823bbb665ef3079dc79de2"),
    "et_xmlfile.whl": ("https://files.pythonhosted.org/packages/c1/8b/5fe2cc11fee489817272089c4203e679c63b570a5aaeb18d852ae3cbba6a/et_xmlfile-2.0.0-py3-none-any.whl", "7a91720bc756843502c3b7504c77b8fe44217c85c537d85037f0f536151b2caa"),
}


def download(url: str) -> bytes:
    """Читает данные сборки. Во время работы демонстрации этот код не вызывается."""
    with urllib.request.urlopen(url, timeout=60) as response:
        return response.read()


def build(cache: Path | None = None) -> Path:
    """Копирует явный список файлов, проверяя контрольную сумму среды Python."""
    target = ROOT / "build/pages"
    vendor = target / "vendor/pyodide"
    vendor.mkdir(parents=True, exist_ok=True)
    data = cache.read_bytes() if cache else download(ARCHIVE)
    if base64.b64encode(hashlib.sha512(data).digest()).decode() != SHA512:
        raise ValueError("Контрольная сумма архива Pyodide не совпала.")
    with tarfile.open(fileobj=io.BytesIO(data), mode="r:gz") as archive:
        for name in RUNTIME_FILES:
            stream = archive.extractfile(f"package/{name}")
            if stream is None:
                raise ValueError(f"Файл {name} отсутствует в поставке.")
            (vendor / name).write_bytes(stream.read())
    for name, (url, digest) in LICENSES.items():
        content = download(url)
        if hashlib.sha256(content).hexdigest() != digest:
            raise ValueError(f"Контрольная сумма {name} не совпала.")
        (vendor / name).write_bytes(content)
    for name in ("index.html", "style.css", "app.js", "worker.js"):
        shutil.copyfile(ROOT / "demo" / name, target / name)
    for name, (url, digest) in WHEELS.items():
        content = download(url)
        if hashlib.sha256(content).hexdigest() != digest:
            raise ValueError(f"Контрольная сумма {name} не совпала.")
        (vendor / name).write_bytes(content)
    with ZipFile(ROOT / "submission/01-agent.zip") as packed:
        (target / "skill.zip").write_bytes(packed.read("electricity-audit.zip"))
    examples = []
    for key, title, folder in (("base", "Базовая сверка · 28 строк", ""), ("stores", "Нормативы магазинов · 25 строк", "Магазины"), ("monthly", "Итог месяца · 22 строки", "Месяц")):
        files = []
        output = target / "examples" / key
        output.mkdir(parents=True, exist_ok=True)
        for file in sorted((ROOT / "fixtures" / folder / "Вход").glob("*.xlsx")):
            shutil.copyfile(file, output / file.name)
            files.append(file.name)
        if len(files) != 3:
            raise ValueError(f"В примере {key} требуется три книги.")
        examples.append({"key": key, "title": title, "files": files})
    (target / "examples.json").write_text(json.dumps(examples, ensure_ascii=False), encoding="utf-8")
    (target / ".nojekyll").touch()
    return target


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--archive", type=Path, help="использовать ранее скачанный npm-архив")
    print(build(parser.parse_args().archive))
