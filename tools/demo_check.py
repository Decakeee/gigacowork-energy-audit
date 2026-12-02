"""Проверка браузерной сверки по скачанной книге и независимому эталону."""
import argparse
from contextlib import contextmanager
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
import tempfile
from threading import Thread

from playwright.sync_api import expect, sync_playwright
from verify import ROOT, score


@contextmanager
def local_site():
    handler = partial(SimpleHTTPRequestHandler, directory=str(ROOT / "build/pages"))
    with ThreadingHTTPServer(("127.0.0.1", 0), handler) as server:
        thread = Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            yield f"http://127.0.0.1:{server.server_port}/"
        finally:
            server.shutdown()
            thread.join()


def check(url, chrome, screenshots):
    groups = [("monthly", "Месяц", 22), ("base", "", 28), ("stores", "Магазины", 25), ("upload", "Месяц", 22)]
    with sync_playwright() as pw, tempfile.TemporaryDirectory() as temp:
        browser = pw.chromium.launch(executable_path=chrome)
        page = browser.new_page(viewport={"width": 1180, "height": 820})
        outbound = []
        page.context.on("request", lambda r: outbound.append(r.method) if r.method != "GET" else None)
        page.goto(url)
        for key, folder, count in groups:
            page.locator("#source").select_option(key)
            ref = ROOT / "fixtures" / folder
            if key == "upload":
                page.locator("#files").set_input_files(sorted((ref/"Вход").glob("*.xlsx"), reverse=True))
            page.get_by_role("button", name="Запустить сверку").click()
            expect(page.locator("#status")).to_have_text(f"Проверено строк: {count}.", timeout=90000)
            with page.expect_download() as downloaded:
                page.get_by_role("link", name="Скачать Сверка.xlsx").click()
            path = Path(temp) / (key + ".xlsx")
            downloaded.value.save_as(path)
            metrics = score(path, ref / "Эталон.xlsx")
            assert metrics["schema"] and metrics["accuracy"] == 1 and not metrics["errors"] and not metrics["invented"], metrics
            if key == "monthly" and screenshots:
                page.screenshot(path=str(screenshots / "desktop.png"), full_page=True)
                page.set_viewport_size({"width": 375, "height": 800})
                assert page.evaluate("document.documentElement.scrollWidth <= window.innerWidth")
                page.screenshot(path=str(screenshots / "mobile.png"), full_page=True)
        # Отказ на неверном комплекте должен убрать ссылку на предыдущий результат.
        single = sorted((ROOT / "fixtures/Вход").glob("*.xlsx"))[0]
        page.locator("#files").set_input_files(single)
        expect(page.get_by_role("button", name="Запустить сверку")).to_be_disabled()
        expect(page.get_by_role("link", name="Скачать Сверка.xlsx")).to_have_count(0)
        assert not outbound, outbound
        browser.close()
        print("Проверены три примера, свои вложения и скачанные книги.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--url")
    parser.add_argument("--chrome")
    parser.add_argument("--screenshots", type=Path)
    args = parser.parse_args()
    if args.screenshots:
        args.screenshots.mkdir(parents=True, exist_ok=True)
    if args.url:
        check(args.url, args.chrome, args.screenshots)
    else:
        with local_site() as address:
            check(address, args.chrome, args.screenshots)
