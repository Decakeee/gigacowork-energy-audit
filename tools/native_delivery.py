"""Независимые признаки наблюдаемой выдачи книги в интерфейсе GigaCowork."""
import re


def native_filename(name):
    return isinstance(name, str) and re.fullmatch(r"Сверка-[0-9a-f]{32}\.xlsx", name) is not None


def delivery_outcome(reply, retrieval):
    """Первую карточку и запросы согласования отмечает наблюдатель. Файл подтверждает отдельная загрузка."""
    first = reply["native_filename"] and reply["first_response_card"] is True and retrieval == "task_card"
    clean = type(reply["confirmation_count"]) is int and reply["confirmation_count"] == 0
    return {"first_card_download": first, "without_confirmation": clean, "direct_without_confirmation": first and clean}


def click_outcome(item):
    """Отражает результат первого нажатия отдельно от появления карточки в первоначальном ответе."""
    clicks, first = item["download_attempts"], item["first_click_downloaded"]
    if clicks is None and first is None and item["retrieval"] == "unavailable" and item.get("observation_lost") is True:
        return {"download_attempts": None, "first_click_downloaded": None}
    if type(clicks) is not int or clicks < 0 or (first is not None and type(first) is not bool):
        raise ValueError("Нужны целое число попыток скачивания и наблюдение первого клика true/false/null.")
    if clicks == 0 and first is not None:
        raise ValueError("Когда кликов не было, результат первого клика должен быть null.")
    if item["retrieval"] == "unavailable":
        if first is True:
            raise ValueError("У недоступной книги нельзя подтвердить успешный первый клик.")
    elif clicks < 1 or (first is False and clicks == 1):
        raise ValueError("Число кликов несовместимо с фактом скачивания и исходом первой попытки.")
    return {"download_attempts": clicks, "first_click_downloaded": first}
