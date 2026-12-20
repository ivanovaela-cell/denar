"""Тесты окна расчёта (denar.gui): страница, API-эндпоинты, Excel, «Выход».

Сервер поднимается в отдельном потоке на 127.0.0.1 со случайным портом —
ни браузер, ни дисплей не нужны, запросы идут через ``urllib``.
"""

from __future__ import annotations

import base64
import io
import json
import threading
import time
import urllib.error
import urllib.request
from pathlib import Path

import pytest

from denar import __version__, cli, gui
from denar.parser import parse
from denar.report import HAS_OPENPYXL

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "examples"
BORSCHT = EXAMPLES / "borscht.den"
SAMPLE_XLSX = EXAMPLES / "sample_price.xlsx"
SAMPLE_PDF = EXAMPLES / "sample_price.pdf"
SAMPLE_SCAN = EXAMPLES / "sample_scan.pdf"

#: Мини-калькуляция с одним источником ``market``: мука 50,00 за кг, 0,050 кг на порцию.
MINI_DEN = (
    'source market "Рынок" date "2026-01-15"\n'
    "price muka_v_s 50,00 per kg from market\n"
    "yield dish 10 portion\n"
    "norm dish muka_v_s 0,050 kg per portion\n"
    "rule dish = sum(muka_v_s)\n"
)

#: Мини-калькуляция с заведомо ложным check: 50,00 × 0,050 = 2,50 > 1,00.
FAIL_CHECK_DEN = MINI_DEN + 'check dish <= 1,00 "дешевле рубля"\n'

#: .den с двумя блюдами: нужно выбирать ``dish``.
TWO_DISHES_DEN = (
    MINI_DEN
    + "yield soup 5 portion\n"
    "norm soup muka_v_s 0,100 kg per portion\n"
    "rule soup = sum(muka_v_s)\n"
)

#: CSV-прайс: шапка, хорошая строка и строка с нечисловой ценой (пропуск).
CSV_PRICE = (
    "name;price;unit\n"
    "Мука в/с;60,00;kg\n"
    "Соль;abc;kg\n"
).encode("utf-8")


def _b64(data: bytes | str) -> str:
    """Строка base64 для JSON-запроса (текст кодируется в UTF-8)."""
    if isinstance(data, str):
        data = data.encode("utf-8")
    return base64.b64encode(data).decode("ascii")


def _upload(name: str, data: bytes | str) -> dict:
    """Поле файла запроса: ``{"name", "b64"}``."""
    return {"name": name, "b64": _b64(data)}


def _post(url: str, payload: object) -> dict:
    """POST JSON на локальный сервер; возвращает разобранный ответ."""
    body = json.dumps(payload).encode("utf-8")
    request = urllib.request.Request(
        url,
        data=body,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(request, timeout=120) as response:
        return json.loads(response.read().decode("utf-8"))


def _post_raw(url: str, body: bytes) -> urllib.error.HTTPError:
    """POST сырого тела; возвращает HTTPError (для проверки кодов 400/413)."""
    request = urllib.request.Request(
        url, data=body, headers={"Content-Type": "application/json"}, method="POST"
    )
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        urllib.request.urlopen(request, timeout=120)
    return excinfo.value


@pytest.fixture(scope="module")
def gui_url():
    """Базовый адрес поднятого в потоке сервера (127.0.0.1, случайный порт)."""
    server = gui.create_server(port=0)
    thread = threading.Thread(
        target=server.serve_forever, kwargs={"poll_interval": 0.1}, daemon=True
    )
    thread.start()
    try:
        yield f"http://{gui.GUI_HOST}:{server.server_address[1]}"
    finally:
        server.shutdown()
        server.server_close()
        thread.join(timeout=10)


# --- страница и сервер -------------------------------------------------------


def test_page_html_has_controls_and_version():
    page = gui.PAGE_HTML
    assert __version__ in page
    assert "{{VERSION}}" not in page
    for marker in (
        'type="file"',
        "Рассчитать",
        "Скачать Excel",
        "Выход",
        "/api/inspect",
        "/api/calculate",
        "/api/excel",
        "/api/quit",
        "127.0.0.1",
        # подсказки: калькуляция — .den или .txt, прайс — Excel/CSV/TXT/TSV/PDF
        "Шаг 2. Калькуляция (.den или .txt)",
        'accept=".xlsx,.xls,.csv,.txt,.tsv,.pdf"',
    ):
        assert marker in page
    assert "http://" not in page
    assert "https://" not in page  # внешних ресурсов нет


def test_create_server_binds_loopback_and_random_port():
    server = gui.create_server(port=0)
    try:
        host, port = server.server_address
        assert host == "127.0.0.1"
        assert isinstance(port, int) and port > 0
    finally:
        server.server_close()


def test_create_server_rejects_bad_port():
    with pytest.raises(ValueError):
        gui.create_server(port=-1)


def test_index_serves_html_page(gui_url):
    with urllib.request.urlopen(gui_url + "/", timeout=30) as response:
        assert response.status == 200
        assert response.headers["Content-Type"].startswith("text/html")
        body = response.read().decode("utf-8")
    assert "Denar" in body
    assert "Рассчитать" in body


def test_health_endpoint(gui_url):
    with urllib.request.urlopen(gui_url + "/api/health", timeout=30) as response:
        data = json.loads(response.read().decode("utf-8"))
    assert data == {"ok": True, "app": "denar", "version": __version__}


def test_unknown_page_returns_404(gui_url):
    with pytest.raises(urllib.error.HTTPError) as excinfo:
        urllib.request.urlopen(gui_url + "/no-such-page", timeout=30)
    assert excinfo.value.code == 404
    data = json.loads(excinfo.value.read().decode("utf-8"))
    assert data["ok"] is False


# --- /api/inspect: блюда и источники .den ------------------------------------


def test_inspect_den_function_lists_dishes_and_sources():
    data = gui.inspect_den(MINI_DEN)
    assert data["dishes"] == ["dish"]
    assert data["sources"] == ["market"]
    assert "muka_v_s" in data["items"]


def test_inspect_endpoint_borscht(gui_url):
    text = BORSCHT.read_text(encoding="utf-8")
    data = _post(
        gui_url + "/api/inspect", {"den": _upload("borscht.den", text)}
    )
    assert data["ok"] is True
    assert data["dishes"] == ["borscht"]
    assert data["sources"] == ["market", "market2"]


def test_inspect_endpoint_syntax_error_has_line(gui_url):
    bad = 'source s "Тест"\nprice flour 45,90 per kg from nowhere\n'
    data = _post(
        gui_url + "/api/inspect", {"den": _upload("bad.den", bad)}
    )
    assert data["ok"] is False
    assert "Строка 2" in data["error"]
    assert data["dishes"] == []


def test_inspect_endpoint_requires_den(gui_url):
    error = _post_raw(
        gui_url + "/api/inspect", json.dumps({"den": None}).encode("utf-8")
    )
    assert error.code == 400
    data = json.loads(error.read().decode("utf-8"))
    assert data["ok"] is False


# --- /api/calculate: расчёт без прайса ---------------------------------------


def test_calculate_borscht_default(gui_url):
    text = BORSCHT.read_text(encoding="utf-8")
    data = _post(
        gui_url + "/api/calculate", {"den": _upload("borscht.den", text)}
    )
    assert data["ok"] is True
    assert data["kind"] == "report"
    assert "112,88" in data["report"]
    assert "=== Себестоимость: borscht ===" in data["report"]
    assert data["dishes"] == ["borscht"]
    assert data["sources"] == ["market", "market2"]
    assert data["den_text_b64"] is None
    assert data["den_changed"] is False
    assert data["excel_name"] == "borscht.xlsx"
    assert data["excel_available"] is HAS_OPENPYXL
    assert data["warnings"] == []


def test_calculate_source_option(gui_url):
    text = BORSCHT.read_text(encoding="utf-8")
    data = _post(
        gui_url + "/api/calculate",
        {"den": _upload("borscht.den", text), "source": "market2"},
    )
    assert data["ok"] is True
    assert "Источник: market2" in data["report"]


def test_calculate_compare_two_sources(gui_url):
    text = BORSCHT.read_text(encoding="utf-8")
    data = _post(
        gui_url + "/api/calculate",
        {
            "den": _upload("borscht.den", text),
            "compare_a": "market",
            "compare_b": "market2",
        },
    )
    assert data["ok"] is True
    assert data["kind"] == "compare"
    assert "=== Сравнение: borscht ===" in data["report"]
    assert "113,18" in data["report"]
    assert data["excel_name"] == "borscht-diff.xlsx"


def test_calculate_compare_needs_both_sources(gui_url):
    text = BORSCHT.read_text(encoding="utf-8")
    data = _post(
        gui_url + "/api/calculate",
        {"den": _upload("borscht.den", text), "compare_a": "market"},
    )
    assert data["ok"] is False
    assert "оба" in data["error"]


def test_calculate_multiple_rules_need_dish(gui_url):
    data = _post(
        gui_url + "/api/calculate", {"den": _upload("two.den", TWO_DISHES_DEN)}
    )
    assert data["ok"] is False
    assert "несколько rule" in data["error"]
    assert set(data["dishes"]) == {"dish", "soup"}


def test_calculate_multiple_rules_with_dish(gui_url):
    data = _post(
        gui_url + "/api/calculate",
        {"den": _upload("two.den", TWO_DISHES_DEN), "dish": "soup"},
    )
    assert data["ok"] is True
    assert "=== Себестоимость: soup ===" in data["report"]
    assert "5,00" in data["report"]


def test_calculate_requires_some_input(gui_url):
    data = _post(gui_url + "/api/calculate", {})
    assert data["ok"] is False
    assert "выберите файл прайса" in data["error"]


def test_calculate_failed_check_is_fail_not_error(gui_url):
    data = _post(
        gui_url + "/api/calculate", {"den": _upload("fail.den", FAIL_CHECK_DEN)}
    )
    assert data["ok"] is True
    assert "[FAIL] dish <= 1,00" in data["report"]
    assert any("не пройдено проверок: 1" in warning for warning in data["warnings"])


def test_calculate_den_without_rule(gui_url):
    den = 'source s "Тест"\nprice flour 45,90 per kg from s\n'
    data = _post(gui_url + "/api/calculate", {"den": _upload("draft.den", den)})
    assert data["ok"] is False
    assert "нет ни одного блюда" in data["error"]


def test_calculate_den_with_bom(gui_url):
    data = _post(
        gui_url + "/api/calculate",
        {"den": _upload("bom.den", "\ufeff" + MINI_DEN)},
    )
    assert data["ok"] is True
    assert "2,50" in data["report"]


def test_calculate_den_not_utf8(gui_url):
    payload = {"den": {"name": "cp1251.den", "b64": _b64("source s «Тест»".encode("cp1251"))}}
    data = _post(gui_url + "/api/calculate", payload)
    assert data["ok"] is False
    assert "UTF-8" in data["error"]


def test_calculate_den_txt_renamed_borscht(gui_url):
    """.txt вместо .den: расширение не важно, калькуляция считается."""
    data = _post(
        gui_url + "/api/calculate",
        {"den": _upload("borscht.txt", BORSCHT.read_bytes())},
    )
    assert data["ok"] is True, data.get("error")
    assert data["kind"] == "report"
    assert "112,88" in data["report"]
    assert data["dishes"] == ["borscht"]
    assert data["sources"] == ["market", "market2"]


def test_calculate_den_any_name_without_extension(gui_url):
    data = _post(gui_url + "/api/calculate", {"den": _upload("калькуляция", MINI_DEN)})
    assert data["ok"] is True, data.get("error")
    assert "2,50" in data["report"]


def test_calculate_den_txt_garbage_has_line_number(gui_url):
    """Мусор в .txt — понятная ошибка парсера с номером строки, не падение."""
    text = 'source market "Рынок" date "2026-01-15"\nнепонятная строка\n'
    data = _post(gui_url + "/api/calculate", {"den": _upload("мусор.txt", text)})
    assert data["ok"] is False
    assert "Строка 2" in data["error"]


def test_inspect_den_txt_is_accepted(gui_url):
    data = _post(
        gui_url + "/api/inspect", {"den": _upload("calc.txt", MINI_DEN)}
    )
    assert data["ok"] is True, data.get("error")
    assert data["dishes"] == ["dish"]
    assert data["sources"] == ["market"]


def test_calculate_den_eval_error_keeps_lists(gui_url):
    den = MINI_DEN.replace(
        'source market "Рынок" date "2026-01-15"\n',
        'source market "Рынок" date "2026-01-15"\n'
        'source market2 "Новый" date "2026-02-01"\n'
        "price muka_v_s 60,00 per l from market2\n",
    )
    data = _post(
        gui_url + "/api/calculate",
        {"den": _upload("unit.den", den), "source": "market2"},
    )
    assert data["ok"] is False
    assert "muka_v_s" in data["error"]
    assert data["dishes"] == ["dish"]
    assert data["sources"] == ["market", "market2"]


# --- /api/calculate: импорт прайса -------------------------------------------


def test_calculate_price_only_creates_draft(gui_url):
    data = _post(
        gui_url + "/api/calculate",
        {
            "price": _upload("sample_price.xlsx", SAMPLE_XLSX.read_bytes()),
            "source_id": "market3",
            "skip_rows": 1,
        },
    )
    assert data["ok"] is True, data.get("error")
    assert data["kind"] == "import"
    assert data["report"] is None
    assert "черновик .den создан" in data["note"]
    assert "Создан черновик: sample_price.den" in data["import_summary"]
    assert "Добавлено price: 2" in data["import_summary"]
    assert data["den_name"] == "sample_price.den"
    assert data["den_changed"] is True
    assert data["source_id"] == "market3"
    assert data["sources"] == ["market3"]
    assert data["dishes"] == []
    text = base64.b64decode(data["den_text_b64"]).decode("utf-8")
    assert "source market3" in text
    assert "from market3" in text
    parse(text)  # черновик разбирается парсером


def test_calculate_price_merges_into_den(gui_url):
    data = _post(
        gui_url + "/api/calculate",
        {
            "den": _upload("dish.den", MINI_DEN),
            "price": _upload("sample_price.xlsx", SAMPLE_XLSX.read_bytes()),
            "skip_rows": 1,
        },
    )
    assert data["ok"] is True, data.get("error")
    assert data["kind"] == "report"
    assert data["source_id"] == "market"  # единственный источник .den
    assert data["den_changed"] is True
    assert data["den_name"] == "dish.den"
    assert "3,00" in data["report"]  # 60,00 × 0,050
    assert "Обновлено price: 1" in data["import_summary"]
    assert "muka_v_s: 50,00 per kg → 60,00 per kg" in data["import_summary"]
    assert "Добавлено price: 1" in data["import_summary"]
    assert any("новый item: sol" in warning for warning in data["warnings"])
    text = base64.b64decode(data["den_text_b64"]).decode("utf-8")
    assert "price muka_v_s 60,00 per kg from market" in text
    assert "price sol" in text
    parse(text)


def test_calculate_price_needs_source_id_with_many_sources(gui_url):
    data = _post(
        gui_url + "/api/calculate",
        {
            "den": _upload("borscht.den", BORSCHT.read_text(encoding="utf-8")),
            "price": _upload("sample_price.xlsx", SAMPLE_XLSX.read_bytes()),
            "skip_rows": 1,
        },
    )
    assert data["ok"] is False
    assert "укажите имя источника" in data["error"]
    assert "market, market2" in data["error"]


def test_calculate_price_bad_source_id(gui_url):
    data = _post(
        gui_url + "/api/calculate",
        {
            "price": _upload("sample_price.xlsx", SAMPLE_XLSX.read_bytes()),
            "source_id": "1bad",
            "skip_rows": 1,
        },
    )
    assert data["ok"] is False
    assert "недопустимое имя источника" in data["error"]


def test_calculate_price_unsupported_suffix(gui_url):
    data = _post(
        gui_url + "/api/calculate",
        {"price": _upload("price.docx", "PK\x03\x04"), "source_id": "m"},
    )
    assert data["ok"] is False
    assert "поддерживаются .xlsx, .csv, .txt, .tsv и .pdf" in data["error"]
    assert "price.docx" in data["error"]


def test_calculate_price_txt_semicolon(gui_url):
    """Прайс .txt с разделителем «;» читается как CSV."""
    price = "Наименование;Цена;Ед\nМука в/с;60,00;кг\nСоль;abc;кг\n"
    data = _post(
        gui_url + "/api/calculate",
        {"price": _upload("прайс.txt", price), "source_id": "market3", "skip_rows": 1},
    )
    assert data["ok"] is True, data.get("error")
    assert data["kind"] == "import"
    assert "Добавлено price: 1" in data["import_summary"]
    assert "Пропущено: 1" in data["import_summary"]
    assert data["den_name"] == "прайс.den"
    text = base64.b64decode(data["den_text_b64"]).decode("utf-8")
    assert "price muka_v_s 60,00 per kg from market3" in text
    parse(text)


def test_calculate_price_txt_tab_delimiter(gui_url):
    """Прайс .txt с табуляцией (скопирован из Excel) тоже читается."""
    price = "Наименование\tЦена\tЕд\nСахар\t80,00\tкг\n"
    data = _post(
        gui_url + "/api/calculate",
        {"price": _upload("price.txt", price), "source_id": "market3", "skip_rows": 1},
    )
    assert data["ok"] is True, data.get("error")
    assert "Добавлено price: 1" in data["import_summary"]
    text = base64.b64decode(data["den_text_b64"]).decode("utf-8")
    assert "price sakhar 80,00 per kg from market3" in text


def test_calculate_price_garbage_txt_is_clear_error(gui_url):
    """Файл .txt с мусором — понятная ошибка «не похож на таблицу», не падение."""
    data = _post(
        gui_url + "/api/calculate",
        {
            "price": _upload("мусор.txt", "просто текст без таблицы\nвторая строка\n"),
            "source_id": "market3",
        },
    )
    assert data["ok"] is False
    assert "не похож на таблицу" in data["error"]
    assert "мусор.txt" in data["error"]
    assert "трассировк" not in data["error"].lower()


def test_calculate_price_old_xls_explains_save_as_xlsx(gui_url):
    payload = {"price": {"name": "price.xls", "b64": _b64(b"\xd0\xcf\x11\xe0\xa1\xb1")}}
    data = _post(gui_url + "/api/calculate", {**payload, "source_id": "m"})
    assert data["ok"] is False
    assert ".xls" in data["error"] and ".xlsx" in data["error"]


def test_calculate_ocr_only_for_pdf(gui_url):
    data = _post(
        gui_url + "/api/calculate",
        {"price": _upload("price.csv", CSV_PRICE), "source_id": "m", "ocr": True},
    )
    assert data["ok"] is False
    assert "только к .pdf" in data["error"]


def test_calculate_csv_skipped_rows_warning(gui_url):
    data = _post(
        gui_url + "/api/calculate",
        {"price": _upload("price.csv", CSV_PRICE), "source_id": "market3", "skip_rows": 1},
    )
    assert data["ok"] is True, data.get("error")
    assert data["kind"] == "import"
    assert "Импортировано: 1 из 2" in data["import_summary"]
    assert "Пропущено: 1" in data["import_summary"]
    assert "строка 3" in data["import_summary"]
    assert any("пропущено строк: 1" in warning for warning in data["warnings"])


def test_calculate_pdf_price_creates_draft(gui_url):
    pytest.importorskip("pdfplumber")
    data = _post(
        gui_url + "/api/calculate",
        {
            "price": _upload("sample_price.pdf", SAMPLE_PDF.read_bytes()),
            "source_id": "market4",
            "skip_rows": 1,
        },
    )
    assert data["ok"] is True, data.get("error")
    assert data["kind"] == "import"
    text = base64.b64decode(data["den_text_b64"]).decode("utf-8")
    assert "source market4" in text


def test_calculate_pdf_scan_without_ocr_explains_ocr(gui_url):
    pytest.importorskip("pdfplumber")
    data = _post(
        gui_url + "/api/calculate",
        {
            "price": _upload("sample_scan.pdf", SAMPLE_SCAN.read_bytes()),
            "source_id": "market5",
            "skip_rows": 1,
        },
    )
    assert data["ok"] is False
    assert "OCR" in data["error"]


# --- вспомогательные функции модуля ------------------------------------------


def test_calculate_accepts_only_dict():
    data = gui.calculate("не запрос")  # type: ignore[arg-type]
    assert data["ok"] is False
    assert "некорректный запрос" in data["error"]


def test_decode_upload_sanitizes_and_validates():
    name, raw = gui._decode_upload(
        {"name": "../../evil.den", "b64": _b64("abc")}, "тест"
    )
    assert name == "evil.den"
    assert raw == b"abc"
    for bad in (
        {"name": "", "b64": _b64("abc")},
        {"name": "x.den", "b64": ""},
        {"name": "x.den", "b64": "abc"},
        {"name": "x.den", "b64": _b64("")},
        "строка вместо файла",
    ):
        with pytest.raises(gui.GuiError):
            gui._decode_upload(bad, "тест")


def test_parse_skip_rows_variants():
    assert gui._parse_skip_rows(None) == 0
    assert gui._parse_skip_rows("") == 0
    assert gui._parse_skip_rows("2") == 2
    assert gui._parse_skip_rows(3) == 3
    for bad in ("abc", -1, True):
        with pytest.raises(gui.GuiError):
            gui._parse_skip_rows(bad)


# --- /api/excel: выгрузка книги ----------------------------------------------


def _excel_response(url: str, payload: object):
    """POST /api/excel; возвращает (status, content-type, disposition, body)."""
    request = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(request, timeout=120) as response:
        return (
            response.status,
            response.headers["Content-Type"],
            response.headers["Content-Disposition"],
            response.read(),
        )


def test_excel_endpoint_returns_workbook(gui_url):
    openpyxl = pytest.importorskip("openpyxl")
    status, content_type, disposition, raw = _excel_response(
        gui_url + "/api/excel",
        {"den": _upload("borscht.den", BORSCHT.read_text(encoding="utf-8"))},
    )
    assert status == 200
    assert "spreadsheetml" in content_type
    assert "borscht.xlsx" in disposition
    assert raw[:2] == b"PK"
    workbook = openpyxl.load_workbook(io.BytesIO(raw))
    try:
        assert workbook.sheetnames == ["cost", "trace", "checks"]
    finally:
        workbook.close()


def test_excel_endpoint_compare_workbook(gui_url):
    openpyxl = pytest.importorskip("openpyxl")
    status, _content_type, disposition, raw = _excel_response(
        gui_url + "/api/excel",
        {
            "den": _upload("borscht.den", BORSCHT.read_text(encoding="utf-8")),
            "compare_a": "market",
            "compare_b": "market2",
        },
    )
    assert status == 200
    assert "borscht-diff.xlsx" in disposition
    workbook = openpyxl.load_workbook(io.BytesIO(raw))
    try:
        assert workbook.sheetnames == ["diff", "checks"]
    finally:
        workbook.close()


@pytest.mark.skipif(not HAS_OPENPYXL, reason="нужен openpyxl")
def test_excel_endpoint_error_is_json(gui_url):
    data = _post(
        gui_url + "/api/excel",
        {"price": _upload("price.csv", CSV_PRICE), "source_id": "market3", "skip_rows": 1},
    )
    assert data["ok"] is False
    assert "Excel-отчёт доступен только" in data["error"]


def test_excel_report_function_name_and_error():
    payload = {"price": _upload("price.csv", CSV_PRICE), "source_id": "m", "skip_rows": 1}
    with pytest.raises(gui.GuiError):
        gui.excel_report(payload)
    if not HAS_OPENPYXL:
        with pytest.raises(gui.GuiError):
            gui.excel_report({"den": _upload("b.den", MINI_DEN)})


# --- «Выход», лимиты и ошибки HTTP ------------------------------------------


def _short_server(**kwargs):
    """Сервер в отдельном потоке на 127.0.0.1:0 -> (server, thread, url)."""
    server = gui.create_server(port=0, **kwargs)
    thread = threading.Thread(
        target=server.serve_forever, kwargs={"poll_interval": 0.1}, daemon=True
    )
    thread.start()
    url = f"http://{gui.GUI_HOST}:{server.server_address[1]}"
    return server, thread, url


def test_quit_endpoint_stops_server():
    server, thread, url = _short_server()
    try:
        assert _post(url + "/api/quit", {}) == {"ok": True}
        thread.join(timeout=10)
        assert not thread.is_alive()
    finally:
        server.shutdown()
        server.server_close()
    with pytest.raises(urllib.error.URLError):
        urllib.request.urlopen(url + "/api/health", timeout=5)


def test_post_too_large_returns_413():
    server, thread, url = _short_server(max_body=64)
    try:
        body = json.dumps({"den": _upload("big.den", "x" * 500)}).encode("utf-8")
        # несколько раз подряд: ответ 413 должен доходить целиком. Сервер
        # дочитывает и отбрасывает тело запроса, иначе на Windows закрытие
        # сокета с непрочитанными данными (RST) может оборвать ответ.
        for _ in range(5):
            error = _post_raw(url + "/api/calculate", body)
            assert error.code == 413
            data = json.loads(error.read().decode("utf-8"))
            assert data["ok"] is False
            assert "слишком большой" in data["error"]
    finally:
        server.shutdown()
        server.server_close()
        thread.join(timeout=10)


def test_invalid_json_returns_400(gui_url):
    error = _post_raw(gui_url + "/api/calculate", b"not a json")
    assert error.code == 400
    data = json.loads(error.read().decode("utf-8"))
    assert data["ok"] is False


def test_unknown_post_path_returns_404(gui_url):
    error = _post_raw(gui_url + "/api/nope", b"{}")
    assert error.code == 404
    assert json.loads(error.read().decode("utf-8"))["ok"] is False


# --- serve(): запуск, адрес, остановка ---------------------------------------


def _wait_for_url(lines: list[str], timeout: float = 10.0) -> str:
    """Ждёт строку «Адрес: http://127.0.0.1:PORT/» и возвращает URL."""
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        for line in list(lines):
            if line.startswith("Адрес: "):
                return line.split(" ", 1)[1].strip()
        time.sleep(0.02)
    raise AssertionError(f"адрес не напечатан: {lines!r}")


def test_serve_prints_url_and_stops_by_quit():
    lines: list[str] = []
    codes: list[int] = []
    thread = threading.Thread(
        target=lambda: codes.append(
            gui.serve(open_browser=False, idle_timeout=None, out=lines.append)
        ),
        daemon=True,
    )
    thread.start()
    url = _wait_for_url(lines)
    assert url.startswith(f"http://{gui.GUI_HOST}:")
    assert any("окно расчёта в браузере" in line for line in lines)
    assert _post(url + "api/quit", {}) == {"ok": True}
    thread.join(timeout=10)
    assert not thread.is_alive()
    assert codes == [0]


def test_serve_stops_after_idle_timeout():
    lines: list[str] = []
    codes: list[int] = []
    thread = threading.Thread(
        target=lambda: codes.append(
            gui.serve(open_browser=False, idle_timeout=0.5, out=lines.append)
        ),
        daemon=True,
    )
    thread.start()
    thread.join(timeout=20)
    assert not thread.is_alive()
    assert codes == [0]
    assert any("закрываю окно Denar" in line for line in lines)


# --- CLI: denar gui ----------------------------------------------------------


def test_cli_gui_help(capsys):
    with pytest.raises(SystemExit) as excinfo:
        cli.main(["gui", "--help"])
    assert excinfo.value.code == 0
    out = capsys.readouterr().out
    assert "denar gui" in out
    assert "--no-browser" in out
    assert "--idle-timeout" in out
    assert "--self-test" in out


def test_cli_help_lists_gui(capsys):
    assert cli.main(["--help"]) == 0
    out = capsys.readouterr().out
    assert "denar gui" in out
    assert "denar import" in out


def test_cli_gui_self_test_dispatch(monkeypatch):
    monkeypatch.setattr(gui, "self_test", lambda: 5)
    assert cli.main(["gui", "--self-test"]) == 5


def test_self_test_ok(capsys):
    assert gui.self_test() == 0
    assert "gui self-test: ok" in capsys.readouterr().out
