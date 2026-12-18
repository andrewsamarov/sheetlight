"""HTTP API: метаданные, строки, правки, экспорт (сервер поднимается в процессе)."""
from __future__ import annotations

import json
import threading
import time
import urllib.parse
import urllib.request
from http.server import ThreadingHTTPServer

import pytest

from app import server


@pytest.fixture
def api(sample_xlsx):
    server.open_document(str(sample_xlsx))
    for _ in range(200):            # ждём, пока фоновой разбор догонит предпросмотр
        if not server.STATE.get("loading"):
            break
        time.sleep(0.05)
    srv = ThreadingHTTPServer(("127.0.0.1", 0), server.Handler)
    thread = threading.Thread(target=srv.serve_forever, daemon=True)
    thread.start()
    base = f"http://127.0.0.1:{srv.server_address[1]}"
    try:
        yield base
    finally:
        srv.shutdown()
        srv.server_close()


def get_json(base, path, **params):
    url = f"{base}{path}"
    if params:
        url += "?" + urllib.parse.urlencode(params)
    with urllib.request.urlopen(url, timeout=10) as r:
        return json.loads(r.read().decode())


def post_json(base, path, payload):
    req = urllib.request.Request(
        f"{base}{path}",
        data=json.dumps(payload).encode(),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=20) as r:
        return json.loads(r.read().decode())


def test_meta(api):
    meta = get_json(api, "/api/meta")
    assert meta["sheets"][0]["rows"] == 5
    assert [c["name"] for c in meta["sheets"][0]["cols"]] == ["Товар", "Категория", "Цена", "Дата", "Бренд"]
    assert meta["dirty"] is False


def test_rows_and_sums(api):
    data = get_json(api, "/api/rows", sheet="Данные", offset=0, limit=2)
    assert data["total"] == 5
    assert len(data["rows"]) == 2
    assert data["rows"][0][0] == "Крем"
    assert data["sums"]["Цена"] == pytest.approx(4764.75)


def test_rows_filters_and_sort(api):
    f = json.dumps({"Бренд": {"op": "in", "v": ["Север"]}})
    data = get_json(api, "/api/rows", sheet="Данные", offset=0, limit=10, f=f)
    assert data["total"] == 3

    data = get_json(api, "/api/rows", sheet="Данные", offset=0, limit=10, sort="Цена", dir="desc")
    assert data["rows"][0][2] == 2190.25


def test_edit_invalidates_cache(api):
    # сначала читаем — значение попадает в кэш запроса
    assert get_json(api, "/api/rows", sheet="Данные", offset=0, limit=1)["rows"][0][0] == "Крем"
    res = post_json(api, "/api/edit", {"sheet": "Данные", "row": 0, "col": 0, "value": "Крем NEW"})
    assert res["value"] == "Крем NEW"
    assert res["dirty"] is True
    assert get_json(api, "/api/rows", sheet="Данные", offset=0, limit=1)["rows"][0][0] == "Крем NEW"


def test_undo_api(api):
    post_json(api, "/api/edit", {"sheet": "Данные", "row": 0, "col": 0, "value": "temp"})
    res = post_json(api, "/api/undo", {})
    assert res["changed"]["value"] == "Крем"
    assert res["dirty"] is False


def test_edit_batch(api):
    res = post_json(api, "/api/edit-batch", {
        "sheet": "Данные", "row": 1, "col": 2,
        "rows": [["1 000,5"], ["2 000,5"]],
    })
    assert res["applied"] == 2
    rows = get_json(api, "/api/rows", sheet="Данные", offset=1, limit=2)["rows"]
    assert rows[0][2] == pytest.approx(1000.5)
    assert rows[1][2] == pytest.approx(2000.5)


def test_distinct(api):
    data = get_json(api, "/api/distinct", sheet="Данные", col="Категория")
    assert data["total"] == 2


def test_export_csv(api):
    url = f"{api}/api/export?sheet=%D0%94%D0%B0%D0%BD%D0%BD%D1%8B%D0%B5&format=csv"
    with urllib.request.urlopen(url, timeout=10) as r:
        body = r.read().decode("utf-8-sig")
    assert body.splitlines()[0].startswith("Товар;Категория;Цена")
    assert "Крем" in body


def test_unopened_document_is_an_error(api):
    prev = server.STATE.get("doc")
    server.STATE["doc"] = None
    try:
        with pytest.raises(urllib.error.HTTPError) as exc:
            get_json(api, "/api/rows", sheet="Данные", offset=0, limit=1)
        assert exc.value.code == 500
    finally:
        server.STATE["doc"] = prev

def test_ask_lite_sum_with_filter(api):
    res = post_json(api, "/api/ask-lite", {
        "sheet": "Данные",
        "question": "сумма по столбцу Цена где Бренд = Север",
    })
    assert res["mode"] == "rules"
    assert res["value"] == pytest.approx(1234.5 + 2190.25)
    assert res["rows"] == 3
    assert res["filters"][0]["col"] == "Бренд"


def test_ask_lite_count(api):
    res = post_json(api, "/api/ask-lite", {"sheet": "Данные", "question": "сколько строк"})
    assert res["value"] == 5

def test_replace_changes_matching_cells(api):
    res = post_json(api, "/api/replace", {"sheet": "Данные", "find": "Крем", "replace": "Крем-тест"})
    assert res["changed"] >= 1
    data = get_json(api, "/api/rows", sheet="Данные", offset=0, limit=10)
    values = [str(v) for row in data["rows"] for v in row]
    assert any("Крем-тест" in v for v in values)
    # регистр учитывается, когда просят
    assert post_json(api, "/api/replace", {"sheet": "Данные", "find": "крем", "replace": "x", "case": True})["changed"] == 0


def test_replace_numbers_in_numeric_columns(api):
    res = post_json(api, "/api/replace", {"sheet": "Данные", "find": "1234,5", "replace": "999"})
    assert res["changed"] == 1 and res["skipped"] == 0
    data = get_json(api, "/api/rows", sheet="Данные", offset=0, limit=10)
    prices = [row[2] for row in data["rows"]]
    assert 999.0 in prices and 1234.5 not in prices


def test_replace_number_with_text_is_reported_not_silent(api):
    res = post_json(api, "/api/replace", {"sheet": "Данные", "find": "890", "replace": "дорого"})
    assert res["changed"] == 0 and res["skipped"] == 1


def test_rows_follow_sort_order(api):
    data = get_json(api, "/api/rows", sheet="Данные", offset=0, limit=5, sort="Цена", dir="desc")
    prices = [r[2] for r in data["rows"] if r[2] is not None]
    assert prices == sorted(prices, reverse=True)


def test_second_page_stays_sorted(api):
    first = get_json(api, "/api/rows", sheet="Данные", offset=0, limit=2, sort="Цена", dir="asc")
    rest = get_json(api, "/api/rows", sheet="Данные", offset=2, limit=2, sort="Цена", dir="asc")
    chain = [r[2] for r in first["rows"] + rest["rows"] if r[2] is not None]
    assert chain == sorted(chain)


def test_foreign_host_is_rejected(api):
    """DNS rebinding: страница с чужого домена не должна достучаться до таблицы."""
    import http.client

    host, port = api.replace("http://", "").split(":")
    conn = http.client.HTTPConnection(host, int(port), timeout=5)
    conn.putrequest("GET", "/api/meta", skip_host=True)
    conn.putheader("Host", "evil.example:8767")
    conn.endheaders()
    resp = conn.getresponse()
    assert resp.status == 403
    assert "Host" in json.loads(resp.read())["error"]

def test_rename_endpoint(api):
    post_json(api, "/api/rename", {"sheet": "Данные", "col": 1, "name": "Стоимость"})
    meta = get_json(api, "/api/meta")
    names = [c["name"] for c in meta["sheets"][0]["cols"]]
    assert "Стоимость" in names
    assert meta["dirty"] is True
    rows = get_json(api, "/api/rows", sheet="Данные", offset=0, limit=5)
    assert "Стоимость" in [h["name"] for h in rows["cols"]] if "cols" in rows else True


def test_contains_filter_on_text_column(api):
    res = get_json(api, "/api/rows", sheet="Данные", offset=0, limit=5,
                   f=json.dumps({"Бренд": {"op": "contains", "v": "север"}}))
    assert res["total"] == 3
    assert res["total"] >= 1