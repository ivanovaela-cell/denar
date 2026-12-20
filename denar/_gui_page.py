"""HTML-страница окна расчёта Denar (для ``denar.gui``).

Один файл без внешних ресурсов: стили и скрипт встроены, шрифты системные.
``{{VERSION}}`` подставляется версией пакета в ``denar.gui.PAGE_HTML``.
Страница общается с локальным сервером только по адресу ``127.0.0.1``:
``/api/inspect`` (блюда и источники .den), ``/api/calculate`` (расчёт),
``/api/excel`` (книга .xlsx), ``/api/quit`` (остановить сервер).
"""

from __future__ import annotations

__all__ = ["PAGE_TEMPLATE"]

#: Шапка документа и стили страницы.
_PAGE_HEAD = r"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Denar — расчёт себестоимости</title>
<style>
  :root { --bg:#f4f6f8; --card:#ffffff; --line:#d9dee3; --accent:#1f6f43; --accent-dark:#175533; --err:#b3261e; --warn:#8a5a00; --muted:#5b6770; }
  * { box-sizing: border-box; }
  body { margin:0; font-family:"Segoe UI", Arial, sans-serif; background:var(--bg); color:#1c2328; }
  header { background:var(--accent); color:#fff; padding:14px 22px; }
  header h1 { margin:0; font-size:20px; font-weight:600; }
  header .sub { font-size:13px; opacity:.85; margin-top:2px; }
  main { max-width:980px; margin:18px auto 40px; padding:0 16px; }
  .card { background:var(--card); border:1px solid var(--line); border-radius:10px; padding:16px 18px; margin-bottom:14px; }
  .card h2 { margin:0 0 8px; font-size:16px; }
  .hint { font-size:13px; color:var(--muted); margin:4px 0 10px; }
  label.field { display:block; font-size:14px; margin:10px 0 4px; }
  input[type=file] { display:block; width:100%; padding:8px; border:1px dashed #9aa6ad; border-radius:8px; background:#fafbfc; }
  input[type=text], input[type=number], select { padding:7px 9px; border:1px solid var(--line); border-radius:6px; font-size:14px; background:#fff; width:100%; }
  .row { display:flex; gap:14px; flex-wrap:wrap; }
  .row > div { flex:1 1 220px; }
  .check { display:flex; align-items:center; gap:8px; margin-top:10px; font-size:14px; }
  button { font-size:15px; padding:10px 18px; border-radius:8px; border:1px solid var(--line); background:#fff; cursor:pointer; }
  button:hover { background:#f2f5f7; }
  button.primary { background:var(--accent); border-color:var(--accent); color:#fff; font-weight:600; }
  button.primary:hover { background:var(--accent-dark); }
  button:disabled { opacity:.5; cursor:default; }
  .actions { display:flex; gap:10px; flex-wrap:wrap; }
  .error { border:1px solid var(--err); background:#fdecea; color:#7a1c15; border-radius:8px; padding:12px 14px; white-space:pre-wrap; margin-bottom:12px; }
  .warn { border:1px solid #e0b357; background:#fff6df; color:var(--warn); border-radius:8px; padding:10px 12px; white-space:pre-wrap; margin-bottom:12px; }
  pre.report { background:#0f1720; color:#e8eef3; padding:14px; border-radius:8px; overflow:auto; font-size:13px; line-height:1.45; margin:0; }
  pre.summary { background:#f0f3f6; color:#1c2328; padding:12px; border-radius:8px; overflow:auto; font-size:13px; line-height:1.45; margin:0 0 10px; }
  .hidden { display:none !important; }
  #status { font-size:14px; color:var(--accent); margin-top:10px; min-height:20px; }
  #error-box:empty, #warn-box:empty { display:none; }
  footer { text-align:center; color:var(--muted); font-size:12px; margin:0 0 30px; }
</style>
</head>
"""

#: Разметка страницы: два шага выбора файлов, кнопки и область результата.
_PAGE_BODY = r"""<body>
<header>
  <h1>Denar — себестоимость блюд</h1>
  <div class="sub">версия {{VERSION}} · работает локально на вашем компьютере, интернет не нужен</div>
</header>
<main>
  <div id="error-box" class="error"></div>
  <div id="warn-box" class="warn"></div>

  <div class="card">
    <h2>Шаг 1. Прайс поставщика <span class="hint">(необязательно, если цены уже записаны в .den)</span></h2>
    <div class="hint">Excel (.xlsx), CSV, текст (.txt или .tsv — разделители ; , или табуляция) или PDF. Прайс с тем же именем источника, что в файле калькуляции, обновляет цены на месте.</div>
    <input id="price-file" type="file" accept=".xlsx,.xls,.csv,.txt,.tsv,.pdf">
    <div class="row">
      <div>
        <label class="field" for="source-id">Имя источника цен</label>
        <input id="source-id" type="text" placeholder="market" autocomplete="off">
      </div>
      <div>
        <label class="field" for="skip-rows">Пропустить строк шапки</label>
        <input id="skip-rows" type="number" min="0" step="1" value="1">
      </div>
    </div>
    <label class="check"><input id="ocr" type="checkbox"> PDF — скан (без текстового слоя): распознать OCR</label>
  </div>

  <div class="card">
    <h2>Шаг 2. Калькуляция (.den или .txt)</h2>
    <div class="hint">Выберите файл калькуляции — .den или обычный текст (.txt): список блюд и источников цен заполнится автоматически.</div>
    <input id="den-file" type="file">
    <div class="row">
      <div>
        <label class="field" for="dish">Блюдо</label>
        <select id="dish"><option value="">— по файлу (если блюдо одно) —</option></select>
      </div>
      <div>
        <label class="field" for="source">Источник цен</label>
        <select id="source"><option value="">— первая объявленная цена —</option></select>
      </div>
    </div>
    <label class="check"><input id="compare-mode" type="checkbox"> Сравнить два источника цен (старый → новый)</label>
    <div class="row hidden" id="compare-row">
      <div>
        <label class="field" for="compare-a">Старый источник (A)</label>
        <select id="compare-a"></select>
      </div>
      <div>
        <label class="field" for="compare-b">Новый источник (B)</label>
        <select id="compare-b"></select>
      </div>
    </div>
  </div>

  <div class="card">
    <div class="actions">
      <button id="calc-btn" class="primary" type="button">Рассчитать</button>
      <button id="excel-btn" type="button" disabled>Скачать Excel</button>
      <button id="den-btn" type="button" class="hidden">Скачать .den</button>
      <button id="quit-btn" type="button" title="Остановить Denar и закрыть окно">Выход</button>
    </div>
    <div id="status"></div>
  </div>

  <div class="card hidden" id="result-card">
    <h2>Результат</h2>
    <div id="note-box" class="hint"></div>
    <pre id="import-summary" class="summary hidden"></pre>
    <pre id="report" class="report hidden"></pre>
  </div>
</main>
<footer>Denar {{VERSION}} · локальный интерфейс на 127.0.0.1 · файлы не покидают ваш компьютер</footer>
"""

#: Скрипт страницы: помощники, выбор .den, «Рассчитать», Excel, .den, «Выход».
_PAGE_SCRIPT_A = r"""<script>
(function () {
  "use strict";
  function $(id) { return document.getElementById(id); }
  var state = { lastPayload: null, denB64: null, denName: null, denOutB64: null, denOutName: null, excelName: null };

  function showError(message) { $("error-box").textContent = message || ""; }
  function showWarnings(list) {
    $("warn-box").textContent = (list && list.length) ? list.join("\n") : "";
  }
  function setStatus(text) { $("status").textContent = text || ""; }

  function readFileBase64(file) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onerror = function () { reject(new Error("не удалось прочитать файл " + file.name)); };
      reader.onload = function () {
        var text = String(reader.result || "");
        var comma = text.indexOf(",");
        resolve(comma >= 0 ? text.slice(comma + 1) : "");
      };
      reader.readAsDataURL(file);
    });
  }

  function postJson(url, payload) {
    return fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload)
    }).then(function (response) {
      return response.text().then(function (text) {
        var data;
        try { data = JSON.parse(text); }
        catch (err) { throw new Error("сервер вернул не JSON (код " + response.status + ")"); }
        if (!response.ok) {
          data.ok = false;
          data.error = data.error || ("код " + response.status);
        }
        return data;
      });
    });
  }

  function fillSelect(select, values, placeholder) {
    var current = select.value;
    select.innerHTML = "";
    var option = document.createElement("option");
    option.value = "";
    option.textContent = placeholder;
    select.appendChild(option);
    values.forEach(function (value) {
      var item = document.createElement("option");
      item.value = value;
      item.textContent = value;
      select.appendChild(item);
    });
    if (values.indexOf(current) >= 0) { select.value = current; }
  }

  function applyLists(data) {
    if (data && data.dishes && data.dishes.length) {
      fillSelect($("dish"), data.dishes, data.dishes.length > 1 ? "— выберите блюдо —" : "— по файлу (если блюдо одно) —");
    }
    if (data && data.sources && data.sources.length) {
      fillSelect($("source"), data.sources, "— первая объявленная цена —");
      fillSelect($("compare-a"), data.sources, "— выберите источник —");
      fillSelect($("compare-b"), data.sources, "— выберите источник —");
    }
  }

  async function buildPayload() {
    var payload = {
      source_id: $("source-id").value.trim(),
      skip_rows: $("skip-rows").value === "" ? 0 : parseInt($("skip-rows").value, 10),
      ocr: $("ocr").checked,
      dish: $("dish").value,
      source: $("source").value,
      compare_a: $("compare-mode").checked ? $("compare-a").value : "",
      compare_b: $("compare-mode").checked ? $("compare-b").value : "",
      price: null,
      den: null
    };
    var priceFile = $("price-file").files[0];
    if (priceFile) {
      payload.price = { name: priceFile.name, b64: await readFileBase64(priceFile) };
    }
    var denFile = $("den-file").files[0];
    if (denFile) {
      var b64 = (state.denName === denFile.name && state.denB64) ? state.denB64 : await readFileBase64(denFile);
      state.denName = denFile.name;
      state.denB64 = b64;
      payload.den = { name: denFile.name, b64: b64 };
    }
    return payload;
  }

  $("den-file").addEventListener("change", function () {
    var file = $("den-file").files[0];
    state.denB64 = null;
    state.denName = null;
    showError("");
    if (!file) { return; }
    readFileBase64(file).then(function (b64) {
      state.denB64 = b64;
      state.denName = file.name;
      return postJson("/api/inspect", { den: { name: file.name, b64: b64 } });
    }).then(function (data) {
      if (!data) { return; }
      if (!data.ok) {
        showError("Не удалось прочитать " + file.name + ": " + (data.error || "ошибка"));
        setStatus("");
        return;
      }
      applyLists(data);
      setStatus("Файл " + file.name + ": блюд — " + data.dishes.length + ", источников — " + data.sources.length + ". Нажмите «Рассчитать».");
    }).catch(function (err) {
      showError("Ошибка: " + String(err.message || err));
    });
  });

  $("compare-mode").addEventListener("change", function () {
    var on = $("compare-mode").checked;
    $("compare-row").classList.toggle("hidden", !on);
    $("source").disabled = on;
  });

  $("calc-btn").addEventListener("click", async function () {
    showError("");
    showWarnings([]);
    setStatus("Считаю…");
    $("calc-btn").disabled = true;
    try {
      var payload = await buildPayload();
      state.lastPayload = payload;
      var data = await postJson("/api/calculate", payload);
      applyLists(data);
      if (!data.ok) {
        $("result-card").classList.add("hidden");
        $("excel-btn").disabled = true;
        showError(data.error || "не удалось выполнить расчёт");
        setStatus("");
        return;
      }
      showWarnings(data.warnings || []);
      $("result-card").classList.remove("hidden");
      $("note-box").textContent = data.note || "";
      var summaryBox = $("import-summary");
      if (data.import_summary) {
        summaryBox.textContent = data.import_summary;
        summaryBox.classList.remove("hidden");
      } else {
        summaryBox.textContent = "";
        summaryBox.classList.add("hidden");
      }
      var reportBox = $("report");
      if (data.report) {
        reportBox.textContent = data.report;
        reportBox.classList.remove("hidden");
      } else {
        reportBox.textContent = "";
        reportBox.classList.add("hidden");
      }
      state.excelName = data.excel_name || "denar-report.xlsx";
      $("excel-btn").disabled = !(data.excel_available && data.report);
      state.denOutB64 = data.den_text_b64 || null;
      state.denOutName = data.den_name || null;
      $("den-btn").classList.toggle("hidden", !state.denOutB64);
      if (data.report) {
        var kindText = data.kind === "compare" ? "сравнение источников" : "калькуляция";
        setStatus("Готово: " + kindText + (data.den_changed ? " (файл .den обновлён)" : "") + ".");
      } else {
        setStatus("Готово: прайс импортирован.");
      }
    } catch (err) {
      showError("Ошибка: " + String(err.message || err));
      setStatus("");
    } finally {
      $("calc-btn").disabled = false;
    }
  });

  function saveBlob(blob, name) {
    var url = URL.createObjectURL(blob);
    var link = document.createElement("a");
    link.href = url;
    link.download = name;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
  }

  $("excel-btn").addEventListener("click", function () {
    if (!state.lastPayload) { return; }
    $("excel-btn").disabled = true;
    setStatus("Готовлю Excel…");
    fetch("/api/excel", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(state.lastPayload)
    }).then(function (response) {
      var type = response.headers.get("Content-Type") || "";
      if (type.indexOf("application/json") >= 0) {
        return response.json().then(function (data) {
          showError(data.error || "Excel-отчёт недоступен");
          setStatus("");
        });
      }
      if (!response.ok) { throw new Error("сервер вернул код " + response.status); }
      return response.blob().then(function (blob) {
        saveBlob(blob, state.excelName || "denar-report.xlsx");
        setStatus("Excel сохранён: " + (state.excelName || "denar-report.xlsx"));
      });
    }).catch(function (err) {
      showError("Ошибка: " + String(err.message || err));
      setStatus("");
    }).finally(function () { $("excel-btn").disabled = false; });
  });

  $("den-btn").addEventListener("click", function () {
    if (!state.denOutB64) { return; }
    var binary = atob(state.denOutB64);
    var bytes = new Uint8Array(binary.length);
    for (var i = 0; i < binary.length; i += 1) { bytes[i] = binary.charCodeAt(i); }
    saveBlob(new Blob([bytes], { type: "text/plain;charset=utf-8" }), state.denOutName || "denar.den");
  });

  $("quit-btn").addEventListener("click", function () {
    setStatus("Закрываю Denar…");
    fetch("/api/quit", { method: "POST", headers: { "Content-Type": "application/json" }, body: "{}" })
      .catch(function () { return null; })
      .then(function () {
        document.body.innerHTML = '<header><h1>Denar закрыт</h1></header><main><div class="card"><h2>Окно можно закрыть</h2><div class="hint">Чтобы начать заново, снова запустите Denar.cmd.</div></div></main>';
      });
  });

  document.addEventListener("keydown", function (event) {
    if (event.key === "Enter" && (event.ctrlKey || event.metaKey)) { $("calc-btn").click(); }
  });
  setStatus("Выберите файл прайса и (или) файл калькуляции (.den или .txt) — затем «Рассчитать».");
})();
</script>
</body>
</html>
"""

#: Полный шаблон страницы; ``{{VERSION}}`` заменяется версией пакета.
PAGE_TEMPLATE = _PAGE_HEAD + _PAGE_BODY + _PAGE_SCRIPT_A
