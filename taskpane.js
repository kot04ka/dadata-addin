/* global Office, Excel */

const STORAGE_KEY = "dadata_api_token";
const DADATA_URL = "https://suggestions.dadata.ru/suggestions/api/4_1/rs/findById/party";

const STATUS_RU = {
  ACTIVE: "Действующая",
  LIQUIDATING: "Ликвидируется",
  LIQUIDATED: "Ликвидирована",
  BANKRUPT: "Процесс банкротства",
  REORGANIZING: "Реорганизация"
};

const STATUS_COLOR = {
  ACTIVE: "#C6EFCE",
  BANKRUPT: "#FFC7CE",
  LIQUIDATING: "#FFC7CE",
  LIQUIDATED: "#FFC7CE",
  REORGANIZING: "#FFEB9C"
};

Office.onReady((info) => {
  if (info.host !== Office.HostType.Excel) return;

  document.getElementById("btnGetData").addEventListener("click", () => run(false));
  document.getElementById("btnRefreshAll").addEventListener("click", () => {
    if (confirm(
      "Будут перезаписаны данные в колонках B:F во всех заполненных строках активного листа.\nПродолжить?"
    )) {
      run(true);
    }
  });
  document.getElementById("btnSettings").addEventListener("click", () => {
    const tok = getToken(true);
    setStatus(tok ? "API-ключ сохранён." : "API-ключ не задан.");
  });
});

function getToken(forceAsk) {
  let token = localStorage.getItem(STORAGE_KEY) || "";
  if (forceAsk || !token) {
    const resp = window.prompt(
      "Введите API-ключ (токен) DaData Suggestions API.\n" +
      "Ключ можно получить в личном кабинете на сайте dadata.ru (раздел «API-ключи»).",
      token
    );
    if (resp && resp.trim()) {
      token = resp.trim();
      localStorage.setItem(STORAGE_KEY, token);
    }
  }
  return token;
}

function setStatus(text) {
  document.getElementById("status").textContent = text;
}

function setButtonsEnabled(enabled) {
  document.getElementById("btnGetData").disabled = !enabled;
  document.getElementById("btnRefreshAll").disabled = !enabled;
  document.getElementById("btnSettings").disabled = !enabled;
}

function cleanInn(raw) {
  return String(raw).replace(/\D/g, "");
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function fetchOrg(inn, token) {
  let resp;
  try {
    resp = await fetch(DADATA_URL, {
      method: "POST",
      mode: "cors",
      headers: {
        "Content-Type": "application/json",
        "Accept": "application/json",
        "Authorization": "Token " + token
      },
      body: JSON.stringify({ query: inn, branch_type: "MAIN" })
    });
  } catch (e) {
    return { code: "ERROR", name: "Ошибка: " + e.message };
  }

  if (!resp.ok) {
    return { code: "ERROR", name: "Ошибка: HTTP " + resp.status };
  }

  const json = await resp.json();
  const suggestions = json.suggestions || [];
  if (suggestions.length === 0) {
    return { code: "NOTFOUND", name: "Не найдено" };
  }

  const data = suggestions[0].data || {};
  const name = (data.name && data.name.short_with_opf) || "";
  const statusCode = (data.state && data.state.status) || "";
  const statusRu = STATUS_RU[statusCode] || statusCode;

  let okved = "";
  if (Array.isArray(data.okveds)) {
    const main = data.okveds.find((o) => o && o.main === true);
    okved = main ? main.name || "" : "";
  } else {
    okved = data.okved || "";
  }

  const address = (data.address && data.address.value) || "";
  const timezone = (data.address && data.address.data && data.address.data.timezone) || "";

  return { code: "OK", name, statusCode, statusRu, okved, address, timezone };
}

async function run(forceOverwrite) {
  const token = getToken(false);
  if (!token) {
    setStatus("API-ключ не задан. Обработка отменена.");
    return;
  }

  setButtonsEnabled(false);
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const usedRange = sheet.getUsedRangeOrNullObject(true);
      usedRange.load(["rowIndex", "rowCount", "isNullObject"]);
      await context.sync();

      if (usedRange.isNullObject) {
        setStatus("На листе нет данных.");
        return;
      }

      const lastRowIndex0 = usedRange.rowIndex + usedRange.rowCount - 1; // 0-based
      if (lastRowIndex0 < 1) {
        setStatus("На листе нет ИНН в колонке A (начиная со строки 2).");
        return;
      }

      const rowCount = lastRowIndex0; // строки 2..lastRow -> rowCount строк
      const dataRange = sheet.getRangeByIndexes(1, 0, rowCount, 6); // A:F, со строки 2
      dataRange.load("values");
      await context.sync();

      const values = dataRange.values;

      let total = 0;
      for (const row of values) {
        if (String(row[0] == null ? "" : row[0]).trim() !== "") total++;
      }

      if (total === 0) {
        setStatus("Нет ИНН для обработки.");
        return;
      }

      let processed = 0, okCount = 0, notFoundCount = 0, errCount = 0, skipCount = 0;

      for (let i = 0; i < values.length; i++) {
        const row = values[i];
        const rawInn = row[0] == null ? "" : String(row[0]).trim();
        if (rawInn === "") continue;

        processed++;
        setStatus(`Обработано ${processed} из ${total}`);

        const existingName = row[1] == null ? "" : String(row[1]).trim();
        if (!forceOverwrite && existingName !== "") {
          skipCount++;
          continue;
        }

        const absRow = 1 + i; // 0-based индекс строки листа (строка 2 -> индекс 1)
        const inn = cleanInn(rawInn);

        if (inn.length !== 10 && inn.length !== 12) {
          sheet.getRangeByIndexes(absRow, 1, 1, 1).values = [["Ошибка: неверный формат ИНН"]];
          errCount++;
          await context.sync();
          continue;
        }

        const result = await fetchOrg(inn, token);

        if (result.code === "OK") {
          sheet.getRangeByIndexes(absRow, 1, 1, 5).values = [[
            result.name, result.statusRu, result.okved, result.address, result.timezone
          ]];
          const fill = sheet.getRangeByIndexes(absRow, 2, 1, 1).format.fill;
          if (STATUS_COLOR[result.statusCode]) {
            fill.color = STATUS_COLOR[result.statusCode];
          } else {
            fill.clear();
          }
          okCount++;
        } else if (result.code === "NOTFOUND") {
          sheet.getRangeByIndexes(absRow, 1, 1, 1).values = [["Не найдено"]];
          notFoundCount++;
        } else {
          sheet.getRangeByIndexes(absRow, 1, 1, 1).values = [[result.name]];
          errCount++;
        }

        await context.sync();
        await sleep(100); // ~100 мс между запросами, лимит DaData — 10 000 запросов/день
      }

      setStatus("");
      alert(
        "Обработка завершена.\n" +
        `Всего ИНН: ${total}\n` +
        `Успешно: ${okCount}\n` +
        `Не найдено: ${notFoundCount}\n` +
        `Ошибок: ${errCount}\n` +
        `Пропущено (уже заполнено): ${skipCount}`
      );
    });
  } catch (e) {
    setStatus("Непредвиденная ошибка: " + (e && e.message ? e.message : e));
  } finally {
    setButtonsEnabled(true);
  }
}
