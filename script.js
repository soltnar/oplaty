const state = {
  program: null,
  bank: null,
  lastDiffs: [],
  lastSummary: [],
  lastNearPairs: []
};

const els = {
  fileProgram: document.getElementById("fileProgram"),
  fileBank: document.getElementById("fileBank"),
  cfgProgram: document.getElementById("cfgProgram"),
  cfgBank: document.getElementById("cfgBank"),
  btnCompare: document.getElementById("btnCompare"),
  btnExportExcel: document.getElementById("btnExportExcel"),
  btnExportPdf: document.getElementById("btnExportPdf"),
  nearThreshold: document.getElementById("nearThreshold"),
  nearBlock: document.getElementById("nearBlock"),
  nearStats: document.getElementById("nearStats"),
  nearBody: document.querySelector("#nearTable tbody"),
  resultBlock: document.getElementById("resultBlock"),
  resultStats: document.getElementById("resultStats"),
  resultBody: document.querySelector("#resultTable tbody"),
  summaryBlock: document.getElementById("summaryBlock"),
  summaryBody: document.querySelector("#summaryTable tbody")
};

els.fileProgram.addEventListener("change", (e) => loadFile(e, "program"));
els.fileBank.addEventListener("change", (e) => loadFile(e, "bank"));
els.btnCompare.addEventListener("click", runComparison);
els.btnExportExcel.addEventListener("click", exportExcel);
els.btnExportPdf.addEventListener("click", exportPdf);

function normalize(s) {
  return String(s ?? "").trim();
}

function normalizeName(s) {
  return normalize(s).toLowerCase();
}

function parseAmount(v) {
  if (v === null || v === undefined || v === "") return NaN;
  if (typeof v === "number") return Number(v.toFixed(2));
  let s = String(v)
    .replace(/\u00A0/g, " ")
    .replace(/\s/g, "")
    .replace(/[^\d,.-]/g, "");

  if (!s) return NaN;

  const lastComma = s.lastIndexOf(",");
  const lastDot = s.lastIndexOf(".");

  if (lastComma >= 0 && lastDot >= 0) {
    // If both separators exist, the last one is decimal separator.
    if (lastComma > lastDot) {
      // 2.724,00 -> 2724.00
      s = s.replace(/\./g, "").replace(",", ".");
    } else {
      // 2,724.00 -> 2724.00
      s = s.replace(/,/g, "");
    }
  } else if (lastComma >= 0) {
    // Only comma exists: treat as decimal separator.
    s = s.replace(",", ".");
  } else if (lastDot >= 0) {
    // If only dot exists and there are exactly 3 digits after dot, dot is likely thousands separator.
    const m = s.match(/\.(\d{3})$/);
    if (m) {
      s = s.replace(/\./g, "");
    }
  }

  const num = parseFloat(s);
  return Number.isFinite(num) ? Number(num.toFixed(2)) : NaN;
}

function excelDateToISO(v) {
  if (v === null || v === undefined || v === "") return "";
  if (typeof v === "string") {
    const t = v.trim();
    if (!t) return "";
    if (/^\d{4}-\d{2}-\d{2}/.test(t)) return t.slice(0, 10);
    if (/^\d+(\.\d+)?$/.test(t)) {
      const num = Number(t);
      if (Number.isFinite(num) && num > 30000 && num < 80000) {
        const d = XLSX.SSF.parse_date_code(num);
        if (d) {
          const mm = String(d.m).padStart(2, "0");
          const dd = String(d.d).padStart(2, "0");
          return `${d.y}-${mm}-${dd}`;
        }
      }
    }
    return t;
  }
  if (typeof v === "number") {
    if (v > 30000 && v < 80000) {
      const d = XLSX.SSF.parse_date_code(v);
      if (d) {
        const mm = String(d.m).padStart(2, "0");
        const dd = String(d.d).padStart(2, "0");
        return `${d.y}-${mm}-${dd}`;
      }
    }
    return String(v);
  }
  return String(v);
}

function formatMoney(n) {
  if (!Number.isFinite(n)) return "";
  return n.toLocaleString("ru-RU", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function isSuccessful(statusValue) {
  const s = normalizeName(statusValue);
  if (!s) return true;
  return ["заверш", "успеш", "paid", "completed", "оплачен"].some((x) => s.includes(x));
}

function guessColumn(columns, patterns) {
  const map = columns.map((c) => ({ raw: c, n: normalizeName(c) }));
  for (const p of patterns) {
    const found = map.find((c) => c.n.includes(p));
    if (found) return found.raw;
  }
  return "";
}

function fileToArrayBuffer(file) {
  return new Promise((resolve, reject) => {
    const fr = new FileReader();
    fr.onload = () => resolve(fr.result);
    fr.onerror = reject;
    fr.readAsArrayBuffer(file);
  });
}

async function loadFile(event, side) {
  const file = event.target.files[0];
  if (!file) return;
  const buffer = await fileToArrayBuffer(file);
  const wb = XLSX.read(buffer, { type: "array", cellDates: false });

  const model = {
    fileName: file.name,
    workbook: wb,
    sheets: wb.SheetNames,
    selectedSheet: wb.SheetNames[0],
    columns: [],
    config: {
      colRestaurant: "",
      colAmount: "",
      colDate: "",
      colOrderId: "",
      colStatus: "",
      onlySuccess: true
    }
  };

  state[side] = model;
  refreshColumns(side);
  renderConfig(side);
  refreshCompareButton();
}

function getRowsFromSheet(model) {
  const ws = model.workbook.Sheets[model.selectedSheet];
  if (!ws) return [];
  return XLSX.utils.sheet_to_json(ws, { defval: "", raw: false });
}

function refreshColumns(side) {
  const m = state[side];
  if (!m) return;
  const rows = getRowsFromSheet(m);
  const first = rows[0] || {};
  m.columns = Object.keys(first);
  if (!m.columns.length && rows.length) {
    m.columns = Object.keys(rows.reduce((acc, row) => Object.assign(acc, row), {}));
  }

  if (!m.config.colRestaurant) {
    m.config.colRestaurant = guessColumn(m.columns, ["ресторан", "тп", "точка", "merchant", "мерчант", "терминал"]);
  }
  if (!m.config.colAmount) {
    m.config.colAmount = guessColumn(m.columns, ["сумма", "amount", "итог", "оплата"]);
  }
  if (!m.config.colDate) {
    m.config.colDate = guessColumn(m.columns, ["оплач", "дата оплаты", "date", "создан", "дата"]);
  }
  if (!m.config.colOrderId) {
    m.config.colOrderId = guessColumn(m.columns, ["номер заказа", "order", "заказ", "id"]);
  }
  if (!m.config.colStatus) {
    m.config.colStatus = guessColumn(m.columns, ["состояние", "статус", "status"]);
  }
}

function optionsHtml(columns, selected, required = false) {
  const emptyLabel = required ? "-- выбрать --" : "(не выбрано)";
  const empty = `<option value="">${emptyLabel}</option>`;
  const opts = columns
    .map((c) => `<option value="${escapeHtml(c)}" ${c === selected ? "selected" : ""}>${escapeHtml(c)}</option>`)
    .join("");
  return empty + opts;
}

function escapeHtml(v) {
  return String(v)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function renderConfig(side) {
  const m = state[side];
  const root = side === "program" ? els.cfgProgram : els.cfgBank;
  if (!m) {
    root.classList.add("hidden");
    root.innerHTML = "";
    return;
  }

  root.classList.remove("hidden");
  root.innerHTML = `
    <div class="full"><strong>Файл:</strong> ${escapeHtml(m.fileName)}</div>

    <div class="full">
      <label>Лист</label>
      <select data-side="${side}" data-field="selectedSheet">${m.sheets
        .map((s) => `<option value="${escapeHtml(s)}" ${s === m.selectedSheet ? "selected" : ""}>${escapeHtml(s)}</option>`)
        .join("")}</select>
    </div>

    <div>
      <label>Колонка ресторана</label>
      <select data-side="${side}" data-cfg="colRestaurant">${optionsHtml(m.columns, m.config.colRestaurant)}</select>
    </div>

    <div>
      <label>Колонка суммы *</label>
      <select data-side="${side}" data-cfg="colAmount">${optionsHtml(m.columns, m.config.colAmount, true)}</select>
    </div>

    <div>
      <label>Колонка даты</label>
      <select data-side="${side}" data-cfg="colDate">${optionsHtml(m.columns, m.config.colDate)}</select>
    </div>

    <div>
      <label>Колонка ID заказа</label>
      <select data-side="${side}" data-cfg="colOrderId">${optionsHtml(m.columns, m.config.colOrderId)}</select>
    </div>

    <div>
      <label>Колонка статуса</label>
      <select data-side="${side}" data-cfg="colStatus">${optionsHtml(m.columns, m.config.colStatus)}</select>
    </div>

    <div>
      <label>Учитывать только успешные оплаты</label>
      <select data-side="${side}" data-cfg="onlySuccess">
        <option value="true" ${m.config.onlySuccess ? "selected" : ""}>Да</option>
        <option value="false" ${!m.config.onlySuccess ? "selected" : ""}>Нет</option>
      </select>
    </div>
  `;

  root.querySelectorAll("select").forEach((el) => {
    el.addEventListener("change", onConfigChange);
  });
}

function onConfigChange(e) {
  const side = e.target.dataset.side;
  const field = e.target.dataset.field;
  const cfg = e.target.dataset.cfg;
  const m = state[side];
  if (!m) return;

  if (field === "selectedSheet") {
    m.selectedSheet = e.target.value;
    refreshColumns(side);
    renderConfig(side);
  }

  if (cfg) {
    if (cfg === "onlySuccess") {
      m.config[cfg] = e.target.value === "true";
    } else {
      m.config[cfg] = e.target.value;
    }
  }

  refreshCompareButton();
}

function refreshCompareButton() {
  const ready =
    state.program &&
    state.bank &&
    state.program.config.colAmount &&
    state.bank.config.colAmount;
  els.btnCompare.disabled = !ready;
}

function extractPayments(model, sourceName) {
  const rows = getRowsFromSheet(model);
  const cfg = model.config;
  const data = [];

  for (const row of rows) {
    if (cfg.colStatus && cfg.onlySuccess && !isSuccessful(row[cfg.colStatus])) {
      continue;
    }

    const amount = parseAmount(row[cfg.colAmount]);
    if (!Number.isFinite(amount)) continue;

    const restaurant = cfg.colRestaurant ? normalize(row[cfg.colRestaurant]) : "";
    const date = cfg.colDate ? excelDateToISO(row[cfg.colDate]) : "";
    const orderId = cfg.colOrderId ? normalize(row[cfg.colOrderId]) : "";

    data.push({
      source: sourceName,
      restaurant: restaurant || "(не указан)",
      amount,
      date,
      orderId,
      raw: row
    });
  }

  return data;
}

function analyzeAmountColumn(model) {
  const cfg = model.config;
  if (!cfg.colAmount) return { ok: false, message: "Не выбрана колонка суммы." };
  const rows = getRowsFromSheet(model);
  const nonEmpty = rows.map((r) => r[cfg.colAmount]).filter((v) => normalize(v) !== "");
  if (!nonEmpty.length) return { ok: false, message: "Колонка суммы пустая." };

  let parsed = 0;
  let withLetters = 0;
  for (const v of nonEmpty) {
    if (Number.isFinite(parseAmount(v))) parsed += 1;
    if (/[A-Za-zА-Яа-яЁё]/.test(String(v))) withLetters += 1;
  }

  const parsedRate = parsed / nonEmpty.length;
  const letterRate = withLetters / nonEmpty.length;

  if (parsedRate < 0.8) {
    return { ok: false, message: `Колонка "${cfg.colAmount}" содержит мало числовых значений (${Math.round(parsedRate * 100)}%).` };
  }
  if (letterRate > 0.2) {
    return { ok: false, message: `Колонка "${cfg.colAmount}" выглядит как текстовая (${Math.round(letterRate * 100)}% значений с буквами).` };
  }
  return { ok: true, message: "" };
}

function getRestaurantOverlapInfo(program, bank) {
  const pSet = new Set(program.map((x) => normalizeName(x.restaurant)).filter((x) => x && x !== "(не указан)"));
  const bSet = new Set(bank.map((x) => normalizeName(x.restaurant)).filter((x) => x && x !== "(не указан)"));
  let overlap = 0;
  for (const v of pSet) {
    if (bSet.has(v)) overlap += 1;
  }
  return { pCount: pSet.size, bCount: bSet.size, overlap };
}

function keyByComposite(p, withDate) {
  const datePart = withDate ? p.date : "";
  return `${normalizeName(p.restaurant)}|${p.amount.toFixed(2)}|${datePart}`;
}

function keyByCompositeFlexible(p, withRestaurant, withDate) {
  const restPart = withRestaurant ? normalizeName(p.restaurant) : "";
  const datePart = withDate ? p.date : "";
  return `${restPart}|${p.amount.toFixed(2)}|${datePart}`;
}

function summarizeByRestaurant(program, bank) {
  const map = new Map();

  function apply(arr, prefix) {
    for (const p of arr) {
      const k = p.restaurant || "(не указан)";
      if (!map.has(k)) {
        map.set(k, {
          restaurant: k,
          programCount: 0,
          programSum: 0,
          bankCount: 0,
          bankSum: 0,
          deltaCount: 0,
          deltaSum: 0
        });
      }
      const rec = map.get(k);
      if (prefix === "program") {
        rec.programCount += 1;
        rec.programSum += p.amount;
      } else {
        rec.bankCount += 1;
        rec.bankSum += p.amount;
      }
    }
  }

  apply(program, "program");
  apply(bank, "bank");

  const out = Array.from(map.values()).map((x) => {
    x.programSum = Number(x.programSum.toFixed(2));
    x.bankSum = Number(x.bankSum.toFixed(2));
    x.deltaCount = x.programCount - x.bankCount;
    x.deltaSum = Number((x.programSum - x.bankSum).toFixed(2));
    return x;
  });

  out.sort((a, b) => Math.abs(b.deltaSum) - Math.abs(a.deltaSum));
  return out;
}

function compareById(program, bank) {
  const diffs = [];
  const bankMap = new Map();

  for (const p of bank) {
    const id = normalizeName(p.orderId);
    if (!id) continue;
    if (!bankMap.has(id)) bankMap.set(id, []);
    bankMap.get(id).push(p);
  }

  const usedBank = new Set();

  for (const p of program) {
    const id = normalizeName(p.orderId);
    if (!id) {
      diffs.push({
        type: "Нет ID в программе",
        restaurant: p.restaurant,
        orderIdProgram: "",
        orderIdBank: "",
        amountProgram: p.amount,
        amountBank: "",
        dateProgram: p.date,
        dateBank: "",
        comment: "Строка в программе без ID заказа"
      });
      continue;
    }

    const candidates = bankMap.get(id) || [];
    if (!candidates.length) {
      diffs.push({
        type: "Есть в программе, нет в банке",
        restaurant: p.restaurant,
        orderIdProgram: p.orderId,
        orderIdBank: "",
        amountProgram: p.amount,
        amountBank: "",
        dateProgram: p.date,
        dateBank: "",
        comment: "Платеж отсутствует в банковском отчете"
      });
      continue;
    }

    const bankRecord = candidates.find((c) => !usedBank.has(c));
    if (!bankRecord) continue;
    usedBank.add(bankRecord);

    if (Math.abs(p.amount - bankRecord.amount) > 0.009) {
      diffs.push({
        type: "Разная сумма",
        restaurant: p.restaurant || bankRecord.restaurant,
        orderIdProgram: p.orderId,
        orderIdBank: bankRecord.orderId,
        amountProgram: p.amount,
        amountBank: bankRecord.amount,
        dateProgram: p.date,
        dateBank: bankRecord.date,
        comment: "ID совпал, но сумма отличается"
      });
    }
  }

  for (const b of bank) {
    if (!usedBank.has(b)) {
      diffs.push({
        type: "Есть в банке, нет в программе",
        restaurant: b.restaurant,
        orderIdProgram: "",
        orderIdBank: b.orderId,
        amountProgram: "",
        amountBank: b.amount,
        dateProgram: "",
        dateBank: b.date,
        comment: "Платеж найден только в банковском отчете"
      });
    }
  }

  return diffs;
}

function compareByComposite(program, bank, opts = {}) {
  const diffs = [];
  const useDate = Boolean(state.program.config.colDate && state.bank.config.colDate);
  const useRestaurant = Boolean(opts.useRestaurant);

  const bankMap = new Map();
  for (const b of bank) {
    const k = keyByCompositeFlexible(b, useRestaurant, useDate);
    if (!bankMap.has(k)) bankMap.set(k, []);
    bankMap.get(k).push(b);
  }

  for (const p of program) {
    const k = keyByCompositeFlexible(p, useRestaurant, useDate);
    const arr = bankMap.get(k);
    if (arr && arr.length) {
      arr.pop();
    } else {
      diffs.push({
        type: "Есть в программе, нет в банке",
        restaurant: p.restaurant,
        orderIdProgram: p.orderId,
        orderIdBank: "",
        amountProgram: p.amount,
        amountBank: "",
        dateProgram: p.date,
        dateBank: "",
        comment: useRestaurant && useDate
          ? "Совпадение по ресторану + сумме + дате не найдено"
          : useRestaurant
            ? "Совпадение по ресторану + сумме не найдено"
            : useDate
              ? "Совпадение по сумме + дате не найдено"
              : "Совпадение по сумме не найдено"
      });
    }
  }

  for (const arr of bankMap.values()) {
    for (const b of arr) {
      diffs.push({
        type: "Есть в банке, нет в программе",
        restaurant: b.restaurant,
        orderIdProgram: "",
        orderIdBank: b.orderId,
        amountProgram: "",
        amountBank: b.amount,
        dateProgram: "",
        dateBank: b.date,
        comment: useRestaurant && useDate
          ? "Совпадение по ресторану + сумме + дате не найдено"
          : useRestaurant
            ? "Совпадение по ресторану + сумме не найдено"
            : useDate
              ? "Совпадение по сумме + дате не найдено"
              : "Совпадение по сумме не найдено"
      });
    }
  }

  return diffs;
}

function summarizeTotals(program, bank) {
  const programCount = program.length;
  const bankCount = bank.length;
  const programSum = Number(program.reduce((acc, x) => acc + x.amount, 0).toFixed(2));
  const bankSum = Number(bank.reduce((acc, x) => acc + x.amount, 0).toFixed(2));
  return {
    programCount,
    bankCount,
    programSum,
    bankSum,
    deltaCount: programCount - bankCount,
    deltaSum: Number((programSum - bankSum).toFixed(2))
  };
}

function buildNearPairs(program, bank, threshold, opts = {}) {
  const useRestaurant = Boolean(opts.useRestaurant);
  const useDate = Boolean(opts.useDate);
  const pItems = program.map((x, idx) => ({ ...x, idx, used: false }));
  const bItems = bank.map((x, idx) => ({ ...x, idx, used: false }));

  // 1) remove exact amount matches first
  for (const p of pItems) {
    const exact = bItems.find((b) => !b.used && Math.abs(p.amount - b.amount) <= 0.009);
    if (exact) {
      p.used = true;
      exact.used = true;
    }
  }

  const pairs = [];
  for (const p of pItems) {
    if (p.used) continue;
    let best = null;
    let bestScore = [10, Number.POSITIVE_INFINITY];

    for (const b of bItems) {
      if (b.used) continue;
      if (useRestaurant && normalizeName(p.restaurant) !== normalizeName(b.restaurant)) continue;
      if (useDate && p.date && b.date && p.date !== b.date) continue;
      const delta = Math.abs(p.amount - b.amount);
      if (delta <= 0.009 || delta > threshold) continue;
      const sameDate = p.date && b.date && p.date === b.date ? 0 : 1;
      const score = [sameDate, delta];
      if (score[0] < bestScore[0] || (score[0] === bestScore[0] && score[1] < bestScore[1])) {
        bestScore = score;
        best = b;
      }
    }

    if (best) {
      p.used = true;
      best.used = true;
      pairs.push({
        orderId: best.orderId || "",
        restaurant: p.restaurant || best.restaurant || "",
        bankAmount: best.amount,
        programAmount: p.amount,
        diff: Number((p.amount - best.amount).toFixed(2)),
        bankDate: best.date,
        programDate: p.date,
        bankRestaurant: best.restaurant,
        programRestaurant: p.restaurant
      });
    }
  }

  pairs.sort((a, b) => Math.abs(b.diff) - Math.abs(a.diff));
  return pairs;
}

function nearKeyForProgram(row, useRestaurant, useDate) {
  const rest = useRestaurant ? normalizeName(row.programRestaurant || row.restaurant || "") : "";
  const dt = useDate ? normalize(row.programDate || row.dateProgram || "") : "";
  return `${rest}|${row.programAmount.toFixed(2)}|${dt}`;
}

function nearKeyForBank(row, useRestaurant, useDate) {
  const rest = useRestaurant ? normalizeName(row.bankRestaurant || row.restaurant || "") : "";
  const dt = useDate ? normalize(row.bankDate || row.dateBank || "") : "";
  return `${rest}|${row.bankAmount.toFixed(2)}|${dt}`;
}

function filterDiffsByNearPairs(diffs, nearPairs, useRestaurant, useDate) {
  const pCounter = new Map();
  const bCounter = new Map();

  for (const p of nearPairs) {
    const pk = nearKeyForProgram(p, useRestaurant, useDate);
    const bk = nearKeyForBank(p, useRestaurant, useDate);
    pCounter.set(pk, (pCounter.get(pk) || 0) + 1);
    bCounter.set(bk, (bCounter.get(bk) || 0) + 1);
  }

  const out = [];
  for (const d of diffs) {
    if (d.type === "Есть в программе, нет в банке" && Number.isFinite(d.amountProgram)) {
      const pk = `${useRestaurant ? normalizeName(d.restaurant || "") : ""}|${d.amountProgram.toFixed(2)}|${useDate ? normalize(d.dateProgram || "") : ""}`;
      const cnt = pCounter.get(pk) || 0;
      if (cnt > 0) {
        pCounter.set(pk, cnt - 1);
        continue;
      }
    }

    if (d.type === "Есть в банке, нет в программе" && Number.isFinite(d.amountBank)) {
      const bk = `${useRestaurant ? normalizeName(d.restaurant || "") : ""}|${d.amountBank.toFixed(2)}|${useDate ? normalize(d.dateBank || "") : ""}`;
      const cnt = bCounter.get(bk) || 0;
      if (cnt > 0) {
        bCounter.set(bk, cnt - 1);
        continue;
      }
    }

    out.push(d);
  }

  return out;
}

function runComparison() {
  const programAmountCheck = analyzeAmountColumn(state.program);
  const bankAmountCheck = analyzeAmountColumn(state.bank);
  if (!programAmountCheck.ok || !bankAmountCheck.ok) {
    const messages = [programAmountCheck.message, bankAmountCheck.message].filter(Boolean).join(" ");
    alert(`Проверьте выбор колонок. ${messages}`);
    return;
  }

  const program = extractPayments(state.program, "program");
  const bank = extractPayments(state.bank, "bank");
  const thresholdRaw = parseAmount(els.nearThreshold?.value ?? "1");
  const nearThreshold = Number.isFinite(thresholdRaw) && thresholdRaw >= 0 ? thresholdRaw : 1;

  const useIdMode = Boolean(state.program.config.colOrderId && state.bank.config.colOrderId);
  const hasRestaurantColumns = Boolean(state.program.config.colRestaurant && state.bank.config.colRestaurant);
  const useDate = Boolean(state.program.config.colDate && state.bank.config.colDate);
  const overlapInfo = hasRestaurantColumns ? getRestaurantOverlapInfo(program, bank) : { overlap: 0, pCount: 0, bCount: 0 };
  const useRestaurantForComparison = hasRestaurantColumns && overlapInfo.overlap > 0;
  const canSummarizeByRestaurant = useRestaurantForComparison;
  const nearPairs = buildNearPairs(program, bank, nearThreshold, {
    useRestaurant: useRestaurantForComparison,
    useDate
  });
  const rawDiffs = useIdMode
    ? compareById(program, bank)
    : compareByComposite(program, bank, { useRestaurant: useRestaurantForComparison });
  const diffs = useIdMode ? rawDiffs : filterDiffsByNearPairs(rawDiffs, nearPairs, useRestaurantForComparison, useDate);
  const summary = canSummarizeByRestaurant ? summarizeByRestaurant(program, bank) : [];
  const totals = summarizeTotals(program, bank);

  state.lastDiffs = diffs;
  state.lastSummary = summary;
  state.lastNearPairs = nearPairs;

  renderResults(diffs, useIdMode, totals, overlapInfo, hasRestaurantColumns, useRestaurantForComparison);
  renderSummary(summary, totals, canSummarizeByRestaurant);
  renderNearPairs(nearPairs, nearThreshold);

  els.btnExportExcel.disabled = false;
  els.btnExportPdf.disabled = false;
}

function renderNearPairs(rows, threshold) {
  els.nearBlock.classList.remove("hidden");
  els.nearBody.innerHTML = "";
  els.nearStats.innerHTML = `Найдено ${rows.length} пар близких сумм (разница > 0 и ≤ ${formatMoney(threshold)}).`;

  for (const r of rows) {
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td>${escapeHtml(r.orderId || "")}</td>
      <td>${escapeHtml(r.restaurant || "")}</td>
      <td>${formatMoney(r.bankAmount)}</td>
      <td>${formatMoney(r.programAmount)}</td>
      <td class="${Math.abs(r.diff) > 0.009 ? "bad" : ""}">${formatMoney(r.diff)}</td>
    `;
    els.nearBody.appendChild(tr);
  }
}

function renderResults(diffs, useIdMode, totals, overlapInfo, hasRestaurantColumns, useRestaurantForComparison) {
  els.resultBlock.classList.remove("hidden");
  els.resultBody.innerHTML = "";

  const badCount = diffs.length;
  const useDate = Boolean(state.program.config.colDate && state.bank.config.colDate);
  const useRestaurant = Boolean(useRestaurantForComparison);
  const modeLabel = useIdMode
    ? "по ID заказа"
    : useRestaurant && useDate
      ? "по ресторану + сумме + дате"
      : useRestaurant
        ? "по ресторану + сумме"
        : useDate
          ? "по сумме + дате"
          : "по сумме";
  let warning = "";
  if (hasRestaurantColumns && !useRestaurantForComparison) {
    warning = ` Колонки ресторана не сопоставимы (уникальных: программа ${overlapInfo.pCount}, банк ${overlapInfo.bCount}, пересечение ${overlapInfo.overlap}), поэтому ресторан исключен из ключа сравнения.`;
  }
  els.resultStats.innerHTML = `Сверено ${totals.programCount} строк (программа) и ${totals.bankCount} строк (банк), режим: <b>${modeLabel}</b>. Суммы: программа <b>${formatMoney(totals.programSum)}</b>, банк <b>${formatMoney(totals.bankSum)}</b>, дельта <span class="${Math.abs(totals.deltaSum) > 0.009 ? "bad" : ""}"><b>${formatMoney(totals.deltaSum)}</b></span>. Найдено <span class="bad">${badCount}</span> несоответствий.${warning}`;

  for (const d of diffs) {
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td>${escapeHtml(d.type)}</td>
      <td>${escapeHtml(d.restaurant || "")}</td>
      <td>${escapeHtml(d.orderIdProgram || "")}</td>
      <td>${escapeHtml(d.orderIdBank || "")}</td>
      <td>${Number.isFinite(d.amountProgram) ? formatMoney(d.amountProgram) : ""}</td>
      <td>${Number.isFinite(d.amountBank) ? formatMoney(d.amountBank) : ""}</td>
      <td>${escapeHtml(d.dateProgram || "")}</td>
      <td>${escapeHtml(d.dateBank || "")}</td>
      <td>${escapeHtml(d.comment || "")}</td>
    `;
    els.resultBody.appendChild(tr);
  }
}

function renderSummary(rows, totals, canSummarizeByRestaurant) {
  if (!canSummarizeByRestaurant) {
    els.summaryBlock.classList.add("hidden");
    els.summaryBody.innerHTML = "";
    return;
  }

  els.summaryBlock.classList.remove("hidden");
  els.summaryBody.innerHTML = "";

  for (const r of rows) {
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td>${escapeHtml(r.restaurant)}</td>
      <td>${r.programCount}</td>
      <td>${formatMoney(r.programSum)}</td>
      <td>${r.bankCount}</td>
      <td>${formatMoney(r.bankSum)}</td>
      <td class="${r.deltaCount !== 0 ? "bad" : ""}">${r.deltaCount}</td>
      <td class="${Math.abs(r.deltaSum) > 0.009 ? "bad" : ""}">${formatMoney(r.deltaSum)}</td>
    `;
    els.summaryBody.appendChild(tr);
  }
}

function exportExcel() {
  const wb = XLSX.utils.book_new();

  const diffRows = state.lastDiffs.map((d) => ({
    "Тип": d.type,
    "Ресторан": d.restaurant,
    "ID программа": d.orderIdProgram,
    "ID банк": d.orderIdBank,
    "Сумма программа": Number.isFinite(d.amountProgram) ? d.amountProgram : "",
    "Сумма банк": Number.isFinite(d.amountBank) ? d.amountBank : "",
    "Дата программа": d.dateProgram,
    "Дата банк": d.dateBank,
    "Комментарий": d.comment
  }));

  const summaryRows = state.lastSummary.map((r) => ({
    "Ресторан": r.restaurant,
    "Программа кол-во": r.programCount,
    "Программа сумма": r.programSum,
    "Банк кол-во": r.bankCount,
    "Банк сумма": r.bankSum,
    "Дельта кол-во": r.deltaCount,
    "Дельта сумма": r.deltaSum
  }));
  const nearRows = state.lastNearPairs.map((r) => ({
    "Номер заказа": r.orderId || "",
    "Ресторан": r.restaurant || "",
    "Сумма Банк": r.bankAmount,
    "Сумма Программа": r.programAmount,
    "Разница": r.diff
  }));

  const wsDiff = XLSX.utils.json_to_sheet(diffRows.length ? diffRows : [{ "Сообщение": "Несоответствий нет" }]);
  const wsSummary = XLSX.utils.json_to_sheet(summaryRows);
  const wsNear = XLSX.utils.json_to_sheet(nearRows.length ? nearRows : [{ "Сообщение": "Близких сумм нет" }]);

  XLSX.utils.book_append_sheet(wb, wsDiff, "Несовпадения");
  XLSX.utils.book_append_sheet(wb, wsSummary, "Сводка");
  XLSX.utils.book_append_sheet(wb, wsNear, "Близкие суммы");

  const now = new Date();
  const name = `Сверка_оплат_${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}.xlsx`;
  XLSX.writeFile(wb, name);
}

function exportPdf() {
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ orientation: "landscape", unit: "pt", format: "a4" });
  const title = "Сверка оплат: несоответствия";

  doc.setFontSize(12);
  doc.text(title, 40, 30);

  const diffHead = [["Тип", "Ресторан", "ID прог", "ID банк", "Сумма прог", "Сумма банк", "Коммент"]];
  const diffBody = state.lastDiffs.map((d) => [
    d.type,
    d.restaurant,
    d.orderIdProgram || "",
    d.orderIdBank || "",
    Number.isFinite(d.amountProgram) ? formatMoney(d.amountProgram) : "",
    Number.isFinite(d.amountBank) ? formatMoney(d.amountBank) : "",
    d.comment || ""
  ]);

  doc.autoTable({
    head: diffHead,
    body: diffBody.length ? diffBody : [["", "", "", "", "", "", "Несоответствий нет"]],
    startY: 40,
    styles: { fontSize: 8, cellPadding: 3 }
  });

  const startY = doc.lastAutoTable.finalY + 16;
  doc.text("Сводка по ресторанам", 40, startY);

  const sumHead = [["Ресторан", "Прог кол-во", "Прог сумма", "Банк кол-во", "Банк сумма", "Δ кол-во", "Δ сумма"]];
  const sumBody = state.lastSummary.map((r) => [
    r.restaurant,
    String(r.programCount),
    formatMoney(r.programSum),
    String(r.bankCount),
    formatMoney(r.bankSum),
    String(r.deltaCount),
    formatMoney(r.deltaSum)
  ]);

  doc.autoTable({
    head: sumHead,
    body: sumBody,
    startY: startY + 6,
    styles: { fontSize: 8, cellPadding: 3 }
  });

  const nearStart = doc.lastAutoTable.finalY + 16;
  doc.text("Близкие суммы", 40, nearStart);
  const nearHead = [["Номер заказа", "Ресторан", "Сумма Банк", "Сумма Программа", "Разница"]];
  const nearBody = state.lastNearPairs.map((r) => [
    r.orderId || "",
    r.restaurant || "",
    formatMoney(r.bankAmount),
    formatMoney(r.programAmount),
    formatMoney(r.diff)
  ]);
  doc.autoTable({
    head: nearHead,
    body: nearBody.length ? nearBody : [["", "", "Близких сумм нет"]],
    startY: nearStart + 6,
    styles: { fontSize: 8, cellPadding: 3 }
  });

  const now = new Date();
  const name = `Сверка_оплат_${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}.pdf`;
  doc.save(name);
}
