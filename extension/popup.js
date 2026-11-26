import {
  parseSingleHtmlTable,
  mergeCleanTables,
  toCsvWithBom,
  toSpreadsheetMlXls,
  toXlsxBytes,
  verifyLicenseUniversal,
} from "./cleaner.js";

let proActive = false;
let stagedHtmlList = [];
let scannedTables = [];

function getCleanOptions() {
  return {
    expandMerged: document.getElementById("optExpand").checked,
    stripCurrency: document.getElementById("optCurrency").checked,
    stripCommas: document.getElementById("optCommas").checked,
    stripFootnotes: document.getElementById("optFootnotes").checked,
  };
}

function setListMessage(container, text, color = "#94a3b8") {
  container.replaceChildren();
  const msgDiv = document.createElement("div");
  msgDiv.style.color = color;
  msgDiv.style.marginTop = "8px";
  msgDiv.textContent = String(text || "");
  container.appendChild(msgDiv);
}

function triggerDownload(bytesOrText, filename, mimeType) {
  const blob = new Blob([bytesOrText], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

async function loadState() {
  const stored = await chrome.storage.local.get(["opc1_token", "staged_tables_html"]);
  stagedHtmlList = Array.isArray(stored.staged_tables_html) ? stored.staged_tables_html : [];
  document.getElementById("stagedCount").textContent = String(stagedHtmlList.length);

  if (stored.opc1_token) {
    document.getElementById("licenseInput").value = stored.opc1_token;
    const res = await verifyLicenseUniversal(stored.opc1_token);
    if (res.valid) {
      proActive = true;
      const badge = document.getElementById("tierBadge");
      badge.textContent = res.payload?.p === "*" ? "全站通票版" : "Pro 终身版";
      badge.classList.add("pro");
      document.getElementById("licenseMsg").textContent = `✅ 已激活 (${res.payload.p})`;
    }
  }
}

function createActionButton(label, act, idx, extraClass = "") {
  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = extraClass ? `btn ${extraClass}` : "btn";
  btn.dataset.act = act;
  btn.dataset.idx = String(idx);
  btn.textContent = label;
  return btn;
}

async function scanCurrentTab() {
  const listEl = document.getElementById("tablesList");
  setListMessage(listEl, "正在本地扫描当前标签页...", "#94a3b8");

  try {
    const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
    if (!tab?.id || !tab.url || /^(chrome|edge|about):/i.test(tab.url)) {
      setListMessage(listEl, "请在包含网页表格的普通页面（或内网系统）点击插件图标。", "#fca5a5");
      return;
    }

    await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      files: ["content.js"],
    });

    const res = await chrome.tabs.sendMessage(tab.id, { type: "SCAN_TABLES" });
    scannedTables = res?.tables || [];

    if (scannedTables.length === 0) {
      setListMessage(listEl, "当前页面未检测到 <table> 表格。", "#94a3b8");
      return;
    }

    const opts = getCleanOptions();
    listEl.replaceChildren();

    scannedTables.forEach((item, idx) => {
      const parsed = parseSingleHtmlTable(item.outerHTML, opts);
      const card = document.createElement("div");
      card.className = "table-item";

      const titleDiv = document.createElement("div");
      titleDiv.style.fontWeight = "600";
      titleDiv.style.whiteSpace = "nowrap";
      titleDiv.style.overflow = "hidden";
      titleDiv.style.textOverflow = "ellipsis";
      // Safe textContent assignment prevents DOM XSS from untrusted webpage table captions/aria-labels/cells
      titleDiv.textContent = `#${idx + 1} ${String(item.title || `Table #${idx + 1}`)}`;

      const metaDiv = document.createElement("div");
      metaDiv.className = "table-meta";
      metaDiv.textContent = `${parsed.rowCount} 行 × ${parsed.colCount} 列 · 展开合并 ${parsed.stats.mergedCellsExpanded} 处 · 清洗金额 ${parsed.stats.currencyCellsCleaned + parsed.stats.commaCellsCleaned} 格`;

      const actionsDiv = document.createElement("div");
      actionsDiv.className = "actions";
      actionsDiv.append(
        createActionButton(".xlsx", "xlsx", idx, "btn-primary"),
        createActionButton(".xls", "xls", idx),
        createActionButton(".csv", "csv", idx),
        createActionButton("+ 暂存本页", "stage", idx, "btn-amber"),
      );

      card.append(titleDiv, metaDiv, actionsDiv);
      card.addEventListener("mouseenter", () => {
        chrome.tabs.sendMessage(tab.id, { type: "HIGHLIGHT_TABLE", index: item.index }).catch(() => {});
      });
      listEl.appendChild(card);
    });

    listEl.querySelectorAll("button[data-act]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const act = btn.getAttribute("data-act");
        const idx = Number(btn.getAttribute("data-idx"));
        const target = scannedTables[idx];
        if (!target) return;
        const parsed = parseSingleHtmlTable(target.outerHTML, getCleanOptions());
        const base = `table-${idx + 1}`;

        if (act === "xlsx") {
          triggerDownload(
            toXlsxBytes(parsed, { sheetName: base }),
            `${base}.xlsx`,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          );
        } else if (act === "xls") {
          triggerDownload(toSpreadsheetMlXls(parsed, { sheetName: base }), `${base}.xls`, "application/vnd.ms-excel");
        } else if (act === "csv") {
          triggerDownload(toCsvWithBom(parsed), `${base}.csv`, "text/csv;charset=utf-8");
        } else if (act === "stage") {
          if (!proActive) {
            const msgEl = document.getElementById("stageMsg");
            msgEl.className = "status err";
            msgEl.textContent = "🔒 跨页暂存与去重表头合并为 Pro 功能（¥19 单品 / ¥39 全站通票），请在下方激活。";
            document.getElementById("licenseInput")?.focus();
            return;
          }
          stagedHtmlList.push(target.outerHTML);
          await chrome.storage.local.set({ staged_tables_html: stagedHtmlList });
          document.getElementById("stagedCount").textContent = String(stagedHtmlList.length);
          document.getElementById("stageMsg").className = "status";
          document.getElementById("stageMsg").textContent = `已暂存第 ${stagedHtmlList.length} 页表格，可翻到下一页继续暂存！`;
        }
      });
    });
  } catch (err) {
    setListMessage(listEl, `扫描失败：${err?.message || "未知错误"}`, "#fca5a5");
  }
}

function exportMerged(format) {
  const msgEl = document.getElementById("stageMsg");
  if (!proActive) {
    msgEl.className = "status err";
    msgEl.textContent = "🔒 跨页去重合并为 Pro 功能，请在下方输入 OPC1. 激活码解锁（¥19 单品 / ¥39 全站通票）。";
    return;
  }
  if (stagedHtmlList.length === 0) {
    msgEl.className = "status err";
    msgEl.textContent = "暂存池为空，请先点击表格下方的「+ 暂存本页」。";
    return;
  }
  const opts = getCleanOptions();
  const parsedList = stagedHtmlList.map((h) => parseSingleHtmlTable(h, opts));
  const merged = mergeCleanTables(parsedList, { deduplicateHeaders: true });

  if (format === "xlsx") {
    triggerDownload(
      toXlsxBytes(merged, { sheetName: "MergedPages" }),
      `merged-${stagedHtmlList.length}pages.xlsx`,
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    );
  } else {
    triggerDownload(toCsvWithBom(merged), `merged-${stagedHtmlList.length}pages.csv`, "text/csv;charset=utf-8");
  }
  msgEl.className = "status";
  msgEl.textContent = `✅ 已合并 ${stagedHtmlList.length} 页（共 ${merged.rowCount} 行，自动剔除重复表头 ${merged.duplicateHeadersRemoved} 行）！`;
}

document.getElementById("scanBtn").addEventListener("click", scanCurrentTab);

document.getElementById("clearStagedBtn").addEventListener("click", async () => {
  stagedHtmlList = [];
  await chrome.storage.local.set({ staged_tables_html: [] });
  document.getElementById("stagedCount").textContent = "0";
  document.getElementById("stageMsg").textContent = "已清空跨页暂存池。";
});

document.getElementById("exportMergedXlsxBtn").addEventListener("click", () => exportMerged("xlsx"));
document.getElementById("exportMergedCsvBtn").addEventListener("click", () => exportMerged("csv"));

document.getElementById("verifyBtn").addEventListener("click", async () => {
  const token = document.getElementById("licenseInput").value.trim();
  const msgEl = document.getElementById("licenseMsg");
  const res = await verifyLicenseUniversal(token);
  if (res.valid) {
    proActive = true;
    await chrome.storage.local.set({ opc1_token: token });
    const badge = document.getElementById("tierBadge");
    badge.textContent = res.payload?.p === "*" ? "全站通票版" : "Pro 终身版";
    badge.classList.add("pro");
    msgEl.className = "status";
    msgEl.textContent = `✅ 验签成功！已永久解锁跨页去重合并 (${res.payload.p})`;
  } else {
    msgEl.className = "status err";
    msgEl.textContent = `❌ 激活码无效：${res.reason}`;
  }
});

document.getElementById("buyMailLink").addEventListener("click", (e) => {
  e.preventDefault();
  chrome.tabs.create({ url: "https://a3152557994-ship-it.github.io/edge-table-cleaner/#checkout" });
});

loadState().then(scanCurrentTab);
