import os

EXT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "nhi_cloud_lab_ext")

MANIFEST_JSON = r"""{
  "manifest_version": 3,
  "name": "健保雲端 2.0 肝腎檢驗置頂助手 (GOT/GPT/Cr/eGFR)",
  "version": "1.1.0",
  "description": "於健保雲端查詢系統自動擷取最新 GOT(AST)、GPT(ALT)、BUN、Creatinine、eGFR，並支援本機 Python 視窗雙向自動換卡同步。",
  "permissions": [
    "tabs"
  ],
  "host_permissions": [
    "*://medcloud2.nhi.gov.tw/*",
    "*://medcloud.nhi.gov.tw/*",
    "http://127.0.0.1:18765/*"
  ],
  "background": {
    "service_worker": "background.js"
  },
  "content_scripts": [
    {
      "matches": [
        "*://medcloud2.nhi.gov.tw/*",
        "*://medcloud.nhi.gov.tw/*"
      ],
      "js": ["page_hook.js"],
      "run_at": "document_start",
      "world": "MAIN",
      "all_frames": true
    },
    {
      "matches": [
        "*://medcloud2.nhi.gov.tw/*",
        "*://medcloud.nhi.gov.tw/*"
      ],
      "js": ["content.js"],
      "run_at": "document_idle"
    }
  ]
}
"""

BACKGROUND_JS = r"""// 背景 Service Worker：
// 1. 防止健保雲端 2.0 分頁在背景進入 Edge 睡眠模式 (autoDiscardable = false)
// 2. 負責 content.js 與本機 Python (127.0.0.1:18765) 之間的雙向資料與換卡指令傳遞

function keepMedcloudTabsAwake() {
  try {
    chrome.tabs.query({ url: ["*://medcloud2.nhi.gov.tw/*", "*://medcloud.nhi.gov.tw/*"] }, (tabs) => {
      if (chrome.runtime.lastError || !Array.isArray(tabs)) return;
      for (const t of tabs) {
        if (t && t.id && t.autoDiscardable !== false) {
          chrome.tabs.update(t.id, { autoDiscardable: false }).catch(() => {});
        }
      }
    });
  } catch (_) {}
}

chrome.runtime.onInstalled.addListener(keepMedcloudTabsAwake);
chrome.runtime.onStartup.addListener(keepMedcloudTabsAwake);
chrome.tabs.onUpdated.addListener((tabId, changeInfo, tab) => {
  if (tab && tab.url && /medcloud2?\.nhi\.gov\.tw/i.test(tab.url)) {
    chrome.tabs.update(tabId, { autoDiscardable: false }).catch(() => {});
  }
});

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (!msg) return false;

  if (sender && sender.tab && sender.tab.id) {
    chrome.tabs.update(sender.tab.id, { autoDiscardable: false }).catch(() => {});
  }

  if (msg.type === "SYNC_TO_PYTHON") {
    fetch("http://127.0.0.1:18765/lab_sync", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(msg.payload || {})
    })
      .then(r => r.json())
      .then(data => sendResponse({ ok: true, data }))
      .catch(() => sendResponse({ ok: false }));
    return true;
  }

  if (msg.type === "POLL_PYTHON_CMD") {
    fetch("http://127.0.0.1:18765/next_cmd", { method: "GET" })
      .then(r => r.json())
      .then(data => sendResponse({ ok: true, cmd: data && data.cmd ? data.cmd : null }))
      .catch(() => sendResponse({ ok: false, cmd: null }));
    return true;
  }

  return false;
});
"""

PAGE_HOOK_JS = r"""// 唯讀監聽健保雲端 API ＋ 取得同源 Bearer Token 支援背景靜默讀取檢驗明細 (IMUE0060)
(function () {
  if (window.__nhiLabHookInstalled) return;
  window.__nhiLabHookInstalled = true;

  let latestAuthHeader = "";
  let latestJwtMeta = { tokenKey: "", patId: "", patName: "" };
  let lastFetchedTokenKey = "";
  let bgFetchInFlight = false;

  function decodeJwtMeta(authHeader) {
    try {
      const m = String(authHeader || "").match(/^Bearer\s+([^.\s]+)\.([^.\s]+)\./i);
      if (!m) return null;
      let b64 = m[2].replace(/-/g, "+").replace(/_/g, "/");
      while (b64.length % 4) b64 += "=";
      const bin = atob(b64);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      const obj = JSON.parse(new TextDecoder("utf-8").decode(bytes));
      return {
        tokenKey: String(obj.jti || obj.AuditBatchNo || obj.iat || ""),
        patId: String(obj.UserID || ""),
        patName: String(obj.UserName || "")
      };
    } catch (_) {
      return null;
    }
  }

  function captureAuthHeader(val) {
    const s = String(val || "").trim();
    if (!/^Bearer\s+eyJ/i.test(s) || s === latestAuthHeader) return;
    latestAuthHeader = s;
    const meta = decodeJwtMeta(s);
    if (meta && meta.tokenKey) {
      const isNewToken = meta.tokenKey !== latestJwtMeta.tokenKey;
      latestJwtMeta = meta;
      if (isNewToken) {
        window.top.postMessage(
          {
            __nhi_lab_token__: true,
            tokenKey: meta.tokenKey,
            patId: meta.patId,
            patName: meta.patName
          },
          "*"
        );
      }
    }
  }

  function formatLocalCliDatetime() {
    const d = new Date();
    const pad = (n) => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
  }

  function emitJson(url, data) {
    try {
      if (!data || typeof data !== "object") return;
      const u = String(url || "");
      if (u.includes("imue0060s02/get-data")) {
        if (latestJwtMeta.tokenKey) lastFetchedTokenKey = latestJwtMeta.tokenKey;
        const arr = Array.isArray(data.robject) ? data.robject : [];
        console.log("[NHI-Lab-Hook] 背景取得 IMUE0060 筆數:", arr.length);
      }
      window.top.postMessage(
        {
          __nhi_lab_ext__: true,
          sourceUrl: u,
          payload: data,
          patId: latestJwtMeta.patId || "",
          patName: latestJwtMeta.patName || ""
        },
        "*"
      );
    } catch (_) {}
  }

  const origFetch = window.fetch;
  if (typeof origFetch === "function") {
    window.fetch = async function (...args) {
      try {
        const initHeaders = args[1] && args[1].headers;
        if (initHeaders) {
          if (typeof initHeaders.get === "function") {
            captureAuthHeader(initHeaders.get("authorization") || initHeaders.get("Authorization"));
          } else if (Array.isArray(initHeaders)) {
            for (const [k, v] of initHeaders) {
              if (/^authorization$/i.test(k)) captureAuthHeader(v);
            }
          } else if (typeof initHeaders === "object") {
            for (const k of Object.keys(initHeaders)) {
              if (/^authorization$/i.test(k)) captureAuthHeader(initHeaders[k]);
            }
          }
        }
      } catch (_) {}

      const resp = await origFetch.apply(this, args);
      try {
        const url = typeof args[0] === "string" ? args[0] : (args[0] && args[0].url) || "";
        const ct = (resp.headers && resp.headers.get("content-type")) || "";
        if (ct.includes("json") || url.includes("api") || url.includes("IMUE") || url.includes("imue")) {
          resp.clone().json().then(d => emitJson(url, d)).catch(() => {});
        }
      } catch (_) {}
      return resp;
    };
  }

  const origOpen = XMLHttpRequest.prototype.open;
  const origSetHeader = XMLHttpRequest.prototype.setRequestHeader;
  const origSend = XMLHttpRequest.prototype.send;

  XMLHttpRequest.prototype.open = function (method, url, ...rest) {
    this.__nhiUrl = url;
    return origOpen.call(this, method, url, ...rest);
  };
  XMLHttpRequest.prototype.setRequestHeader = function (header, value) {
    try {
      if (/^authorization$/i.test(String(header || ""))) {
        captureAuthHeader(value);
      }
    } catch (_) {}
    return origSetHeader.call(this, header, value);
  };
  XMLHttpRequest.prototype.send = function (...args) {
    this.addEventListener("load", function () {
      try {
        const txt = this.responseText;
        if (txt && (txt[0] === "{" || txt[0] === "[")) {
          emitJson(this.__nhiUrl, JSON.parse(txt));
        }
      } catch (_) {}
    });
    return origSend.apply(this, args);
  };

  // 接收 content.js 指令：背景直接發送一次 GET 取得完整檢驗明細（免切換分頁、免翻頁）
  window.addEventListener("message", async (ev) => {
    if (!ev.data || ev.data.__nhi_lab_cmd__ !== "FETCH_IMUE0060") return;
    if (window !== window.top) return;
    const force = !!ev.data.force;

    if (!latestAuthHeader) {
      window.top.postMessage({ __nhi_lab_bg_status__: "NO_TOKEN" }, "*");
      return;
    }
    if (bgFetchInFlight) return;
    if (!force && latestJwtMeta.tokenKey && latestJwtMeta.tokenKey === lastFetchedTokenKey) return;

    bgFetchInFlight = true;
    const targetKey = latestJwtMeta.tokenKey;
    try {
      const cliDt = encodeURIComponent(formatLocalCliDatetime());
      const apiUrl = `https://medcloud2.nhi.gov.tw/imu/api/imue0060/imue0060s02/get-data?cli_datetime=${cliDt}&insert_log=true`;
      const resp = await origFetch.call(window, apiUrl, {
        method: "GET",
        credentials: "same-origin",
        headers: {
          "Accept": "application/json, text/plain, */*",
          "Authorization": latestAuthHeader,
          "X-Requested-With": "XMLHttpRequest"
        }
      });
      if (!resp.ok) {
        window.top.postMessage({ __nhi_lab_bg_status__: "HTTP_ERR", status: resp.status }, "*");
        return;
      }
      const data = await resp.json();
      if (targetKey) lastFetchedTokenKey = targetKey;
      emitJson(apiUrl, data);
      window.top.postMessage(
        {
          __nhi_lab_bg_status__: "OK",
          count: Array.isArray(data && data.robject) ? data.robject.length : -1
        },
        "*"
      );
    } catch (err) {
      window.top.postMessage({ __nhi_lab_bg_status__: "ERR", message: String(err) }, "*");
    } finally {
      bgFetchInFlight = false;
    }
  });
})();
"""

CONTENT_JS = r"""// 健保雲端 2.0 置頂肝腎檢驗色條 ＋ 免切頁背景抓檢驗 ＋ 接收 Python 遙控換卡指令
(function () {
  if (window.__nhiLabContentLoaded) return;
  window.__nhiLabContentLoaded = true;

  const AUTO_PEEK_KEY = "nhi_lab_auto_peek_enabled";
  let autoPeekEnabled = true;
  try {
    autoPeekEnabled = localStorage.getItem(AUTO_PEEK_KEY) !== "0";
  } catch (_) {}

  let labsState = { got: null, gpt: null, bun: null, cr: null, egfr: null };
  let hasLabTabState = null;
  let pythonConnected = false;
  let lastPatSignature = "";
  let autoPeekDoneForPatient = false;
  let peekInProgress = false;
  let lastSyncHash = "";
  let scanTimer = null;

  let jwtPatId = "";
  let jwtPatName = "";
  let lastBgTokenKey = "";
  let bgTotalLabCount = null;
  let bgFetchTimer = null;
  let lastHandledCmdId = "";

  // =========================================================================
  // 1. 建立網頁最上方固定置頂色條
  // =========================================================================
  const bar = document.createElement("div");
  bar.id = "nhi-clinic-lab-topbar";
  bar.style.cssText = [
    "position:fixed",
    "top:0",
    "left:0",
    "right:0",
    "height:44px",
    "background:#17202A",
    "color:#F8F9F9",
    "z-index:2147483645",
    "display:flex",
    "align-items:center",
    "justify-content:space-between",
    "padding:0 12px",
    "box-shadow:0 2px 8px rgba(0,0,0,0.35)",
    "font-family:'Microsoft JhengHei',sans-serif",
    "font-size:13px",
    "box-sizing:border-box"
  ].join(";");

  bar.innerHTML = `
    <div style="display:flex;align-items:center;gap:8px;white-space:nowrap;">
      <span style="font-weight:bold;font-size:14px;color:#85C1E9;">🧪 雲端肝腎快篩</span>
      <span id="nhi-py-dot" title="與本機 Python 視窗雙向連動狀態" style="font-size:11px;padding:2px 6px;border-radius:10px;background:#34495E;color:#BDC3C7;">⚪ 偵測本機連動</span>
    </div>
    <div id="nhi-lab-badges" style="display:flex;align-items:center;gap:8px;overflow-x:auto;padding:2px 4px;">
      <span style="color:#ABB2B9;">⏳ 等待讀取健保雲端檢驗資料...</span>
    </div>
    <div style="display:flex;align-items:center;gap:8px;white-space:nowrap;">
      <label style="display:flex;align-items:center;gap:4px;cursor:pointer;font-size:12px;color:#D5D8DC;" title="換卡後自動於背景向健保雲端取得最新肝腎檢驗數值">
        <input type="checkbox" id="nhi-auto-peek-chk" ${autoPeekEnabled ? "checked" : ""} style="cursor:pointer;">
        換卡自動抓檢驗
      </label>
      <button id="nhi-manual-peek-btn" style="background:#1F618D;color:#FFF;border:1px solid #2980B9;border-radius:4px;padding:3px 9px;cursor:pointer;font-size:12px;font-weight:bold;">
        🔍 抓檢驗值
      </button>
    </div>
  `;

  document.documentElement.appendChild(bar);
  if (document.body) {
    document.body.style.paddingTop = "46px";
  }

  document.getElementById("nhi-auto-peek-chk").addEventListener("change", (e) => {
    autoPeekEnabled = !!e.target.checked;
    try {
      localStorage.setItem(AUTO_PEEK_KEY, autoPeekEnabled ? "1" : "0");
    } catch (_) {}
  });

  document.getElementById("nhi-manual-peek-btn").addEventListener("click", () => {
    scheduleBackgroundLabFetch(true);
  });

  function scheduleBackgroundLabFetch(force = false) {
    if (bgFetchTimer) clearTimeout(bgFetchTimer);
    bgFetchTimer = setTimeout(() => {
      const labTab = findLabTabElement();
      if (!force && labTab && isTabDisabledOrGray(labTab)) {
        hasLabTabState = false;
        bgTotalLabCount = 0;
        autoPeekDoneForPatient = true;
        renderTopBarAndSync();
        return;
      }
      autoPeekDoneForPatient = true;
      window.top.postMessage({ __nhi_lab_cmd__: "FETCH_IMUE0060", force }, "*");
    }, force ? 50 : 650);
  }

  // =========================================================================
  // 2. 日期與檢驗數值解析工具
  // =========================================================================
  function parseDateInfo(raw) {
    const s = String(raw || "").trim();
    if (!s) return { sortKey: 0, display: "" };

    let m = s.match(/\b(20\d{2})[\/\-.](\d{1,2})[\/\-.](\d{1,2})\b/);
    if (m) {
      const y = parseInt(m[1], 10), mo = parseInt(m[2], 10), d = parseInt(m[3], 10);
      return { sortKey: y * 10000 + mo * 100 + d, display: `${y - 1911}/${String(mo).padStart(2, "0")}/${String(d).padStart(2, "0")}` };
    }
    m = s.match(/\b(1\d{2}|0?\d{2})[\/\-.](\d{1,2})[\/\-.](\d{1,2})\b/);
    if (m) {
      const ry = parseInt(m[1], 10), mo = parseInt(m[2], 10), d = parseInt(m[3], 10);
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
        return { sortKey: (ry + 1911) * 10000 + mo * 100 + d, display: `${ry}/${String(mo).padStart(2, "0")}/${String(d).padStart(2, "0")}` };
      }
    }
    m = s.match(/\b(20\d{2})(\d{2})(\d{2})\b/);
    if (m) {
      const y = parseInt(m[1], 10), mo = parseInt(m[2], 10), d = parseInt(m[3], 10);
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
        return { sortKey: y * 10000 + mo * 100 + d, display: `${y - 1911}/${m[2]}/${m[3]}` };
      }
    }
    m = s.match(/\b(1\d{2})(\d{2})(\d{2})\b/);
    if (m) {
      const ry = parseInt(m[1], 10), mo = parseInt(m[2], 10), d = parseInt(m[3], 10);
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
        return { sortKey: (ry + 1911) * 10000 + mo * 100 + d, display: `${ry}/${m[2]}/${m[3]}` };
      }
    }
    return { sortKey: 0, display: "" };
  }

  function classifyMarker(codeStr, nameStr) {
    const code = String(codeStr || "").trim().toUpperCase();
    const name = String(nameStr || "").trim();
    const combined = `${code} ${name}`;

    if (code === "09025C" || /\b(s[-_]?got|got|ast)\b/i.test(name) || /麩胺酸苯醋酸轉氨|天門冬胺酸轉氨/.test(name)) {
      return "got";
    }
    if (
      !/r-?gt|ggt|γ-?gt|麩胺醯轉移|09031C/i.test(combined) &&
      (code === "09026C" || /\b(s[-_]?gpt|gpt|alt)\b/i.test(name) || /麩胺酸丙酮酸轉氨|丙胺酸轉氨/.test(name))
    ) {
      return "gpt";
    }
    if (
      !/mutation|突變|exon|gene|基因|pcr|組織|切片/i.test(combined) &&
      (/\begfr\b|\bmdrd\b|ckd-epi|腎絲球過濾率/i.test(name))
    ) {
      return "egfr";
    }
    if (
      !/ratio|比值|bun\s*\/\s*cr|b\s*\/\s*c|urine|尿液|尿中|24小時尿|09003C/i.test(combined) &&
      (code === "09002C" || /\bbun\b|blood\s*urea\s*nitrogen|血中尿素氮|血清尿素氮/i.test(name))
    ) {
      return "bun";
    }
    if (
      !/ratio|比值|bun\s*\/\s*cr|urine|尿|u-?cre|uacr|upcr|\bacr\b|\bpcr\b|albumin|protein|ccr|clearance|廓清|cpk|creatine|肌酸磷化|09016C|09032C|12111/i.test(combined) &&
      (code === "09015C" || /\b(crea?|creatinine)\b/i.test(name) || /肌酸酐/.test(name))
    ) {
      return "cr";
    }
    return null;
  }

  function detectEgfrSource(metaText) {
    if (/ckd-epi|腎絲球過濾率\s*[\(（]新|健保署計算/i.test(String(metaText || ""))) {
      return { priority: 2, tag: "健保署" };
    }
    return { priority: 1, tag: "院所" };
  }

  function parseLabNumeric(marker, rawVal) {
    let s = String(rawVal || "").replace(/\s+/g, " ").trim();
    if (!s) return null;
    if (/^\d{2,4}[\/\-.]\d{1,2}[\/\-.]\d{1,2}$/.test(s) || /^\d{6,10}$/.test(s)) return null;
    if (/reactive|coi|index|陰性|陽性|\(-\)|\(\+\)/i.test(s)) return null;

    const m = s.match(
      /^([<>≦≧]=?)?\s*(\d+(?:\.\d+)?)\s*([HL↑↓*]+)?(?:\s*(?:mg\/dl|g\/dl|ug\/dl|mmol\/l|umol\/l|μmol\/l|meq\/l|u\/l|iu\/l|ku\/l|ml\/min(?:\/[0-9.a-z^²]*)?|%|-))?\s*([HL↑↓*]+)?$/i
    );
    if (!m) return null;

    const prefix = m[1] || "";
    let num = parseFloat(m[2]);
    const flag = ((m[3] || "") + (m[4] || "")).toUpperCase();
    if (isNaN(num)) return null;

    if ((marker === "got" || marker === "gpt") && (num <= 0 || num > 15000)) return null;
    if (marker === "bun" && (num < 0.5 || num > 300)) return null;
    if (marker === "cr" && (num < 0.05 || num > 40)) return null;
    if (marker === "egfr" && (num < 1 || num > 300)) return null;

    if (marker === "egfr" && (prefix.includes(">") || prefix.includes("≧")) && num >= 60) {
      num = Math.max(num, 60.1);
    }
    const cleanVal = `${prefix}${m[2]}${flag ? " " + flag : ""}`.trim();
    return { value: cleanVal, num, flag };
  }

  function recordCandidate(marker, parsedVal, unit, dateRaw, hosp, refRange, sourcePriority = 1, sourceTag = "") {
    if (!marker || !parsedVal) return false;
    const dt = parseDateInfo(dateRaw);
    const cur = labsState[marker];

    if (cur && marker === "egfr" && dt.sortKey > 0 && dt.sortKey === cur.sortKey) {
      const curPrio = cur.priority || 1;
      if (sourcePriority > curPrio) {
        labsState[marker] = {
          value: parsedVal.value,
          num: parsedVal.num,
          flag: parsedVal.flag,
          unit: String(unit || "").trim(),
          date: dt.display || String(dateRaw || "").trim(),
          sortKey: dt.sortKey,
          hosp: String(hosp || "").trim(),
          ref: String(refRange || "").trim(),
          priority: sourcePriority,
          sourceTag: sourceTag,
          altNote: cur.value !== parsedVal.value ? `同日${cur.sourceTag || "院所"}:${cur.value}` : (cur.altNote || "")
        };
        return true;
      } else if (sourcePriority < curPrio) {
        if (!cur.altNote && cur.value !== parsedVal.value) {
          cur.altNote = `同日${sourceTag || "院所"}:${parsedVal.value}`;
          return true;
        }
        return false;
      }
    }

    if (!cur || dt.sortKey > cur.sortKey || (dt.sortKey === cur.sortKey && sourcePriority >= (cur.priority || 1))) {
      labsState[marker] = {
        value: parsedVal.value,
        num: parsedVal.num,
        flag: parsedVal.flag,
        unit: String(unit || "").trim(),
        date: dt.display || String(dateRaw || "").trim(),
        sortKey: dt.sortKey,
        hosp: String(hosp || "").trim(),
        ref: String(refRange || "").trim(),
        priority: sourcePriority,
        sourceTag: sourceTag,
        altNote: ""
      };
      return true;
    }
    return false;
  }

  // =========================================================================
  // 3. 解析來源 A：API JSON 結構遞迴掃描（含背景 IMUE0060 完整 robject）
  // =========================================================================
  function scanJsonNode(node) {
    let updated = false;
    if (!node || typeof node !== "object") return false;

    if (Array.isArray(node)) {
      for (const item of node) {
        if (scanJsonNode(item)) updated = true;
      }
      return updated;
    }

    const keys = Object.keys(node);
    const getByPattern = (re) => {
      for (const k of keys) {
        if (re.test(k) && node[k] != null && typeof node[k] !== "object") return String(node[k]);
      }
      return "";
    };

    const code = getByPattern(/order_?code|nhi_?code|sOrder|cure_?item|inspect_?code/i);
    const subName = getByPattern(/assay_?item|item_?name|inspect_?name|sub_?name/i);
    const orderName = getByPattern(/order_?name|cure_?name|chinese_?name|abbr_?name/i);
    const valRaw = getByPattern(/assay_?val|result_?val|inspect_?result|inspect_?val|report_?val|test_?val|^result$|^value$/i);

    if ((code || subName || orderName) && valRaw) {
      let marker = classifyMarker(code, subName);
      if (!marker && (subName || orderName)) {
        marker = classifyMarker(code, `${subName} ${orderName}`);
      }
      if (marker) {
        const parsed = parseLabNumeric(marker, valRaw);
        const unit = getByPattern(/unit/i);
        const dt = getByPattern(/real_?inspect|inspect_?date|collect_?date|assay_?date|report_?date|func_?date|r_?date/i);
        const hosp = getByPattern(/hosp_?name|hosp_?abbr|^hosp$/i);
        const ref = getByPattern(/consult_?val|ref_?val|normal_?val/i);
        const method = getByPattern(/method|source|calc/i);
        const egfrSrc = marker === "egfr" ? detectEgfrSource(`${subName} ${orderName} ${method}`) : { priority: 1, tag: "" };
        if (recordCandidate(marker, parsed, unit, dt, hosp, ref, egfrSrc.priority, egfrSrc.tag)) updated = true;
      }
    }

    for (const k of keys) {
      const v = node[k];
      if (v && typeof v === "object") {
        if (scanJsonNode(v)) updated = true;
      }
    }
    return updated;
  }

  window.addEventListener("message", (ev) => {
    if (!ev.data) return;

    if (ev.data.__nhi_lab_token__) {
      const tk = String(ev.data.tokenKey || "");
      jwtPatId = String(ev.data.patId || "");
      jwtPatName = String(ev.data.patName || "");
      if (tk && tk !== lastBgTokenKey) {
        lastBgTokenKey = tk;
        labsState = { got: null, gpt: null, bun: null, cr: null, egfr: null };
        hasLabTabState = null;
        bgTotalLabCount = null;
        autoPeekDoneForPatient = false;
        lastSyncHash = "";
        if (autoPeekEnabled) {
          scheduleBackgroundLabFetch(false);
        }
      }
      return;
    }

    if (ev.data.__nhi_lab_bg_status__) {
      const st = ev.data.__nhi_lab_bg_status__;
      if (st === "OK") {
        bgTotalLabCount = typeof ev.data.count === "number" ? ev.data.count : null;
        hasLabTabState = bgTotalLabCount === 0 ? false : true;
        renderTopBarAndSync();
      } else if (st === "NO_TOKEN") {
        triggerLabTabPeek(true);
      }
      return;
    }

    if (ev.data.__nhi_lab_ext__) {
      if (ev.data.patId) jwtPatId = String(ev.data.patId);
      if (ev.data.patName) jwtPatName = String(ev.data.patName);
      const isImue60 = String(ev.data.sourceUrl || "").includes("imue0060s02/get-data");
      if (isImue60 && Array.isArray(ev.data.payload && ev.data.payload.robject)) {
        bgTotalLabCount = ev.data.payload.robject.length;
        hasLabTabState = bgTotalLabCount > 0;
      }
      const changed = scanJsonNode(ev.data.payload);
      if (changed || isImue60) {
        renderTopBarAndSync();
      }
    }
  });

  // =========================================================================
  // 4. 解析來源 B：畫面 HTML 表格掃描（相容 DataTables 分離式表頭）
  // =========================================================================
  function getAllAccessibleDocs() {
    const docs = [document];
    document.querySelectorAll("iframe").forEach((ifr) => {
      try {
        if (ifr.contentDocument) docs.push(ifr.contentDocument);
      } catch (_) {}
    });
    return docs;
  }

  function scanDomTables() {
    let updated = false;
    for (const doc of getAllAccessibleDocs()) {
      const tables = doc.querySelectorAll("table");
      tables.forEach((tbl) => {
        const thEls = Array.from(tbl.querySelectorAll("thead th, tr:first-child th"));
        let ths = thEls.map(th => (th.innerText || "").replace(/\s+/g, ""));

        if (ths.every(t => !t)) {
          const wrap = tbl.closest(".dataTables_scroll, .dataTables_wrapper, .el-table");
          if (wrap) {
            const extThs = Array.from(
              wrap.querySelectorAll(".dataTables_scrollHead thead th, .el-table__header-wrapper thead th")
            ).map(th => (th.innerText || "").replace(/\s+/g, ""));
            if (extThs.some(Boolean)) ths = extThs;
          }
        }

        const findCol = (re) => ths.findIndex(t => re.test(t));
        const codeIdx = findCol(/醫令代碼|項目代碼|^代碼$/);
        const subNameIdx = findCol(/檢驗項目|細項名稱|檢查項目|項目名稱/);
        const orderNameIdx = findCol(/醫令名稱/);
        const valIdx = findCol(/檢驗值|檢驗結果|檢查結果|結果值|^結果$|^數值$/);
        const unitIdx = findCol(/單位/);
        const refIdx = findCol(/參考值|正常值|標準值/);
        const methodIdx = findCol(/檢驗方法|方法/);
        const dateIdx = findCol(/採檢日|檢驗日|報告日|就醫日|日期/);
        const hospIdx = findCol(/院所|機構/);

        const rows = tbl.querySelectorAll("tbody tr, tr");
        rows.forEach((tr) => {
          const cells = Array.from(tr.querySelectorAll("td")).map(td => (td.innerText || "").trim());
          if (cells.length < 2) return;

          let marker = null;
          let matchedCellPos = -1;
          const codeTxt = codeIdx >= 0 ? (cells[codeIdx] || "") : "";
          const subTxt = subNameIdx >= 0 ? (cells[subNameIdx] || "") : "";
          const orderTxt = orderNameIdx >= 0 ? (cells[orderNameIdx] || "") : "";

          if (codeIdx >= 0 || subNameIdx >= 0 || orderNameIdx >= 0) {
            marker = classifyMarker(codeTxt, subTxt);
            if (!marker && (subTxt || orderTxt)) {
              marker = classifyMarker(codeTxt, `${subTxt} ${orderTxt}`);
            }
            matchedCellPos = subNameIdx >= 0 ? subNameIdx : (orderNameIdx >= 0 ? orderNameIdx : codeIdx);
          }
          if (!marker) {
            for (let i = 0; i < cells.length; i++) {
              const m = classifyMarker(cells[i], cells[i]);
              if (m) {
                if (i + 1 < cells.length) {
                  const mNext = classifyMarker("", cells[i + 1]);
                  if (mNext) {
                    marker = mNext;
                    matchedCellPos = i + 1;
                    break;
                  }
                }
                marker = m;
                matchedCellPos = i;
                break;
              }
            }
          }
          if (!marker) return;

          let parsed = null;
          if (valIdx >= 0 && cells[valIdx]) {
            parsed = parseLabNumeric(marker, cells[valIdx]);
          }
          if (!parsed && matchedCellPos >= 0) {
            for (let j = matchedCellPos + 1; j < Math.min(cells.length, matchedCellPos + 4); j++) {
              parsed = parseLabNumeric(marker, cells[j]);
              if (parsed) break;
            }
          }
          if (!parsed) return;

          const unit = unitIdx >= 0 ? cells[unitIdx] : "";
          const ref = refIdx >= 0 ? cells[refIdx] : "";
          const methodTxt = methodIdx >= 0 ? cells[methodIdx] : (cells.join(" "));
          const hosp = hospIdx >= 0 ? cells[hospIdx] : "";
          let dtRaw = dateIdx >= 0 ? cells[dateIdx] : "";
          if (!dtRaw) {
            dtRaw = cells.find(c => parseDateInfo(c).sortKey > 0) || "";
          }

          let prio = 1, srcTag = "";
          if (marker === "egfr") {
            const egfrSrc = detectEgfrSource(`${subTxt} ${orderTxt} ${methodTxt}`);
            prio = egfrSrc.priority;
            srcTag = egfrSrc.tag;
          }

          if (recordCandidate(marker, parsed, unit, dtRaw, hosp, ref, prio, srcTag)) {
            updated = true;
          }
        });
      });
    }
    return updated;
  }

  // =========================================================================
  // 5. 辨識病人基本資料與分頁按鈕（含接收 Python 遙控點擊「請換卡再按我」）
  // =========================================================================
  function detectPatientHints() {
    if (jwtPatId || jwtPatName) {
      return { patIdHint: jwtPatId, patNameHint: jwtPatName };
    }
    const headerTxt = (document.body ? document.body.innerText : "").slice(0, 1500);
    const labeledId = headerTxt.match(/(?:身分證|證號|對象)[：:\s]*([A-Z][1289*○ＯO][\d*○ＯO]{7}[\d*○ＯO])/);
    const anyId = headerTxt.match(/\b([A-Z][1289*○ＯO][\d*○ＯO]{7}\d)\b/);
    let nameHint = "";
    const nameMatch = headerTxt.match(/姓名[：:\s]*([^\s｜|()0-9：:]{2,5}?)(?=性別|出生|生日|年齡|身分|\s|$)/);
    if (nameMatch) nameHint = nameMatch[1].trim();
    return {
      patIdHint: labeledId ? labeledId[1] : (anyId ? anyId[1] : ""),
      patNameHint: nameHint
    };
  }

  const LAB_TAB_TEXT_RE = /^(檢查檢驗結果|檢查與檢驗結果|檢驗檢查結果|檢查與檢驗|檢驗檢查|檢驗[（(]查[)）]結果)([（(]?\d+[)）]?|\d+筆)?$/;

  function findLabTabElement() {
    for (const doc of getAllAccessibleDocs()) {
      const candidates = Array.from(
        doc.querySelectorAll("a, button, [role='tab'], .el-tabs__item, .nav-link, .tab-item, li, div, span")
      );
      const matches = candidates.filter((el) => {
        const txt = (el.innerText || "").replace(/\s+/g, "");
        return txt.length <= 16 && LAB_TAB_TEXT_RE.test(txt);
      });
      if (matches.length > 0) {
        const deepest = matches.find(el => !matches.some(other => other !== el && el.contains(other))) || matches[0];
        return deepest.querySelector("a, button") || deepest;
      }
    }
    return null;
  }

  function isTabDisabledOrGray(el) {
    if (!el) return true;
    const txt = (el.innerText || "").replace(/\s+/g, "");
    if (/([（(]0[)）]|^[^0-9]+0$)/.test(txt)) return true;
    if (el.disabled || el.getAttribute("aria-disabled") === "true") return true;
    const cls = `${el.className || ""} ${(el.parentElement && el.parentElement.className) || ""}`;
    if (/disabled|is-disabled|inactive|no-data|empty|gray|grey/i.test(cls)) return true;

    const st = window.getComputedStyle(el);
    if (st.pointerEvents === "none" || st.cursor === "not-allowed" || parseFloat(st.opacity || "1") < 0.55) {
      return true;
    }
    const rgb = st.color.match(/(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/);
    if (rgb) {
      const r = +rgb[1], g = +rgb[2], b = +rgb[3];
      if (r >= 145 && r <= 225 && Math.abs(r - g) < 15 && Math.abs(g - b) < 15) return true;
    }
    return false;
  }

  function findCurrentActiveTab(labTabEl) {
    if (labTabEl && labTabEl.parentElement) {
      const container = labTabEl.closest("ul, nav, .el-tabs__nav, .nav, .tabs") || labTabEl.parentElement.parentElement;
      if (container) {
        const act = container.querySelector(".active, .is-active, .router-link-active, [aria-selected='true']");
        if (act && act !== labTabEl && !act.contains(labTabEl)) return act;
      }
    }
    for (const doc of getAllAccessibleDocs()) {
      const els = doc.querySelectorAll("a, button, [role='tab'], .el-tabs__item, .nav-link, li, span");
      for (const el of els) {
        const t = (el.innerText || "").replace(/\s+/g, "");
        if (/^西醫用藥([（(]?\d+[)）]?)?$/.test(t)) return el;
      }
    }
    return null;
  }

  function clickChangeCardButtonInPage() {
    for (const doc of getAllAccessibleDocs()) {
      // 若畫面上有提示彈窗先關掉，避免遮擋換卡按鈕
      doc.querySelectorAll(".swal2-confirm, .el-message-box__btns button, .modal.show .btn-primary").forEach(b => {
        const bt = (b.innerText || "").replace(/\s+/g, "");
        if (/^(確定|確認|關閉|知道了)$/.test(bt)) {
          try { b.click(); } catch (_) {}
        }
      });

      const candidates = doc.querySelectorAll("button, a, input[type='button'], span, div");
      for (const el of candidates) {
        const txt = (el.innerText || el.value || "").replace(/\s+/g, "");
        if (txt.length > 0 && txt.length <= 16 && /請換卡再按我|換卡再按我|重新讀卡|讀取健保卡/.test(txt)) {
          const target = el.closest("button, a") || el;
          target.click();
          return true;
        }
      }
    }
    return false;
  }

  const sleepMs = (ms) => new Promise(res => setTimeout(res, ms));

  async function triggerLabTabPeek(forceManual = false) {
    if (peekInProgress) return;
    const labTab = findLabTabElement();
    if (!labTab) return;

    if (isTabDisabledOrGray(labTab)) {
      hasLabTabState = false;
      autoPeekDoneForPatient = true;
      renderTopBarAndSync();
      return;
    }

    hasLabTabState = true;
    autoPeekDoneForPatient = true;
    peekInProgress = true;
    const prevTab = findCurrentActiveTab(labTab);
    const needReturn = !forceManual && prevTab && prevTab !== labTab && !prevTab.contains(labTab);

    try {
      labTab.click();
      await sleepMs(750);
      scanDomTables();
      if (needReturn) {
        try { prevTab.click(); } catch (_) {}
      }
    } finally {
      peekInProgress = false;
      renderTopBarAndSync();
    }
  }

  // =========================================================================
  // 6. 置頂色條渲染與本機 Python 視窗同步
  // =========================================================================
  function makeBadgeHtml(label, item, levelFn) {
    if (!item) {
      return `<span style="background:#2C3E50;color:#95A5A6;padding:3px 9px;border-radius:5px;font-size:12px;">${label}: 無近期值</span>`;
    }
    const lvl = levelFn(item);
    const palette = {
      CRITICAL: "background:#C0392B;color:#FFF;border:1px solid #FF6B6B;font-weight:bold;",
      HIGH: "background:#D35400;color:#FFF;border:1px solid #F39C12;font-weight:bold;",
      MODERATE: "background:#F1C40F;color:#1C2833;font-weight:bold;",
      NORMAL: "background:#1E8449;color:#FFF;font-weight:bold;"
    };
    const icon = lvl === "CRITICAL" ? "🚨 " : (lvl === "HIGH" || lvl === "MODERATE" ? "⚠️ " : "✅ ");
    const dt = item.date ? ` <small style="opacity:0.9;">(${item.date})</small>` : "";
    const tip = `院所：${item.hosp || "雲端"}\n日期：${item.date || "-"}\n單位：${item.unit || "-"}\n參考值：${item.ref || "-"}`;
    return `<span title="${tip}" style="${palette[lvl] || palette.NORMAL}padding:3px 10px;border-radius:5px;font-size:13px;">${icon}${label}: ${item.value}${dt}</span>`;
  }

  function renderTopBarAndSync() {
    const box = document.getElementById("nhi-lab-badges");
    if (!box) return;

    const anyFound = !!(labsState.got || labsState.gpt || labsState.bun || labsState.cr || labsState.egfr);
    if (!anyFound && hasLabTabState === false) {
      box.innerHTML = `<span style="background:#34495E;color:#D5D8DC;padding:3px 12px;border-radius:5px;">⚪ 本次雲端近半年無「檢查檢驗結果」紀錄</span>`;
    } else if (!anyFound && typeof bgTotalLabCount === "number" && bgTotalLabCount > 0) {
      box.innerHTML = `<span style="background:#2C3E50;color:#D5D8DC;padding:3px 12px;border-radius:5px;">ℹ️ 背景已讀 ${bgTotalLabCount} 筆檢驗，近半年無肝腎項目</span>`;
    } else if (!anyFound && hasLabTabState === true && !autoPeekEnabled) {
      box.innerHTML = `<span style="background:#7D6608;color:#FEF9E7;padding:3px 12px;border-radius:5px;">🔔 偵測到有檢驗紀錄！請點右側「🔍 抓檢驗值」</span>`;
    } else {
      const bGot = makeBadgeHtml("GOT(AST)", labsState.got, it =>
        it.num >= 80 ? "CRITICAL" : (it.num > 40 || it.flag ? "HIGH" : "NORMAL")
      );
      const bGpt = makeBadgeHtml("GPT(ALT)", labsState.gpt, it =>
        it.num >= 80 ? "CRITICAL" : (it.num > 40 || it.flag ? "HIGH" : "NORMAL")
      );
      const bBun = labsState.bun
        ? makeBadgeHtml("BUN", labsState.bun, it =>
            it.num >= 40 ? "HIGH" : (it.num > 23 || it.flag ? "MODERATE" : "NORMAL")
          )
        : "";
      const bCr = makeBadgeHtml("Cr", labsState.cr, it =>
        it.num >= 2.0 ? "CRITICAL" : (it.num > 1.3 || it.flag ? "MODERATE" : "NORMAL")
      );
      const egfrLabel = labsState.egfr && labsState.egfr.sourceTag
        ? `eGFR(${labsState.egfr.sourceTag})`
        : "eGFR";
      const bEgfr = makeBadgeHtml(egfrLabel, labsState.egfr, it =>
        it.num < 30 ? "CRITICAL" : (it.num < 45 ? "HIGH" : (it.num < 60 ? "MODERATE" : "NORMAL"))
      );
      box.innerHTML = [bGot, bGpt, bBun, bCr, bEgfr].filter(Boolean).join("");
    }

    const hints = detectPatientHints();
    const payload = {
      patIdHint: hints.patIdHint,
      patNameHint: hints.patNameHint,
      hasLabTab: hasLabTabState,
      totalCount: bgTotalLabCount,
      labs: labsState
    };

    const syncHash = JSON.stringify(payload);
    if (syncHash === lastSyncHash) return;
    lastSyncHash = syncHash;

    chrome.runtime.sendMessage({ type: "SYNC_TO_PYTHON", payload }, (res) => {
      const dot = document.getElementById("nhi-py-dot");
      if (!dot) return;
      pythonConnected = !!(res && res.ok);
      if (pythonConnected) {
        dot.textContent = "🟢 已雙向連動桌面";
        dot.style.background = "#145A32";
        dot.style.color = "#ABEBC6";
      } else {
        dot.textContent = "⚪ 僅網頁顯示";
        dot.style.background = "#34495E";
        dot.style.color = "#BDC3C7";
      }
    });
  }

  function resetForNewCardRead() {
    labsState = { got: null, gpt: null, bun: null, cr: null, egfr: null };
    hasLabTabState = null;
    bgTotalLabCount = null;
    autoPeekDoneForPatient = false;
    lastPatSignature = "";
    lastSyncHash = "";
    const box = document.getElementById("nhi-lab-badges");
    if (box) {
      box.innerHTML = `<span style="color:#F7DC6F;font-weight:bold;">⏳ 正在讀取新健保卡並自動抓取最新檢驗...</span>`;
    }
    [1500, 3000, 4800].forEach((ms) => {
      setTimeout(() => {
        if (!autoPeekDoneForPatient && !peekInProgress) {
          runRoutineCheck();
        }
      }, ms);
    });
  }

  function runRoutineCheck() {
    const hints = detectPatientHints();
    const sig = `${hints.patIdHint}|${hints.patNameHint}`;
    if (sig !== "|" && sig !== lastPatSignature) {
      if (lastPatSignature !== "") {
        labsState = { got: null, gpt: null, bun: null, cr: null, egfr: null };
        hasLabTabState = null;
        bgTotalLabCount = null;
        autoPeekDoneForPatient = false;
        lastSyncHash = "";
      }
      lastPatSignature = sig;
    }

    scanDomTables();
    const anyFound = !!(labsState.got || labsState.gpt || labsState.bun || labsState.cr || labsState.egfr);
    if (anyFound) {
      hasLabTabState = true;
      renderTopBarAndSync();
      return;
    }

    const labTab = findLabTabElement();
    if (labTab) {
      if (isTabDisabledOrGray(labTab)) {
        hasLabTabState = false;
        renderTopBarAndSync();
      } else {
        hasLabTabState = true;
        if (autoPeekEnabled && !autoPeekDoneForPatient) {
          scheduleBackgroundLabFetch(false);
        } else {
          renderTopBarAndSync();
        }
      }
    }
  }

  // 輪詢本機 Python 指令通道（維持心跳燈號 ＋ 接收自動換卡指令）
  setInterval(() => {
    chrome.runtime.sendMessage({ type: "POLL_PYTHON_CMD" }, (res) => {
      const dot = document.getElementById("nhi-py-dot");
      if (dot) {
        if (res && res.ok) {
          pythonConnected = true;
          dot.textContent = "🟢 已雙向連動桌面";
          dot.style.background = "#145A32";
          dot.style.color = "#ABEBC6";
        } else {
          pythonConnected = false;
          dot.textContent = "⚪ 僅網頁顯示";
          dot.style.background = "#34495E";
          dot.style.color = "#BDC3C7";
        }
      }
      const cmd = res && res.cmd;
      if (cmd && cmd.id && cmd.id !== lastHandledCmdId) {
        lastHandledCmdId = cmd.id;
        if (cmd.action === "REFRESH_CARD_AND_LAB") {
          console.log("[NHI-Lab-Ext] 收到桌面自動接力換卡指令，正在背景刷新健保卡與檢驗...");
          resetForNewCardRead();
          clickChangeCardButtonInPage();
        }
      }
    });
  }, 550);

  document.addEventListener(
    "click",
    (e) => {
      const btn = e.target && e.target.closest("button, a, input[type='button']");
      if (!btn) return;
      const txt = (btn.innerText || btn.value || "").replace(/\s+/g, "");
      if (/換卡|重新讀卡|讀取健保卡/.test(txt)) {
        resetForNewCardRead();
      }
    },
    true
  );

  const obs = new MutationObserver(() => {
    if (peekInProgress) return;
    clearTimeout(scanTimer);
    scanTimer = setTimeout(runRoutineCheck, 450);
  });
  if (document.body) {
    obs.observe(document.body, { childList: true, subtree: true });
  }

  setTimeout(runRoutineCheck, 1000);
})();
"""


def main():
    os.makedirs(EXT_DIR, exist_ok=True)
    files = {
        "manifest.json": MANIFEST_JSON.strip() + "\n",
        "background.js": BACKGROUND_JS.strip() + "\n",
        "page_hook.js": PAGE_HOOK_JS.strip() + "\n",
        "content.js": CONTENT_JS.strip() + "\n",
    }
    for fname, content in files.items():
        fpath = os.path.join(EXT_DIR, fname)
        with open(fpath, "w", encoding="utf-8") as f:
            f.write(content)
    print(f"✅ 瀏覽器外掛資料夾已產生：{EXT_DIR}")


if __name__ == "__main__":
    main()