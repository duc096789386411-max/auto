const URL_FILTERS = [
  "https://www.bigseller.com/api/*/order/*/pageList.json*",
  "https://www.bigseller.com/api/*/order/pageList.json*"
];
const NATIVE_HOST = "com.bigseller.fullauto";

function bytesToString(bytes) {
  try {
    return bytes ? new TextDecoder("utf-8").decode(bytes) : "";
  } catch {
    return "";
  }
}

function safeSQ(s) {
  return String(s ?? "").replace(/'/g, `'\\''`);
}

// Build a bash-friendly curl (works in Git Bash / WSL).
function buildCurl(req) {
  if (!req?.url) return "";
  const method = (req.method || "POST").toUpperCase();
  const h = req.headers || {};
  const body = (req.bodyText || "").trim();

  const allow = new Set(["accept", "content-type", "clienttype", "origin", "referer", "user-agent", "cookie"]);
  const lines = [];
  lines.push(`curl '${req.url}' \\`);
  lines.push(`  -X ${method} \\`);
  for (const [k, v] of Object.entries(h)) {
    const kk = (k || "").toLowerCase();
    if (!allow.has(kk) || !v) continue;
    lines.push(`  -H '${safeSQ(kk)}: ${safeSQ(v)}' \\`);
  }
  if (body) lines.push(`  --data-raw '${safeSQ(body)}' \\`);
  return lines.join("\n").replace(/\\\s*$/, "");
}

let lastReq = null;

// Capture JSON body
chrome.webRequest.onBeforeRequest.addListener(
  (details) => {
    let bodyText = "";
    const rb = details.requestBody;
    if (rb?.raw?.length) bodyText = bytesToString(rb.raw[0].bytes);

    lastReq = lastReq || {};
    lastReq.url = details.url;
    lastReq.method = details.method;
    lastReq.bodyText = bodyText;

    chrome.storage.local.set({ lastReq });
  },
  { urls: URL_FILTERS },
  ["requestBody"]
);

// Capture headers (needs extraHeaders to see Cookie)
chrome.webRequest.onBeforeSendHeaders.addListener(
  (details) => {
    const headers = {};
    for (const hh of details.requestHeaders || []) {
      if (!hh?.name) continue;
      headers[hh.name.toLowerCase()] = hh.value ?? "";
    }

    // remove noisy headers
    delete headers["baggage"];
    delete headers["sentry-trace"];
    delete headers["priority"];

    lastReq = lastReq || {};
    lastReq.url = details.url;
    lastReq.method = details.method;
    lastReq.headers = headers;

    chrome.storage.local.set({ lastReq });
  },
  { urls: URL_FILTERS },
  ["requestHeaders", "extraHeaders"]
);

async function getLastReq() {
  return await new Promise((resolve) => {
    chrome.storage.local.get(["lastReq"], (res) => resolve(res.lastReq || null));
  });
}

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (msg?.type === "FULL_AUTO_RUN") {
    (async () => {
      const req = await getLastReq();
      if (!req) {
        sendResponse({ ok: false, error: "Chưa bắt được request. Hãy reload trang đơn để pageList.json chạy." });
        return;
      }
      const curl = buildCurl(req);
      if (!curl) {
        sendResponse({ ok: false, error: "Không build được cURL." });
        return;
      }

      chrome.runtime.sendNativeMessage(
        NATIVE_HOST,
        { action: "RUN", curl },
        (resp) => {
          const err = chrome.runtime.lastError;
          if (err) {
            sendResponse({ ok: false, error: err.message });
            return;
          }
          if (!resp) {
            sendResponse({ ok: false, error: "Native host không trả về dữ liệu (resp=null)." });
            return;
          }
          if (resp.ok === false) {
            sendResponse({ ok: false, error: resp.error || "Native host báo lỗi.", resp });
            return;
          }
          sendResponse({ ok: true, resp });
        }
      );
    })();
    return true;
  }
});
