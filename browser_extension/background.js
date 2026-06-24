const STATUS_URL = "http://127.0.0.1:18888/status";
const FAULT_PAGE = chrome.runtime.getURL("fault.html");

let cachedStatus = {
  enabled: false,
  siren: true,
  voice: true,
  checkedAt: 0,
};

function isBrowserInternalUrl(url) {
  return /^(chrome|edge|about|devtools|chrome-extension):/i.test(url);
}

function isFaultPage(url) {
  return url.startsWith(FAULT_PAGE);
}

async function readStatus() {
  const now = Date.now();
  if (now - cachedStatus.checkedAt < 600) {
    return cachedStatus;
  }

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 450);
  try {
    const response = await fetch(`${STATUS_URL}?t=${now}`, {
      cache: "no-store",
      signal: controller.signal,
    });
    if (!response.ok) {
      throw new Error(`status ${response.status}`);
    }
    const data = await response.json();
    cachedStatus = {
      enabled: Boolean(data.enabled),
      siren: data.siren !== false,
      voice: data.voice !== false,
      checkedAt: now,
    };
  } catch (error) {
    cachedStatus = {
      enabled: false,
      siren: true,
      voice: true,
      checkedAt: now,
    };
  } finally {
    clearTimeout(timer);
  }
  return cachedStatus;
}

chrome.webNavigation.onBeforeNavigate.addListener(async (details) => {
  if (details.frameId !== 0 || details.tabId < 0) {
    return;
  }

  const url = details.url || "";
  if (!/^https?:/i.test(url) || isBrowserInternalUrl(url) || isFaultPage(url)) {
    return;
  }

  const status = await readStatus();
  if (!status.enabled) {
    return;
  }

  const target = encodeURIComponent(url);
  const siren = status.siren ? "1" : "0";
  const voice = status.voice ? "1" : "0";
  chrome.tabs.update(details.tabId, {
    url: `${FAULT_PAGE}?target=${target}&siren=${siren}&voice=${voice}`,
  });
});
