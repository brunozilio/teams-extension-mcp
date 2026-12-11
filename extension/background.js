// Service worker do Teams Inbox MCP.
//
// - Observa (sem bloquear) as requisições que o próprio Teams Web faz à API de
//   conversas e guarda a URL base + cabeçalhos de autenticação da sessão.
// - Usa essa sessão para ler e enviar mensagens no chat consigo mesmo
//   ("48:notes"), executando o fetch DENTRO da página do Teams.
// - Mantém um WebSocket com o servidor MCP local.
//
// Tokens ficam só em chrome.storage.session (memória, acessível só à extensão)
// e nunca são enviados ao servidor MCP.

const SELF_CHAT = "48:notes"; // ID fixo do chat consigo mesmo no Teams
const DEFAULTS = { port: 47821, prefix: "🤖 " };
const TEAMS_TABS = ["https://teams.microsoft.com/*", "https://teams.cloud.microsoft/*", "https://teams.live.com/*"];
const API_HOSTS = [
  "https://teams.microsoft.com/*",
  "https://*.teams.microsoft.com/*",
  "https://teams.cloud.microsoft/*",
  "https://*.teams.cloud.microsoft/*",
  "https://teams.live.com/*",
  "https://*.teams.live.com/*",
];
const CONVERSATIONS_RE = /^(https:\/\/[^?#]*?\/v1\/users\/ME\/conversations)(?:[/?#]|$)/i;
const AUTH_HEADER_RE = /^(authorization|authentication|x-skypetoken)$/i;
const SKIP_HEADERS = new Set(["host", "content-length", "cookie", "origin", "referer", "user-agent", "accept-encoding", "connection", "content-type"]);
const TEXT_TYPES = new Set(["Text", "RichText", "RichText/Html", "RichText/Markdown"]);
const POLL_MS = 5000;

const getSettings = async () => ({ ...DEFAULTS, ...(await chrome.storage.local.get(Object.keys(DEFAULTS))) });

// ============================================================ sessão do Teams

let session = null; // { base, headers, tabId, capturedAt }

async function getSession() {
  if (!session) session = (await chrome.storage.session.get("session")).session || null;
  return session;
}

chrome.webRequest.onBeforeSendHeaders.addListener(
  (d) => {
    const m = d.url.match(CONVERSATIONS_RE);
    if (!m) return;
    const headers = {};
    for (const h of d.requestHeaders || []) {
      const name = h.name.toLowerCase();
      if (SKIP_HEADERS.has(name) || name.startsWith("sec-")) continue;
      headers[h.name] = h.value;
    }
    if (!Object.keys(headers).some((n) => AUTH_HEADER_RE.test(n))) return;

    const changed = !session || session.base !== m[1] || JSON.stringify(session.headers) !== JSON.stringify(headers);
    const tabId = d.tabId >= 0 ? d.tabId : session?.tabId ?? -1;
    if (!changed && Date.now() - session.capturedAt < 60000) return;
    session = { base: m[1], headers, tabId, capturedAt: Date.now() };
    chrome.storage.session.set({ session });
  },
  { urls: API_HOSTS },
  ["requestHeaders", "extraHeaders"]
);

async function pickTeamsTab() {
  const s = await getSession();
  if (s?.tabId >= 0) {
    try {
      await chrome.tabs.get(s.tabId);
      return s.tabId;
    } catch {}
  }
  const [tab] = await chrome.tabs.query({ url: TEAMS_TABS });
  return tab?.id ?? null;
}

async function inPage(func, args) {
  const tabId = await pickTeamsTab();
  if (tabId == null) return { ok: false, error: "Nenhuma aba do Teams Web aberta." };
  const [res] = await chrome.scripting.executeScript({ target: { tabId }, world: "MAIN", func, args });
  return res?.result ?? { ok: false, error: "Sem resposta da aba do Teams." };
}

// --- funções executadas dentro da página do Teams (precisam ser autocontidas)

function pageFetchMessages(url, headers) {
  return (async () => {
    try {
      const r = await fetch(url, { headers });
      if (!r.ok) return { ok: false, status: r.status, error: `HTTP ${r.status}` };
      const data = await r.json();
      // Só devolve os dados crus: o Teams usa Trusted Types, então nada de
      // DOMParser/innerHTML aqui. A conversão para texto é feita no background.
      return {
        ok: true,
        messages: (data.messages || []).map((m) => ({
          id: String(m.id),
          clientmessageid: m.clientmessageid ? String(m.clientmessageid) : null,
          type: m.messagetype,
          deleted: !!(m.properties && m.properties.deletetime),
          time: m.originalarrivaltime || m.composetime || null,
          displayName: m.imdisplayname || null,
          content: String(m.content || ""),
        })),
      };
    } catch (e) {
      return { ok: false, error: String(e) };
    }
  })();
}

function pageSendMessage(url, headers, body) {
  return (async () => {
    try {
      const r = await fetch(url, {
        method: "POST",
        headers: { ...headers, "content-type": "application/json" },
        body: JSON.stringify(body),
      });
      if (r.ok) return { ok: true };
      return { ok: false, status: r.status, error: `HTTP ${r.status}: ${(await r.text()).slice(0, 200)}` };
    } catch (e) {
      return { ok: false, error: String(e) };
    }
  })();
}

// HTML do conteúdo da mensagem → texto puro, só com manipulação de string
// (o conteúdo nunca é interpretado como HTML).
const ENTITIES = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'", nbsp: " " };
function htmlToText(html) {
  return html
    .replace(/<img\b[^>]*?\balt\s*=\s*"([^"]*)"[^>]*>/gi, "$1") // emojis viram o caractere
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|li|pre|h[1-6]|blockquote|tr)\s*>/gi, "\n")
    .replace(/<li\b[^>]*>/gi, "- ")
    .replace(/<[^>]*>/g, "")
    .replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, e) => {
      if (e[0] === "#") {
        const code = e[1].toLowerCase() === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
        return Number.isFinite(code) ? String.fromCodePoint(code) : m;
      }
      return ENTITIES[e.toLowerCase()] ?? m;
    })
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}
const messageText = (m) => (/html/i.test(m.type || "") ? htmlToText(m.content) : m.content.trim());

const selfChatUrl = (s) => `${s.base}/${encodeURIComponent(SELF_CHAT)}/messages`;
const describeError = (res) =>
  res.status === 401 || res.status === 403
    ? `Sessão do Teams expirada (HTTP ${res.status}). Interaja com o Teams ou recarregue a aba para renová-la.`
    : res.error;

// ============================================================ leitura (polling)

let polling = false;
let lastPollStart = 0;
let lastPoll = { at: null, ok: null, error: null, found: 0 };

async function readState() {
  const { readState: st } = await chrome.storage.local.get("readState");
  if (st) return st;
  // Primeira execução: só conta o que chegar daqui pra frente. Grava na hora,
  // para que mensagens enviadas enquanto as leituras falham não se percam.
  const fresh = { seenIds: [], lastTs: Date.now(), sentClientIds: [], displayName: null };
  await chrome.storage.local.set({ readState: fresh });
  return fresh;
}
const saveReadState = (st) => {
  st.seenIds = st.seenIds.slice(-1000);
  st.sentClientIds = st.sentClientIds.slice(-200);
  return chrome.storage.local.set({ readState: st });
};

async function poll() {
  if (polling || Date.now() - lastPollStart < POLL_MS - 500) return;
  polling = true;
  lastPollStart = Date.now();
  try {
    await readState(); // fixa o ponto de partida já na primeira tentativa
    const s = await getSession();
    if (!s) {
      lastPoll = { at: Date.now(), ok: false, error: "Sessão ainda não capturada: recarregue a aba do Teams.", found: 0 };
      return;
    }
    const url = `${selfChatUrl(s)}?view=msnp24Equivalent%7CsupportsMessageProperties&pageSize=30&startTime=1`;
    const res = await inPage(pageFetchMessages, [url, s.headers]);
    if (!res.ok) {
      lastPoll = { at: Date.now(), ok: false, error: describeError(res), found: 0 };
      return;
    }

    const { prefix } = await getSettings();
    const st = await readState();
    const seen = new Set(st.seenIds);
    const sent = new Set(st.sentClientIds);
    let found = 0;

    const msgs = res.messages
      .filter((m) => TEXT_TYPES.has(m.type) && !m.deleted)
      .map((m) => ({ ...m, text: messageText(m) }))
      .filter((m) => m.text)
      .sort((a, b) => Date.parse(a.time) - Date.parse(b.time));

    for (const m of msgs) {
      if (m.displayName) st.displayName = m.displayName;
      if (seen.has(m.id)) continue;
      seen.add(m.id);
      st.seenIds.push(m.id);
      const ts = Date.parse(m.time);
      if (!Number.isNaN(ts)) {
        if (ts <= st.lastTs) continue;
        st.lastTs = ts;
      }
      const own = (m.clientmessageid && sent.has(m.clientmessageid)) || (prefix.trim() && m.text.startsWith(prefix.trim()));
      if (own) continue;
      found++;
      await enqueue({ id: m.id, text: m.text, timestamp: m.time });
    }
    await saveReadState(st);
    lastPoll = { at: Date.now(), ok: true, error: null, found };
  } catch (e) {
    lastPoll = { at: Date.now(), ok: false, error: String(e?.message || e), found: 0 };
  } finally {
    polling = false;
  }
}

// ============================================================ envio

const escapeHtml = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const toHtml = (text) =>
  text
    .split(/\n{2,}/)
    .map((p) => `<p>${escapeHtml(p).replace(/\n/g, "<br>")}</p>`)
    .join("");

async function sendToSelfChat(text) {
  const s = await getSession();
  if (!s) throw new Error("Sessão do Teams ainda não capturada: abra ou recarregue o Teams Web.");
  const { prefix } = await getSettings();
  const st = await readState();
  const clientmessageid = `${Date.now()}${String(Math.floor(Math.random() * 1e6)).padStart(6, "0")}`;
  st.sentClientIds.push(clientmessageid);
  await saveReadState(st);

  const body = {
    content: toHtml(prefix + text),
    messagetype: "RichText/Html",
    contenttype: "text",
    amsreferences: [],
    clientmessageid,
    imdisplayname: st.displayName || "",
    properties: { importance: "", subject: "" },
  };
  const res = await inPage(pageSendMessage, [selfChatUrl(s), s.headers, body]);
  if (!res.ok) throw new Error(describeError(res));
}

// ============================================================ outbox (fila até o servidor confirmar)

let outboxLock = Promise.resolve();
const withOutbox = (fn) =>
  (outboxLock = outboxLock.then(async () => {
    const { outbox = [] } = await chrome.storage.local.get("outbox");
    const next = await fn(outbox);
    if (next) await chrome.storage.local.set({ outbox: next.slice(-500) });
  }));

const enqueue = (message) =>
  withOutbox((outbox) => (outbox.some((m) => m.id === message.id) ? null : [...outbox, message])).then(flush);
const ack = (id) => withOutbox((outbox) => outbox.filter((m) => m.id !== id));
const flush = () =>
  withOutbox((outbox) => {
    if (ws?.readyState === WebSocket.OPEN) for (const m of outbox) ws.send(JSON.stringify({ type: "message", message: m }));
    return null;
  });

// ============================================================ WebSocket com o servidor MCP

let ws = null;
let bridgeState = "desconectado";
let backoff = 1000;
let reconnectTimer = null;
let keepalive = null;
let pollTimer = null;

async function summary() {
  const s = await getSession();
  const tabs = await chrome.tabs.query({ url: TEAMS_TABS });
  return { teamsTabs: tabs.length, sessionCaptured: !!s, lastPoll };
}

async function connect() {
  if (ws && (ws.readyState === WebSocket.CONNECTING || ws.readyState === WebSocket.OPEN)) return;
  clearTimeout(reconnectTimer);
  const { port } = await getSettings();
  bridgeState = "conectando";
  try {
    ws = new WebSocket(`ws://127.0.0.1:${port}`);
  } catch {
    return scheduleReconnect();
  }

  ws.onopen = async () => {
    bridgeState = "conectado";
    backoff = 1000;
    ws.send(JSON.stringify({ type: "hello", info: await summary() }));
    clearInterval(keepalive);
    // Tráfego a cada 20s mantém o service worker vivo (Chrome 116+).
    keepalive = setInterval(async () => {
      if (ws?.readyState === WebSocket.OPEN) ws.send(JSON.stringify({ type: "status", info: await summary() }));
    }, 20000);
    clearInterval(pollTimer);
    pollTimer = setInterval(poll, POLL_MS);
    flush();
  };
  ws.onmessage = (e) => {
    let msg;
    try {
      msg = JSON.parse(e.data);
    } catch {
      return;
    }
    if (msg.type === "ack" && msg.id) ack(msg.id);
    if (msg.type === "send") {
      sendToSelfChat(msg.text).then(
        () => reply(msg.requestId, true),
        (err) => reply(msg.requestId, false, err.message)
      );
    }
  };
  ws.onclose = () => {
    bridgeState = "desconectado";
    clearInterval(keepalive);
    clearInterval(pollTimer);
    scheduleReconnect();
  };
  ws.onerror = () => {}; // onclose cuida
}

function reply(requestId, ok, error) {
  if (ws?.readyState === WebSocket.OPEN) ws.send(JSON.stringify({ type: "sent", requestId, ok, error }));
}

function scheduleReconnect() {
  clearTimeout(reconnectTimer);
  reconnectTimer = setTimeout(connect, backoff);
  backoff = Math.min(backoff * 2, 30000);
}

// ============================================================ mensagens do content script / popup

chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
  (async () => {
    switch (msg.type) {
      case "tick": // content script: acorda o service worker e dispara a leitura
        connect();
        await poll();
        return { ok: true };
      case "poll-now":
        lastPollStart = 0;
        await poll();
        return lastPoll;
      case "popup-status": {
        const { outbox = [] } = await chrome.storage.local.get("outbox");
        const s = await getSession();
        return {
          bridge: bridgeState,
          settings: await getSettings(),
          session: s ? { base: s.base, headerNames: Object.keys(s.headers), tabId: s.tabId, capturedAt: s.capturedAt } : null,
          lastPoll,
          queued: outbox.length,
        };
      }
      case "reconnect":
        ws?.close();
        backoff = 1000;
        await connect();
        return { ok: true };
    }
  })().then(sendResponse, (e) => sendResponse({ ok: false, error: String(e) }));
  return true; // resposta assíncrona
});

chrome.storage.onChanged.addListener((changes) => {
  if (changes.port) ws?.close();
});

chrome.alarms.create("reconnect", { periodInMinutes: 0.5 });
chrome.alarms.onAlarm.addListener(() => {
  connect();
  poll();
});
chrome.runtime.onStartup.addListener(connect);
chrome.runtime.onInstalled.addListener(connect);
connect();
