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

// Leitura: sempre GET, sem parâmetro de método — não há como usar para escrever.
// Devolve o JSON cru: o Teams usa Trusted Types, então nada de DOMParser aqui;
// a conversão para texto é feita no background.
function pageGet(url, headers) {
  return (async () => {
    try {
      const r = await fetch(url, { method: "GET", headers });
      if (!r.ok) return { ok: false, status: r.status, error: `HTTP ${r.status}` };
      return { ok: true, data: await r.json() };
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
// "https://.../contacts/8:orgid:abc" → "8:orgid:abc"
const mriOf = (from) => (from ? String(from).split("/contacts/").pop() : null);

function normalizeMessage(m) {
  const type = m.messagetype || "";
  const content = String(m.content || "");
  return {
    id: String(m.id),
    clientmessageid: m.clientmessageid ? String(m.clientmessageid) : null,
    type,
    deleted: !!(m.properties && m.properties.deletetime),
    time: m.originalarrivaltime || m.composetime || null,
    displayName: m.imdisplayname || null,
    from: mriOf(m.from),
    text: TEXT_TYPES.has(type) ? (/html/i.test(type) ? htmlToText(content) : content.trim()) : "",
  };
}
const byTime = (a, b) => Date.parse(a.time) - Date.parse(b.time);

const NO_SESSION = "Sessão do Teams ainda não capturada: abra ou recarregue o Teams Web.";
const MESSAGES_QS = "view=msnp24Equivalent%7CsupportsMessageProperties&startTime=1";
const messagesPath = (chatId, pageSize) => `/${encodeURIComponent(chatId)}/messages?${MESSAGES_QS}&pageSize=${pageSize}`;
const selfChatUrl = (s) => `${s.base}/${encodeURIComponent(SELF_CHAT)}/messages`;
const describeError = (res) =>
  res.status === 401 || res.status === 403
    ? `Sessão do Teams expirada (HTTP ${res.status}). Interaja com o Teams ou recarregue a aba para renová-la.`
    : res.error;

// GET relativo à base das conversas (".../v1/users/ME/conversations").
async function apiGet(path) {
  const s = await getSession();
  if (!s) throw new Error(NO_SESSION);
  const res = await inPage(pageGet, [s.base + path, s.headers]);
  if (!res.ok) throw new Error(describeError(res));
  return res.data;
}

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
    const data = await apiGet(messagesPath(SELF_CHAT, 30));

    const { prefix } = await getSettings();
    const st = await readState();
    const seen = new Set(st.seenIds);
    const sent = new Set(st.sentClientIds);
    let found = 0;

    const msgs = (data.messages || [])
      .map(normalizeMessage)
      .filter((m) => m.text && !m.deleted)
      .sort(byTime);

    for (const m of msgs) {
      // No chat consigo mesmo, todo remetente é você: guarda nome e ID.
      if (m.displayName) st.displayName = m.displayName;
      if (m.from) st.myMri = m.from;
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

// ============================================================ leitura de outros chats (somente leitura)

const CHAT_LIST_QS =
  "view=msnp24Equivalent&startTime=1&targetType=Passport%7CSkype%7CLync%7CThread%7CAgent%7CShortCircuit%7CPSTN%7CFlxt%7CNotificationStream%7CModernBots%7CsecureThreads%7CInteropBots";
const clamp = (n, min, max, dflt) => Math.min(max, Math.max(min, Number.isFinite(+n) && n !== null ? Math.trunc(+n) : dflt));

function chatKind(c) {
  const id = String(c.id);
  const threadType = String(c.threadProperties?.threadType || "").toLowerCase();
  if (id === SELF_CHAT) return "consigo mesmo";
  if (id.startsWith("8:") || id.endsWith("@unq.gbl.spaces")) return "1:1";
  if (threadType.includes("meeting")) return "reunião";
  if (threadType === "space" || threadType === "topic") return "canal";
  return "grupo";
}

async function listChats(limit) {
  const st = await readState();
  const data = await apiGet(`?${CHAT_LIST_QS}&pageSize=${Math.min(limit * 2, 100)}`);
  const chats = (data.conversations || [])
    // "48:*" são fluxos do sistema (notificações, chamadas...), exceto o próprio 48:notes.
    .filter((c) => c.id && (!String(c.id).startsWith("48:") || c.id === SELF_CHAT))
    .map((c) => {
      const lm = c.lastMessage || {};
      const lastFromMe = !!st.myMri && mriOf(lm.from) === st.myMri;
      return {
        id: String(c.id),
        kind: chatKind(c),
        name: c.threadProperties?.topic || (c.id === SELF_CHAT ? "Chat consigo mesmo" : !lastFromMe && lm.imdisplayname) || null,
        lastActivity: c.properties?.lastimreceivedtime || lm.composetime || null,
        lastMessage: lm.content ? { from: lastFromMe ? "você" : lm.imdisplayname || null, preview: normalizeMessage(lm).text.slice(0, 100) } : null,
      };
    })
    .sort((a, b) => Date.parse(b.lastActivity || 0) - Date.parse(a.lastActivity || 0))
    .slice(0, limit);

  // Chats 1:1 não trazem o nome da outra pessoa: procura nas últimas mensagens.
  await Promise.all(
    chats
      .filter((c) => !c.name)
      .map(async (c) => {
        try {
          const d = await apiGet(messagesPath(c.id, 20));
          const other = (d.messages || []).find((m) => m.imdisplayname && mriOf(m.from) !== st.myMri);
          if (other) c.name = other.imdisplayname;
        } catch {}
      })
  );
  return chats;
}

const looksLikeChatId = (s) => /^(19|8|48|28):/.test(s);

async function readChat(chat, limit) {
  const st = await readState();
  let chatId = chat;
  let name = null;

  if (!looksLikeChatId(chat)) {
    const needle = chat.toLowerCase();
    const chats = await listChats(50);
    const matches = chats.filter((c) => c.name && c.name.toLowerCase().includes(needle));
    const exact = matches.filter((c) => c.name.toLowerCase() === needle);
    const pick = exact.length === 1 ? exact : matches;
    if (!pick.length) throw new Error(`Nenhum chat recente com "${chat}" no nome. Use teams_list_chats para ver os IDs.`);
    if (pick.length > 1)
      throw new Error(`Mais de um chat combina com "${chat}": ${pick.map((c) => `${c.name} (${c.kind}, id ${c.id})`).join("; ")}. Passe o ID.`);
    chatId = pick[0].id;
    name = pick[0].name;
  }

  // Pede um pouco a mais: mensagens de sistema são descartadas.
  const d = await apiGet(messagesPath(chatId, Math.min(limit + 20, 200)));
  const messages = (d.messages || [])
    .map(normalizeMessage)
    .filter((m) => m.text && !m.deleted)
    .sort(byTime)
    .slice(-limit)
    .map((m) => ({ id: m.id, time: m.time, from: st.myMri && m.from === st.myMri ? "você" : m.displayName || m.from, text: m.text }));
  return { chatId, name, messages };
}

async function handleRead({ op, chat, limit }) {
  if (op === "list_chats") return listChats(clamp(limit, 1, 50, 20));
  if (op === "read_chat") {
    if (!chat || typeof chat !== "string") throw new Error("Informe o chat (nome ou ID).");
    return readChat(chat.trim(), clamp(limit, 1, 200, 5));
  }
  throw new Error(`Operação de leitura desconhecida: ${op}`);
}

// ============================================================ envio (sempre e só no chat consigo mesmo)

const escapeHtml = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const toHtml = (text) =>
  text
    .split(/\n{2,}/)
    .map((p) => `<p>${escapeHtml(p).replace(/\n/g, "<br>")}</p>`)
    .join("");

async function sendToSelfChat(text) {
  const s = await getSession();
  if (!s) throw new Error(NO_SESSION);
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
    if (msg.type === "read") {
      handleRead(msg).then(
        (data) => wsSend({ type: "read-result", requestId: msg.requestId, ok: true, data }),
        (err) => wsSend({ type: "read-result", requestId: msg.requestId, ok: false, error: err.message })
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

function wsSend(obj) {
  if (ws?.readyState === WebSocket.OPEN) ws.send(JSON.stringify(obj));
}
const reply = (requestId, ok, error) => wsSend({ type: "sent", requestId, ok, error });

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
