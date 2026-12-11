const $ = (id) => document.getElementById(id);
const out = (data) => {
  $("out").hidden = false;
  $("out").textContent = typeof data === "string" ? data : JSON.stringify(data, null, 2);
};
const ago = (t) => {
  if (!t) return "";
  const s = Math.round((Date.now() - t) / 1000);
  return s < 60 ? `há ${s}s` : `há ${Math.round(s / 60)} min`;
};
const set = (id, text, cls, title = "") => {
  $(id).textContent = text;
  $(id).className = cls;
  $(id).title = title;
};

async function refresh() {
  const s = await chrome.runtime.sendMessage({ type: "popup-status" });

  set("bridge", s.bridge, s.bridge === "conectado" ? "ok" : "bad");
  set(
    "session",
    s.session ? `capturada ${ago(s.session.capturedAt)}` : "não capturada: recarregue o Teams",
    s.session ? "ok" : "bad"
  );
  const p = s.lastPoll;
  if (!p.at) set("poll", "ainda não", "warn");
  else if (p.ok) set("poll", `ok ${ago(p.at)}${p.found ? ` · ${p.found} nova(s)` : ""}`, "ok");
  else set("poll", `erro ${ago(p.at)}`, "bad", p.error);
  set("queued", s.queued ? `${s.queued} esperando o servidor` : "0", s.queued ? "warn" : "");

  if (document.activeElement?.tagName !== "INPUT") {
    $("prefix").value = s.settings.prefix;
    $("port").value = s.settings.port;
  }
  return s;
}

$("save").onclick = async () => {
  await chrome.storage.local.set({ prefix: $("prefix").value, port: Number($("port").value) || 47821 });
  refresh();
};

$("reconnect").onclick = async () => {
  await chrome.runtime.sendMessage({ type: "reconnect" });
  setTimeout(refresh, 500);
};

$("pollNow").onclick = async () => {
  out(await chrome.runtime.sendMessage({ type: "poll-now" }));
  refresh();
};

// Mostra só os NOMES dos cabeçalhos capturados, nunca os valores.
$("details").onclick = async () => {
  const s = await refresh();
  out({ session: s.session, lastPoll: s.lastPoll, bridge: s.bridge, queued: s.queued });
};

refresh();
setInterval(refresh, 2000);
