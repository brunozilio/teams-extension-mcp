// Content script do Teams Web: só acorda o service worker e dispara a leitura
// periódica. Toda a conversa com a API do Teams acontece no background.js.
(() => {
  if (window.__teamsInboxLoaded) return;
  window.__teamsInboxLoaded = true;
  const tick = () => chrome.runtime.sendMessage({ type: "tick" }).catch(() => {});
  tick();
  setInterval(tick, 5000);
})();
