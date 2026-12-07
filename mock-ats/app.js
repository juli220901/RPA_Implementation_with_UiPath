// Shared state of the mock job board + ATS. Everything is stored in the browser's
// localStorage, so a published posting and all status changes survive page reloads.
// "Reset demo data" restores the seed from data.js.
(function () {
  const KEY = "musterAts.v1";

  function seedState() {
    return {
      postings: [],
      nextPostingNo: 412,
      applications: JSON.parse(JSON.stringify(window.SEED_APPLICATIONS || [])),
      log: [],
    };
  }

  function load() {
    try {
      const raw = localStorage.getItem(KEY);
      if (raw) return JSON.parse(raw);
    } catch (e) { /* fall through to seed */ }
    const s = seedState();
    save(s);
    return s;
  }

  function save(s) {
    localStorage.setItem(KEY, JSON.stringify(s));
  }

  function reset() {
    const s = seedState();
    save(s);
    return s;
  }

  function now() {
    const d = new Date();
    const p = (n) => String(n).padStart(2, "0");
    return `${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
  }

  function addLog(s, text) {
    s.log.unshift({ time: now(), text });
    s.log = s.log.slice(0, 50);
  }

  function escapeHtml(v) {
    return String(v).replace(/[&<>"']/g, (c) => (
      { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]
    ));
  }

  function toast(text) {
    let el = document.getElementById("toast");
    if (!el) {
      el = document.createElement("div");
      el.id = "toast";
      document.body.appendChild(el);
    }
    el.textContent = text;
    el.classList.add("show");
    clearTimeout(el._t);
    el._t = setTimeout(() => el.classList.remove("show"), 2200);
  }

  function renderLog(s) {
    const ul = document.getElementById("activity-log");
    if (!ul) return;
    ul.innerHTML = s.log.length
      ? s.log.map((l) => `<li><span class="time">${l.time}</span>${escapeHtml(l.text)}</li>`).join("")
      : '<li class="muted">No activity yet.</li>';
  }

  window.Ats = { load, save, reset, addLog, escapeHtml, toast, renderLog };
})();
