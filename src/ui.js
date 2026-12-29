const $ = (s) => document.querySelector(s);
const $$ = (s) => [...document.querySelectorAll(s)];
const esc = (value) =>
  String(value ?? "").replace(
    /[&<>"']/g,
    (c) => ({ "<": "&lt;", ">": "&gt;", "&": "&amp;", '"': "&quot;", "'": "&#39;" })[c],
  );
const bytes = (key) => Uint8Array.from(atob(EXAMPLES[key]), (c) => c.charCodeAt(0));
const decode = (b) => new TextDecoder("utf-8", { fatal: true }).decode(b);
let zh = false;
const t = (en, cn) => (zh ? cn : en);
function translate() {
  $("#notice").hidden = true;
  document.documentElement.lang = t("en", "zh-CN");
  for (const el of $$("[data-zh]")) {
    el.dataset.en ??= el.textContent;
    el.textContent = t(el.dataset.en, el.dataset.zh);
  }
  for (const el of $$("[data-hint]")) {
    el.dataset.tip ??= el.getAttribute("aria-label") || "";
    el.title = t(el.dataset.tip, el.dataset.hint);
    el.setAttribute("aria-label", el.title);
  }
  $("#lang").textContent = t("中文", "EN");
}
function download(filename, content, type = "application/octet-stream") {
  const url = URL.createObjectURL(new Blob([content], { type }));
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}
function csv(rows) {
  return (
    "\ufeff" +
    rows
      .map((row) =>
        row
          .map((value) => {
            let s = String(value ?? "");
            if (typeof value === "string" && /^\s*[=+\-@\t\r]/.test(s)) s = "'" + s;
            return '"' + s.replace(/"/g, '""') + '"';
          })
          .join(","),
      )
      .join("\r\n") +
    "\r\n"
  );
}
let toasting;
function notify(message, bad = false) {
  const el = $("#notice");
  el.textContent = message;
  el.hidden = false;
  el.classList.toggle("bad", bad);
  clearTimeout(toasting);
  toasting = setTimeout(() => (el.hidden = true), bad ? 9500 : 3300);
}
function logoIcon(el) {
  const icon = document.createElement("link");
  icon.rel = "icon";
  icon.href = "data:image/svg+xml," + encodeURIComponent(el.outerHTML);
  document.head.append(icon);
}
function bindButtons(map) {
  for (const [id, fn] of Object.entries(map)) $("#" + id).addEventListener("click", fn);
}
