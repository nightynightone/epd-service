/* Page version, a notice when the server has moved on, and a browser draft of the form. */
(function () {
  var PAGE_COMMIT = "";
  var CHECK_MS = 3 * 60 * 1000;
  var DRAFT_KEY = "epd-draft:" + location.pathname;
  var pendingRestore = false;

  var style = document.createElement("style");
  style.textContent = [
    "footer.epd-version { max-width: 1180px; margin: 0 auto; padding: 0.2rem 1rem 1.4rem; color: #8b939e; font-size: 0.78rem; }",
    "#epd-version-banner { position: sticky; top: 0; z-index: 40; background: #fff4d6; color: #6b4a00; border-bottom: 1px solid #e6c56e; padding: 0.75rem 1rem; }",
    "#epd-version-banner p { margin: 0.2rem 0; }",
    "#epd-version-banner button { margin-top: 0.45rem; background: #8a5a00; }",
    ".field-highlight { outline: 2px solid #b7791f; background: #fff8e8; }",
    "button.missing-jump { display: block; width: auto; margin: 0.3rem 0 0; background: #fff; color: #9b1c1c; border: 1px solid #e7b4ae; text-align: left; }"
  ].join("\n");
  document.head.appendChild(style);

  function readDraft() {
    try {
      return JSON.parse(localStorage.getItem(DRAFT_KEY) || "{}");
    } catch (e) {
      return {};
    }
  }

  function fieldId(node) {
    if (!node || node.disabled && node.type === "hidden") return "";
    var type = (node.type || "").toLowerCase();
    if (type === "password" || type === "file" || type === "button" || type === "submit") return "";
    return node.dataset.fieldKey || node.id || node.name || "";
  }

  function saveDraft() {
    var fields = {};
    document.querySelectorAll("input, textarea, select").forEach(function (node) {
      var id = fieldId(node);
      if (!id) return;
      fields[id] = node.value;
    });
    try {
      localStorage.setItem(DRAFT_KEY, JSON.stringify(fields));
    } catch (e) {}
  }

  function applyDraft(root) {
    var fields = readDraft();
    (root || document).querySelectorAll("input, textarea, select").forEach(function (node) {
      var id = fieldId(node);
      if (!id || !Object.prototype.hasOwnProperty.call(fields, id)) return;
      if (document.activeElement === node) return;
      node.value = fields[id];
    });
  }

  window.epdRestoreDraft = function () {
    if (!pendingRestore) return;
    pendingRestore = false;
    var form = document.getElementById("form");
    applyDraft(form || document);
  };

  window.epdFocusField = function (key) {
    if (!key) return false;
    var node = document.querySelector('[data-field-key="' + String(key).replace(/"/g, "") + '"]');
    if (!node) return false;
    var details = node.closest("details");
    if (details) details.open = true;
    node.scrollIntoView({ block: "center" });
    try { node.focus({ preventScroll: true }); } catch (e) { node.focus(); }
    node.classList.add("field-highlight");
    window.setTimeout(function () { node.classList.remove("field-highlight"); }, 2500);
    return true;
  };

  function paintFooter(data) {
    var footer = document.querySelector("footer.epd-version");
    if (!footer) {
      footer = document.createElement("footer");
      footer.className = "epd-version";
      document.body.appendChild(footer);
    }
    footer.textContent = "Версия " + data.version + " · " + data.commit + " · " + data.built_at;
  }

  function showBanner() {
    if (document.getElementById("epd-version-banner")) return;
    var banner = document.createElement("div");
    banner.id = "epd-version-banner";
    banner.innerHTML = ""
      + "<p><strong>Вышла новая версия.</strong> Обновите страницу.</p>"
      + "<p>Поля, которые вы ввели на этой вкладке, записаны в браузере и появятся снова. "
      + "Выбранный файл нужно указать заново. Рейс в памяти сервера при выкладке стирается, "
      + "документы придётся собрать ещё раз.</p>";
    var button = document.createElement("button");
    button.type = "button";
    button.textContent = "Обновить страницу";
    button.addEventListener("click", function () { location.reload(); });
    banner.appendChild(button);
    document.body.insertBefore(banner, document.body.firstChild);
  }

  function noteCommit(data) {
    if (!data) return;
    if (!PAGE_COMMIT) {
      PAGE_COMMIT = data.commit || "";
      paintFooter(data);
    }
    if (!data.commit || data.commit === "неизвестно" || !PAGE_COMMIT || PAGE_COMMIT === "неизвестно") return;
    if (data.commit !== PAGE_COMMIT) showBanner();
  }

  window.epdCheckVersion = function () {
    return fetch("/version", { cache: "no-store" })
      .then(function (response) { return response.ok ? response.json() : null; })
      .then(function (data) { if (data) noteCommit(data); })
      .catch(function () {});
  };

  document.addEventListener("input", saveDraft);
  document.addEventListener("change", saveDraft);
  document.addEventListener("click", function (event) {
    var button = event.target && event.target.closest ? event.target.closest("button") : null;
    if (button) window.epdCheckVersion();
  });
  window.setInterval(window.epdCheckVersion, CHECK_MS);

  if (readDraft() && Object.keys(readDraft()).length) pendingRestore = true;
  applyDraft(document);
  window.epdCheckVersion();
})();
