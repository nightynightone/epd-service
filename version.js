/* Page version and a notice when the server has moved on. */
(function () {
  var PAGE_COMMIT = "";
  var CHECK_MS = 3 * 60 * 1000;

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

  window.epdClearDraft = function () {
    try {
      Object.keys(localStorage).forEach(function (key) {
        if (key.indexOf("epd-draft:") === 0) localStorage.removeItem(key);
      });
    } catch (e) {}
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
      + "<p>Введённые на этой вкладке значения после обновления не восстанавливаются. "
      + "Файл нужно выбрать заново. Рейс в памяти сервера при выкладке стирается, "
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

  document.addEventListener("click", function (event) {
    var button = event.target && event.target.closest ? event.target.closest("button") : null;
    if (button) window.epdCheckVersion();
  });
  window.setInterval(window.epdCheckVersion, CHECK_MS);
  window.epdClearDraft();
  window.epdCheckVersion();
})();
