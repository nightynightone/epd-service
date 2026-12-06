(function () {
  const page = location.pathname.indexOf("/client") === 0 ? "/client" : "/intake";

  const style = document.createElement("style");
  style.textContent = [
    ".feedback-backdrop{position:fixed;inset:0;background:rgba(20,24,33,.45);display:none;align-items:flex-start;justify-content:center;z-index:30;padding:1.2rem 1rem;overflow:auto}",
    ".feedback-backdrop.open{display:flex}",
    ".feedback-dialog{background:#fff;color:#1c1c1c;border-radius:12px;max-width:520px;width:100%;padding:1rem 1.1rem 1.1rem;box-shadow:0 12px 40px rgba(0,0,0,.18)}",
    ".feedback-dialog h2{font-size:1.1rem;margin:0 0 .4rem}",
    ".feedback-dialog .hint{color:#5c6570;font-size:.9rem;margin:.2rem 0 .6rem}",
    ".feedback-dialog textarea{min-height:7rem}",
    ".feedback-dialog .actions{margin-top:.8rem}"
  ].join("");
  document.head.appendChild(style);

  const backdrop = document.createElement("div");
  backdrop.className = "feedback-backdrop";
  backdrop.innerHTML = [
    '<div class="feedback-dialog" role="dialog" aria-modal="true" aria-labelledby="feedback-title">',
    '<h2 id="feedback-title">Сообщить о проблеме</h2>',
    '<p class="hint">Опишите, что пошло не так и что вы ожидали. Задача создаётся в GitHub.</p>',
    '<label for="feedback-text">Что пошло не так и что вы ожидали</label>',
    '<textarea id="feedback-text" maxlength="5000"></textarea>',
    '<div class="actions">',
    '<button id="feedback-send" type="button">Отправить</button>',
    '<button id="feedback-close" class="secondary" type="button">Закрыть</button>',
    '</div>',
    '<div id="feedback-result"></div>',
    '</div>'
  ].join("");
  document.body.appendChild(backdrop);

  const dialog = backdrop.querySelector(".feedback-dialog");
  const textBox = backdrop.querySelector("#feedback-text");
  const result = backdrop.querySelector("#feedback-result");

  function openDialog() {
    result.textContent = "";
    result.className = "";
    backdrop.classList.add("open");
    textBox.focus();
  }

  function closeDialog() {
    backdrop.classList.remove("open");
  }

  let fieldReport = null;

  function openFor(report) {
    fieldReport = report || null;
    openDialog();
  }

  window.epdOpenFeedback = openFor;

  document.querySelectorAll("[data-feedback]").forEach((button) => {
    button.addEventListener("click", () => openFor(null));
  });
  backdrop.querySelector("#feedback-close").addEventListener("click", closeDialog);
  backdrop.addEventListener("click", (event) => {
    if (event.target === backdrop) closeDialog();
  });
  dialog.addEventListener("click", (event) => event.stopPropagation());
  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && backdrop.classList.contains("open")) closeDialog();
  });

  function fieldCodes() {
    const found = [];
    function add(code) {
      if (/^[a-z][a-z0-9_.]{0,80}$/.test(code) && found.indexOf(code) === -1) found.push(code);
    }
    document.querySelectorAll("[data-field-key]").forEach((node) => add(node.getAttribute("data-field-key") || ""));
    const missing = document.getElementById("missing");
    const source = missing ? missing.textContent : "";
    const pattern = /\(([a-z][a-z0-9_.]{0,80})\)/g;
    let match = pattern.exec(source);
    while (match) {
      add(match[1]);
      match = pattern.exec(source);
    }
    return found.join(",");
  }

  async function readError(response) {
    const raw = await response.text();
    try {
      const data = JSON.parse(raw);
      if (typeof data.detail === "string") return data.detail;
    } catch (e) {}
    return raw || ("HTTP " + response.status);
  }

  backdrop.querySelector("#feedback-send").addEventListener("click", async () => {
    const text = textBox.value.trim();
    if (!text) {
      result.className = "err";
      result.textContent = "Опишите, что пошло не так и что вы ожидали.";
      return;
    }
    const button = backdrop.querySelector("#feedback-send");
    button.disabled = true;
    result.className = "";
    result.textContent = "Отправляю…";
    const body = new FormData();
    body.append("page", page);
    body.append("text", text);
    body.append("fields", fieldReport && fieldReport.code ? fieldReport.code : fieldCodes());
    if (fieldReport && fieldReport.name) body.append("field_name", fieldReport.name);
    if (fieldReport && fieldReport.source) body.append("source", fieldReport.source);
    try {
      const response = await fetch("/feedback", { method: "POST", body });
      if (!response.ok) throw new Error(await readError(response));
      const data = await response.json();
      result.className = "ok";
      result.textContent = "";
      result.appendChild(document.createTextNode("Спасибо, задача #" + data.number + " создана. "));
      if (data.url) {
        const link = document.createElement("a");
        link.href = data.url;
        link.target = "_blank";
        link.rel = "noopener";
        link.textContent = "Открыть задачу #" + data.number;
        result.appendChild(link);
      }
      textBox.value = "";
    } catch (error) {
      result.className = "err";
      result.textContent = error.message || String(error);
    } finally {
      button.disabled = false;
    }
  });
})();
