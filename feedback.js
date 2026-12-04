(function () {
  const page = location.pathname.indexOf("/client") === 0 ? "/client" : "/intake";
  const fileIds = page === "/client"
    ? ["source-file"]
    : ["order-file", "carrier-file", "driver-file"];

  const style = document.createElement("style");
  style.textContent = [
    ".feedback-backdrop{position:fixed;inset:0;background:rgba(20,24,33,.45);display:none;align-items:flex-start;justify-content:center;z-index:30;padding:1.2rem 1rem;overflow:auto}",
    ".feedback-backdrop.open{display:flex}",
    ".feedback-dialog{background:#fff;color:#1c1c1c;border-radius:12px;max-width:520px;width:100%;padding:1rem 1.1rem 1.1rem;box-shadow:0 12px 40px rgba(0,0,0,.18)}",
    ".feedback-dialog h2{font-size:1.1rem;margin:0 0 .4rem}",
    ".feedback-dialog .hint{color:#5c6570;font-size:.9rem;margin:.2rem 0 .6rem}",
    ".feedback-dialog textarea{min-height:7rem}",
    ".feedback-check{display:flex;gap:.5rem;align-items:flex-start;margin:.7rem 0;font-size:.92rem}",
    ".feedback-check input{width:auto;margin-top:.2rem}",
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
    '<label class="feedback-check"><input id="feedback-attach" type="checkbox">приложить загруженные файлы и распознанные данные</label>',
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
  const attachBox = backdrop.querySelector("#feedback-attach");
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

  document.querySelectorAll("[data-feedback]").forEach((button) => {
    button.addEventListener("click", openDialog);
  });
  backdrop.querySelector("#feedback-close").addEventListener("click", closeDialog);
  backdrop.addEventListener("click", (event) => {
    if (event.target === backdrop) closeDialog();
  });
  dialog.addEventListener("click", (event) => event.stopPropagation());
  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && backdrop.classList.contains("open")) closeDialog();
  });

  function problemText() {
    const chunks = [];
    const download = document.getElementById("download-status");
    const status = document.getElementById("status");
    const missing = document.getElementById("missing");
    if (download && download.classList.contains("err")) chunks.push(download.textContent.trim());
    if (status && status.classList.contains("err")) chunks.push(status.textContent.trim());
    if (missing && missing.textContent.trim()) chunks.push(missing.textContent.trim());
    const remembered = (window.epdLastProblem || "").trim();
    const success = download && download.classList.contains("ok");
    if (!success && remembered && chunks.indexOf(remembered) === -1) chunks.push(remembered);
    return chunks.filter(Boolean).join("\n\n");
  }

  function reviewSnapshot() {
    try {
      if (page === "/client" && typeof payload === "function") return payload();
      if (typeof payloadFromForm === "function") return payloadFromForm();
    } catch (error) {
      return { snapshot_error: String(error && error.message || error) };
    }
    return null;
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
    body.append("error", problemText());
    const attach = attachBox.checked;
    body.append("attach", attach ? "true" : "false");
    if (attach) {
      const snapshot = reviewSnapshot();
      if (snapshot) body.append("review", JSON.stringify(snapshot));
      fileIds.forEach((id) => {
        const input = document.getElementById(id);
        const file = input && input.files && input.files[0];
        if (file) body.append("files", file, file.name);
      });
    }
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
      attachBox.checked = false;
    } catch (error) {
      result.className = "err";
      result.textContent = error.message || String(error);
    } finally {
      button.disabled = false;
    }
  });
})();
