import shutil
import subprocess
from pathlib import Path

import pytest

HTML = Path(__file__).resolve().parents[1] / "excel_to_xml.html"
NODE = shutil.which("node") or "/exec-daemon/node"


def _helpers() -> str:
    text = HTML.read_text(encoding="utf-8")
    start = text.index("/* __PURE_START__ */")
    end = text.index("/* __PURE_END__ */")
    return text[start:end]


def _run_js(script: str) -> str:
    if not Path(NODE).exists() and shutil.which("node") is None:
        pytest.skip("node is not available")
    completed = subprocess.run(
        [NODE, "-e", script],
        check=False,
        capture_output=True,
        text=True,
    )
    if completed.returncode != 0:
        raise AssertionError(completed.stderr or completed.stdout)
    return completed.stdout


def test_api_url_normalization_and_error_text():
    helpers = _helpers()
    script = f"""
{helpers}
const origin = "https://epd-service-production.up.railway.app";
globalThis.window = {{ location: {{ origin, protocol: "https:" }} }};

const cases = [
  ["  example.com/excel/ ", "https://example.com"],
  ["example.com/excel", "https://example.com"],
  ["https://host/excel/", "https://host"],
  ["HTTPS://Host/EXCEL", "https://Host"],
  ["http://127.0.0.1:8000/", "http://127.0.0.1:8000"],
  ["http://127.0.0.1:8000/excel", "http://127.0.0.1:8000"],
  ["  https://host/foo/ ", "https://host/foo"],
  ["//cdn.example/excel", "https://cdn.example"],
  ["", origin],
  ["   ", origin],
];
for (const [raw, expected] of cases) {{
  const actual = normalizeApiBase(raw);
  if (actual !== expected) {{
    console.error("normalize", JSON.stringify(raw), "=>", actual, "expected", expected);
    process.exit(1);
  }}
}}

const httpError = formatHttpError(400, "Bad Request", JSON.stringify({{
  detail: "В файле нет листа «1. Поручение». Доступные листы: «Договор-заявка Образец-линия»"
}}));
if (!httpError.includes("HTTP 400") || !httpError.includes("Договор-заявка Образец-линия")) {{
  console.error(httpError);
  process.exit(1);
}}
if (httpError.includes("{{")) {{
  console.error("error still contains raw JSON", httpError);
  process.exit(1);
}}

const plain = formatHttpError(500, "Internal Server Error", "Internal Server Error");
if (plain !== "HTTP 500 Internal Server Error: Internal Server Error") {{
  console.error(plain);
  process.exit(1);
}}

const list = formatHttpError(422, "Unprocessable Entity", JSON.stringify({{
  detail: [{{ msg: "Field required" }}, {{ msg: "value is not a valid date" }}]
}}));
if (!list.includes("Field required") || !list.includes("value is not a valid date")) {{
  console.error(list);
  process.exit(1);
}}

const network = errorFromThrown(new TypeError("Load failed"));
if (network === "Load failed" || network.indexOf("TypeError") === 0) {{
  console.error(network);
  process.exit(1);
}}
if (!network.includes("Load failed") || !network.includes("Не удалось выполнить запрос")) {{
  console.error(network);
  process.exit(1);
}}
if (!network.includes(origin)) {{
  console.error(network);
  process.exit(1);
}}

globalThis.window = {{ location: {{ origin: "null", protocol: "file:" }} }};
if (pageOrigin() !== "http://127.0.0.1:8000") {{
  console.error(pageOrigin());
  process.exit(1);
}}
console.log("ok");
"""
    assert _run_js(script).strip() == "ok"


def test_page_does_not_hardcode_localhost_as_the_api_value():
    html = HTML.read_text(encoding="utf-8")
    assert 'value="http://127.0.0.1:8000"' not in html
    assert "window.location.origin" in html
    assert "normalizeApiBase" in html
    assert "formatHttpError" in html
    assert 'accept=".xls,.xlsx,.xlsm"' in html
