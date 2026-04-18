import json
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse

from logic_core import process_section1, process_section2, process_section3_rows, save_section4_rows


HTML_PAGE = """<!doctype html>
<html lang="th">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Thai Replace App</title>
  <style>
    body { font-family: sans-serif; margin: 0; padding: 16px; background: #fafafa; }
    h1 { margin: 0 0 16px; font-size: 22px; }
    h2 { margin: 0 0 10px; font-size: 18px; }
    .section { background: #fff; border-radius: 10px; padding: 12px; margin-bottom: 14px; border: 1px solid #ddd; }
    textarea { width: 100%; min-height: 120px; box-sizing: border-box; font-family: monospace; margin-bottom: 8px; }
    button { margin: 4px 6px 8px 0; padding: 7px 12px; border: 1px solid #bbb; border-radius: 8px; background: #f3f3f3; }
    .row { display: flex; gap: 8px; margin-bottom: 6px; }
    .row input { flex: 1; padding: 7px; }
    .grid-title { margin: 8px 0; font-size: 14px; color: #444; }
    .result-box { white-space: pre-wrap; border: 1px solid #ddd; padding: 8px; border-radius: 8px; min-height: 44px; background: #fcfcfc; }
    .small { color: #666; font-size: 13px; }
    table { width: 100%; border-collapse: collapse; margin-top: 8px; }
    th, td { border: 1px solid #ddd; padding: 6px; text-align: left; vertical-align: top; }
  </style>
</head>
<body>
  <h1>แอปแทนคำ (โหมดไม่พึ่ง Excel)</h1>

  <div class="section">
    <h2>Section 1: ต้นฉบับ + แทนคำจาก vocab.json</h2>
    <textarea id="sec1Input" placeholder="วางต้นฉบับ"></textarea>
    <div>
      <button onclick="runSection1()">ประมวลผล</button>
      <button onclick="copyText('sec1Output')">คัดลอกผลลัพธ์</button>
    </div>
    <textarea id="sec1Output" readonly placeholder="ผลลัพธ์ (คงการจัดบรรทัด)"></textarea>
    <div id="sec1Meta" class="small"></div>
  </div>

  <div class="section">
    <h2>Section 2: แทนคำจาก แทนคำ.json + คัดแยกคำศัพท์</h2>
    <textarea id="sec2Input" placeholder="วางเนื้อหาภาษาไทย"></textarea>
    <div>
      <button onclick="runSection2()">ประมวลผล</button>
      <button onclick="copyText('sec2Output')">คัดลอกผลลัพธ์</button>
    </div>
    <textarea id="sec2Output" readonly placeholder="ผลหลังแทนคำ"></textarea>
    <div id="sec2Report" class="result-box"></div>
    <div class="grid-title">รายการคำศัพท์ที่คัดจาก section 2 (3 คอลัมน์แรก)</div>
    <div id="sec2Rows"></div>
  </div>

  <div class="section">
    <h2>Section 3: ตรวจ/แทนไทยเป็นจีน + ไฮไลท์ตามกฎเดิม</h2>
    <div class="small">ตารางชุดที่มาจาก section 2</div>
    <div id="sec3AutoRows"></div>
    <div class="small" style="margin-top:8px;">ตารางกรอกเอง (3 คอลัมน์)</div>
    <div id="sec3ManualRows"></div>
    <button onclick="addManualRow()">+ เพิ่มแถวกรอกเอง</button>
    <div>
      <button onclick="runSection3()">ประมวลผล Section 3</button>
    </div>
    <div id="sec3Result"></div>
  </div>

  <div class="section">
    <h2>Section 4: เตรียมบันทึก vocab.json</h2>
    <div class="small">จะแสดงผล 3 คอลัมน์ แต่ตอนบันทึกลง vocab.json จะเก็บเฉพาะคอลัมน์ A/B</div>
    <div id="sec4Rows"></div>
    <button onclick="saveSection4()">บันทึกลง vocab.json</button>
    <div id="sec4Summary" class="result-box"></div>
  </div>

<script>
let sec2ExtractedRows = [];
let sec3ProcessedRows = [];

function esc(s) {
  return (s || "").replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
}

async function postJson(url, data) {
  const resp = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(data || {})
  });
  if (!resp.ok) throw new Error(await resp.text());
  return await resp.json();
}

async function runSection1() {
  const sourceText = document.getElementById("sec1Input").value;
  const data = await postJson("/api/section1", { source_text: sourceText });
  document.getElementById("sec1Output").value = data.output_text || "";
  document.getElementById("sec1Meta").textContent = "แทนคำจาก vocab: " + (data.replaced_count || 0) + " จุด";
}

function renderRowsAsInputs(containerId, rows) {
  const el = document.getElementById(containerId);
  if (!rows.length) {
    el.innerHTML = '<div class="small">ไม่มีข้อมูล</div>';
    return;
  }
  let html = '<table><thead><tr><th>A</th><th>B</th><th>C (พินอิน)</th></tr></thead><tbody>';
  rows.forEach((r, idx) => {
    html += "<tr>";
    html += `<td><input data-kind="${containerId}" data-col="a" data-idx="${idx}" value="${esc(r.col_a)}"></td>`;
    html += `<td><input data-kind="${containerId}" data-col="b" data-idx="${idx}" value="${esc(r.col_b)}"></td>`;
    html += `<td><input data-kind="${containerId}" data-col="c" data-idx="${idx}" value="${esc(r.col_c)}"></td>`;
    html += "</tr>";
  });
  html += "</tbody></table>";
  el.innerHTML = html;
}

function readRowsFromInputs(containerId) {
  const rows = [];
  const aInputs = Array.from(document.querySelectorAll(`input[data-kind="${containerId}"][data-col="a"]`));
  aInputs.forEach((a) => {
    const idx = a.getAttribute("data-idx");
    const b = document.querySelector(`input[data-kind="${containerId}"][data-col="b"][data-idx="${idx}"]`);
    const c = document.querySelector(`input[data-kind="${containerId}"][data-col="c"][data-idx="${idx}"]`);
    rows.push({
      col_a: a.value || "",
      col_b: b ? b.value : "",
      col_c: c ? c.value : ""
    });
  });
  return rows;
}

async function runSection2() {
  const text = document.getElementById("sec2Input").value;
  const data = await postJson("/api/section2", { text: text });
  document.getElementById("sec2Output").value = data.output_text || "";
  document.getElementById("sec2Report").textContent = (data.report || []).join("\\n");
  sec2ExtractedRows = data.extracted_rows || [];
  renderRowsAsInputs("sec2Rows", sec2ExtractedRows);
  renderRowsAsInputs("sec3AutoRows", sec2ExtractedRows);
}

function addManualRow() {
  const current = readRowsFromInputs("sec3ManualRows");
  current.push({ col_a: "", col_b: "", col_c: "" });
  renderRowsAsInputs("sec3ManualRows", current);
}

function renderSection3Result(rows) {
  const el = document.getElementById("sec3Result");
  if (!rows.length) {
    el.innerHTML = '<div class="small">ไม่มีข้อมูลผลลัพธ์</div>';
    return;
  }
  let html = '<table><thead><tr><th>A เดิม</th><th>B แปล</th><th>C พินอิน</th><th>A หลังแทน</th><th>สถานะ</th></tr></thead><tbody>';
  rows.forEach((r) => {
    const style = r.status_color ? ` style="background:${r.status_color}"` : "";
    html += `<tr${style}><td>${esc(r.col_a)}</td><td>${esc(r.col_b)}</td><td>${esc(r.col_c)}</td><td>${esc(r.replaced_a)}</td><td>${esc(r.status_text)}</td></tr>`;
  });
  html += "</tbody></table>";
  el.innerHTML = html;
}

async function runSection3() {
  const sourceText = document.getElementById("sec1Input").value;
  const autoRows = readRowsFromInputs("sec3AutoRows");
  const manualRows = readRowsFromInputs("sec3ManualRows");
  const rows = autoRows.concat(manualRows);
  const data = await postJson("/api/section3", { rows: rows, source_text: sourceText });
  sec3ProcessedRows = data.rows || [];
  renderSection3Result(sec3ProcessedRows);
  renderRowsAsInputs("sec4Rows", sec3ProcessedRows.map((r) => ({ col_a: r.replaced_a || r.col_a, col_b: r.col_b, col_c: r.col_c })));
}

async function saveSection4() {
  const rows = readRowsFromInputs("sec4Rows");
  const data = await postJson("/api/section4/save", { rows: rows });
  const lines = [
    "เพิ่มใหม่: " + (data.inserted || 0),
    "ซ้ำ: " + (data.duplicates || 0),
    "ขัดแย้ง: " + (data.conflicts || 0),
    "ไม่ผ่านตรวจ: " + (data.invalid || 0)
  ];
  document.getElementById("sec4Summary").textContent = lines.join("\\n");
}

async function copyText(textareaId) {
  const text = document.getElementById(textareaId).value || "";
  await navigator.clipboard.writeText(text);
}

addManualRow();
</script>
</body>
</html>
"""


class AppHandler(BaseHTTPRequestHandler):
    def _send_json(self, payload, status=200):
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_html(self, html, status=200):
        body = html.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _read_json(self):
        content_len = int(self.headers.get("Content-Length", "0"))
        raw = self.rfile.read(content_len) if content_len > 0 else b"{}"
        if not raw:
            return {}
        return json.loads(raw.decode("utf-8"))

    def do_GET(self):
        path = urlparse(self.path).path
        if path == "/":
            self._send_html(HTML_PAGE)
            return
        self.send_error(404, "Not Found")

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            payload = self._read_json()
            if path == "/api/section1":
                result = process_section1(payload.get("source_text", ""))
                self._send_json(result)
                return
            if path == "/api/section2":
                result = process_section2(payload.get("text", ""))
                self._send_json(result)
                return
            if path == "/api/section3":
                rows = payload.get("rows", [])
                source_text = payload.get("source_text", "")
                result_rows = process_section3_rows(rows, source_text)
                self._send_json({"rows": result_rows})
                return
            if path == "/api/section4/save":
                rows = payload.get("rows", [])
                result = save_section4_rows(rows)
                self._send_json(result)
                return
            self.send_error(404, "Not Found")
        except Exception as e:
            self._send_json({"error": str(e)}, status=500)


def run(host="0.0.0.0", port=8787):
    server = ThreadingHTTPServer((host, port), AppHandler)
    print(f"Server running at http://{host}:{port}")
    server.serve_forever()


if __name__ == "__main__":
    run()
