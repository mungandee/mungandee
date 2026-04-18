import json
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse

from app_core import (
    process_section1,
    process_section2,
    process_section3_rows,
    save_section4_rows,
    search_vocab_entries,
    update_vocab_entry,
    search_replace_rules,
    upsert_replace_rule,
    delete_replace_rule,
)


HTML_PAGE = """<!doctype html>
<html lang=\"th\">
<head>
  <meta charset=\"utf-8\" />
  <meta name=\"viewport\" content=\"width=device-width, initial-scale=1\" />
  <title>Thai Replace Offline</title>
  <style>
    :root {
      --bg: #f2f5f9;
      --surface: #ffffff;
      --line: #d0d7de;
      --text: #1f2328;
      --muted: #5b6470;
      --sec1: #edf9ef;
      --sec2: #fff9e6;
      --sec3: #eaf4ff;
      --sec4: #fdeff5;
      --sec5: #f1edff;
      --sec6: #eafbf9;
      --btn-run: #1565c0;
      --btn-copy: #2e7d32;
      --btn-save: #c62828;
      --btn-add: #6a1b9a;
      --btn-confirm: #ef6c00;
    }
    * { box-sizing: border-box; }
    body { margin: 0; background: linear-gradient(180deg, #f7f9fc 0%, var(--bg) 100%); color: var(--text); font-family: Inter, Segoe UI, Arial, sans-serif; }
    .wrap { max-width: 1180px; margin: 0 auto; padding: 18px 12px 28px; }
    .topbar { position: sticky; top: 0; z-index: 10; padding: 10px 12px; border: 1px solid var(--line); border-radius: 14px; background: rgba(255, 255, 255, 0.88); backdrop-filter: blur(8px); box-shadow: 0 8px 24px rgba(20, 30, 50, 0.08); margin-bottom: 12px; }
    h1 { margin: 0; font-size: 24px; }
    .subtitle { color: var(--muted); font-size: 13px; margin-top: 4px; }

    .section { border: 1px solid var(--line); border-radius: 14px; padding: 14px; margin-bottom: 12px; box-shadow: 0 8px 24px rgba(20, 30, 50, 0.06); }
    .sec1 { background: var(--sec1); }
    .sec2 { background: var(--sec2); }
    .sec3 { background: var(--sec3); }
    .sec4 { background: var(--sec4); }
    .sec5 { background: var(--sec5); }
    .sec6 { background: var(--sec6); }

    .sec-head { display: flex; align-items: center; justify-content: space-between; gap: 8px; margin-bottom: 8px; }
    h2 { margin: 0; font-size: 18px; }
    .badge { padding: 4px 10px; border-radius: 999px; font-size: 12px; font-weight: 700; border: 1px solid transparent; }
    .badge.pending { color: #a85d00; background: #fff3e0; border-color: #ffd7a7; }
    .badge.confirmed { color: #155724; background: #e6f7eb; border-color: #b8e6c6; }

    textarea { width: 100%; min-height: 116px; margin-bottom: 8px; border: 1px solid var(--line); border-radius: 10px; padding: 10px; font-family: ui-monospace, SFMono-Regular, Consolas, monospace; background: #fff; }
    .result-box { white-space: pre-wrap; border: 1px solid var(--line); border-radius: 10px; background: #fff; padding: 10px; min-height: 44px; }

    .btns { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 6px; }
    button { border: 0; color: #fff; padding: 9px 12px; border-radius: 10px; font-weight: 700; cursor: pointer; box-shadow: 0 4px 10px rgba(20, 30, 50, 0.15); }
    button:active { transform: translateY(1px); }
    .run { background: var(--btn-run); }
    .copy { background: var(--btn-copy); }
    .save { background: var(--btn-save); }
    .add { background: var(--btn-add); }
    .confirm { background: var(--btn-confirm); }

    table { width: 100%; border-collapse: collapse; margin-top: 8px; background: #fff; border-radius: 10px; overflow: hidden; }
    th, td { border: 1px solid var(--line); padding: 8px; text-align: left; vertical-align: top; font-size: 14px; }
    th { background: #f8fafc; }
    input { width: 100%; padding: 8px; border: 1px solid var(--line); border-radius: 8px; background: #fff; }
    .row { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 8px; }
    .row input { flex: 1; min-width: 210px; }
    .small { font-size: 13px; color: var(--muted); }
  </style>
</head>
<body>
  <div class=\"wrap\">
    <div class=\"topbar\">
      <h1>แอปแทนคำออฟไลน์</h1>
      <div class=\"subtitle\">โหมดยืนยันทุกขั้นตอน: pending -> confirmed</div>
    </div>

    <div class=\"section sec1\">
      <div class=\"sec-head\">
        <h2>Section 1: ต้นฉบับ + แทนคำจาก vocab.json</h2>
        <span id=\"badge-sec1\" class=\"badge pending\">pending</span>
      </div>
      <textarea id=\"sec1Input\" placeholder=\"วางต้นฉบับ\"></textarea>
      <div class=\"btns\">
        <button class=\"run\" onclick=\"runSection1()\">ยืนยันประมวลผล Section 1</button>
        <button class=\"copy\" onclick=\"copyText('sec1Output')\">คัดลอกผลลัพธ์</button>
      </div>
      <textarea id=\"sec1Output\" readonly placeholder=\"ผลลัพธ์ที่คงบรรทัดต้นฉบับ\"></textarea>
      <div id=\"sec1Meta\" class=\"small\"></div>
    </div>

    <div class=\"section sec2\">
      <div class=\"sec-head\">
        <h2>Section 2: แทนคำจาก แทนคำ.json + คัดคำศัพท์</h2>
        <span id=\"badge-sec2\" class=\"badge pending\">pending</span>
      </div>
      <textarea id=\"sec2Input\" placeholder=\"วางเนื้อหาภาษาไทย\"></textarea>
      <div class=\"btns\">
        <button class=\"run\" onclick=\"runSection2()\">ยืนยันประมวลผล Section 2</button>
        <button class=\"copy\" onclick=\"copyText('sec2Output')\">คัดลอกผลลัพธ์</button>
        <button class=\"confirm\" onclick=\"confirmSection2To3()\">ยืนยันส่งต่อไป Section 3</button>
      </div>
      <textarea id=\"sec2Output\" readonly placeholder=\"ผลหลังแทนคำ\"></textarea>
      <div id=\"sec2Report\" class=\"result-box\"></div>
      <div id=\"sec2Meta\" class=\"small\"></div>
      <div class=\"small\" style=\"margin-top:8px;\">คำศัพท์ที่ยืนยันแล้วเพื่อส่งไป Section 3</div>
      <div id=\"sec3AutoRows\"></div>
    </div>

    <div class=\"section sec3\">
      <div class=\"sec-head\">
        <h2>Section 3: ตรวจ/แทนไทยเป็นจีน + ไฮไลท์</h2>
        <span id=\"badge-sec3\" class=\"badge pending\">pending</span>
      </div>
      <div class=\"small\">ชุดกรอกเอง (3 คอลัมน์)</div>
      <div id=\"sec3ManualRows\"></div>
      <div class=\"btns\">
        <button class=\"add\" onclick=\"addManualRow()\">+ เพิ่มแถวกรอกเอง</button>
        <button class=\"run\" onclick=\"runSection3()\">ยืนยันประมวลผล Section 3</button>
        <button class=\"confirm\" onclick=\"confirmSection3To4()\">ยืนยันส่งต่อไป Section 4</button>
      </div>
      <div id=\"sec3Meta\" class=\"small\"></div>
      <div id=\"sec3Result\"></div>
    </div>

    <div class=\"section sec4\">
      <div class=\"sec-head\">
        <h2>Section 4: บันทึก vocab.json (เก็บเฉพาะ A/B)</h2>
        <span id=\"badge-sec4\" class=\"badge pending\">pending</span>
      </div>
      <div id=\"sec4Rows\"></div>
      <div class=\"btns\">
        <button class=\"save\" onclick=\"saveSection4()\">ยืนยันบันทึกลง vocab.json</button>
      </div>
      <div id=\"sec4Summary\" class=\"result-box\"></div>
    </div>

    <div class=\"section sec5\">
      <div class=\"sec-head\">
        <h2>Section 5: ค้นหาและแก้ไขคำใน vocab</h2>
        <span id=\"badge-sec5\" class=\"badge pending\">pending</span>
      </div>
      <div class=\"row\">
        <input id=\"sec5Query\" placeholder=\"ค้นหาจีนหรือไทย\" />
        <select id=\"sec5Mode\">
          <option value=\"contains\" selected>contains</option>
          <option value=\"exact\">ตรงคำเต็ม</option>
        </select>
        <button class=\"run\" onclick=\"searchSection5()\">ค้นหา</button>
      </div>
      <div id=\"sec5Meta\" class=\"small\"></div>
      <div id=\"sec5Results\"></div>
      <div class=\"small\" style=\"margin-top:8px;\">แก้ไขรายการที่เลือก</div>
      <div class=\"row\">
        <input id=\"sec5Original\" placeholder=\"คำเดิม (อ้างอิง)\" readonly />
        <input id=\"sec5Chinese\" placeholder=\"คำจีนใหม่\" />
        <input id=\"sec5Thai\" placeholder=\"คำแปลไทยใหม่\" />
        <button class=\"save\" onclick=\"saveSection5Edit()\">ยืนยันแก้ไขคำศัพท์</button>
      </div>
      <div id=\"sec5Summary\" class=\"result-box\"></div>
    </div>

    <div class=\"section sec6\">
      <div class=\"sec-head\">
        <h2>Section 6: เพิ่ม/แก้กฎใน แทนคำ.json</h2>
        <span id=\"badge-sec6\" class=\"badge pending\">pending</span>
      </div>
      <div class=\"row\">
        <input id=\"sec6Query\" placeholder=\"ค้นหาคำเดิมหรือคำแทนใน แทนคำ.json\" />
        <select id=\"sec6Mode\">
          <option value=\"contains\" selected>contains</option>
          <option value=\"exact\">ตรงคำเต็ม</option>
        </select>
        <button class=\"run\" onclick=\"searchSection6()\">ค้นหากฎ</button>
      </div>
      <div id=\"sec6Meta\" class=\"small\"></div>
      <div id=\"sec6Results\"></div>
      <div class=\"small\" style=\"margin-top:8px;\">เพิ่ม/แก้กฎแทนคำ</div>
      <div class=\"row\">
        <input id=\"sec6Key\" placeholder=\"คำเดิม (key)\" />
        <input id=\"sec6Value\" placeholder=\"คำแทน (value)\" />
        <button class=\"save\" onclick=\"saveSection6Rule()\">ยืนยันเพิ่ม/แก้กฎ</button>
      </div>
      <div class=\"row\">
        <input id=\"sec6DeleteKey\" placeholder=\"key ที่จะลบ\" readonly />
        <button class=\"confirm\" onclick=\"armDeleteSection6()\">ชั้นที่ 1: เตรียมลบ</button>
        <button class=\"save\" onclick=\"confirmDeleteSection6()\">ชั้นที่ 2: ยืนยันลบ</button>
      </div>
      <div id=\"sec6Summary\" class=\"result-box\"></div>
    </div>
  </div>

<script>
function esc(s){ return (s || \"\").replaceAll(\"&\",\"&amp;\").replaceAll(\"<\",\"&lt;\").replaceAll(\">\",\"&gt;\"); }
let pendingSec2Rows = [];
let confirmedSec2Rows = [];
let pendingSec3Rows = [];
let confirmedSourceText = \"\";
let lastSearchRows = [];
let lastReplaceRows = [];
let sec6DeleteArmedKey = \"\";

function setBadge(id, confirmed){
  const el = document.getElementById(id);
  if(!el){ return; }
  el.className = \"badge \" + (confirmed ? \"confirmed\" : \"pending\");
  el.textContent = confirmed ? \"confirmed\" : \"pending\";
}

async function postJson(url, data){
  const resp = await fetch(url, {
    method: \"POST\",
    headers: {\"Content-Type\":\"application/json\"},
    body: JSON.stringify(data || {})
  });
  if(!resp.ok){ throw new Error(await resp.text()); }
  return await resp.json();
}

function renderRowsAsInputs(containerId, rows){
  const el = document.getElementById(containerId);
  if(!rows.length){ el.innerHTML = '<div class=\"small\">ไม่มีข้อมูล</div>'; return; }
  let html = '<table><thead><tr><th>A</th><th>B</th><th>C (พินอิน)</th></tr></thead><tbody>';
  rows.forEach((r, idx) => {
    html += \"<tr>\";
    html += `<td><input data-kind=\"${containerId}\" data-col=\"a\" data-idx=\"${idx}\" value=\"${esc(r.col_a)}\"></td>`;
    html += `<td><input data-kind=\"${containerId}\" data-col=\"b\" data-idx=\"${idx}\" value=\"${esc(r.col_b)}\"></td>`;
    html += `<td><input data-kind=\"${containerId}\" data-col=\"c\" data-idx=\"${idx}\" value=\"${esc(r.col_c)}\"></td>`;
    html += \"</tr>\";
  });
  html += \"</tbody></table>\";
  el.innerHTML = html;
}

function readRowsFromInputs(containerId){
  const rows = [];
  const aInputs = Array.from(document.querySelectorAll(`input[data-kind=\"${containerId}\"][data-col=\"a\"]`));
  aInputs.forEach((a) => {
    const idx = a.getAttribute(\"data-idx\");
    const b = document.querySelector(`input[data-kind=\"${containerId}\"][data-col=\"b\"][data-idx=\"${idx}\"]`);
    const c = document.querySelector(`input[data-kind=\"${containerId}\"][data-col=\"c\"][data-idx=\"${idx}\"]`);
    rows.push({ col_a: a.value || \"\", col_b: b ? b.value : \"\", col_c: c ? c.value : \"\" });
  });
  return rows;
}

async function runSection1(){
  const sourceText = document.getElementById(\"sec1Input\").value;
  const data = await postJson(\"/api/section1\", {source_text: sourceText});
  document.getElementById(\"sec1Output\").value = data.output_text || \"\";
  confirmedSourceText = sourceText;
  document.getElementById(\"sec1Meta\").textContent = \"ยืนยันแล้ว | แทนคำจาก vocab: \" + (data.replaced_count || 0) + \" จุด\";
  setBadge(\"badge-sec1\", true);
  setBadge(\"badge-sec3\", false);
}

async function runSection2(){
  const text = document.getElementById(\"sec2Input\").value;
  const data = await postJson(\"/api/section2\", {text: text});
  document.getElementById(\"sec2Output\").value = data.output_text || \"\";
  document.getElementById(\"sec2Report\").textContent = (data.report || []).join(\"\\n\");
  pendingSec2Rows = data.extracted_rows || [];
  document.getElementById(\"sec2Meta\").textContent = \"ประมวลผลแล้ว แต่ยังไม่ส่งต่อ: \" + pendingSec2Rows.length + \" รายการ\";
  setBadge(\"badge-sec2\", false);
}

function confirmSection2To3(){
  confirmedSec2Rows = pendingSec2Rows.slice();
  renderRowsAsInputs(\"sec3AutoRows\", confirmedSec2Rows);
  document.getElementById(\"sec2Meta\").textContent = \"ยืนยันส่งไป Section 3 แล้ว: \" + confirmedSec2Rows.length + \" รายการ\";
  setBadge(\"badge-sec2\", true);
  setBadge(\"badge-sec3\", false);
}

function addManualRow(){
  const current = readRowsFromInputs(\"sec3ManualRows\");
  current.push({col_a: \"\", col_b: \"\", col_c: \"\"});
  renderRowsAsInputs(\"sec3ManualRows\", current);
}

function renderSection3Result(rows){
  const el = document.getElementById(\"sec3Result\");
  if(!rows.length){ el.innerHTML = '<div class=\"small\">ไม่มีข้อมูลผลลัพธ์</div>'; return; }
  let html = '<table><thead><tr><th>A เดิม</th><th>B แปล</th><th>C</th><th>A หลังแทน</th><th>สถานะ</th></tr></thead><tbody>';
  rows.forEach((r) => {
    const style = r.status_color ? ` style=\"background:${r.status_color}\"` : \"\";
    html += `<tr${style}><td>${esc(r.col_a)}</td><td>${esc(r.col_b)}</td><td>${esc(r.col_c)}</td><td>${esc(r.replaced_a)}</td><td>${esc(r.status_text)}</td></tr>`;
  });
  html += \"</tbody></table>\";
  el.innerHTML = html;
}

async function runSection3(){
  if(!confirmedSourceText){
    alert(\"ต้องยืนยัน Section 1 ก่อน เพื่อใช้ต้นฉบับอ้างอิง\");
    return;
  }
  const autoRows = readRowsFromInputs(\"sec3AutoRows\");
  const manualRows = readRowsFromInputs(\"sec3ManualRows\");
  const rows = autoRows.concat(manualRows);
  const data = await postJson(\"/api/section3\", {rows: rows, source_text: confirmedSourceText});
  pendingSec3Rows = data.rows || [];
  renderSection3Result(pendingSec3Rows);
  document.getElementById(\"sec3Meta\").textContent = \"ประมวลผลแล้ว แต่ยังไม่ส่งต่อไป Section 4\";
  setBadge(\"badge-sec3\", false);
}

function confirmSection3To4(){
  const rows = pendingSec3Rows.map((r)=>({col_a: r.replaced_a || r.col_a, col_b: r.col_b, col_c: r.col_c}));
  renderRowsAsInputs(\"sec4Rows\", rows);
  document.getElementById(\"sec3Meta\").textContent = \"ยืนยันส่งไป Section 4 แล้ว: \" + rows.length + \" รายการ\";
  setBadge(\"badge-sec3\", true);
  setBadge(\"badge-sec4\", false);
}

async function saveSection4(){
  const rows = readRowsFromInputs(\"sec4Rows\");
  const data = await postJson(\"/api/section4/save\", {rows: rows});
  const lines = [
    \"เพิ่มใหม่: \" + (data.inserted || 0),
    \"ซ้ำ: \" + (data.duplicates || 0),
    \"ขัดแย้ง: \" + (data.conflicts || 0),
    \"ไม่ผ่านตรวจ: \" + (data.invalid || 0)
  ];
  document.getElementById(\"sec4Summary\").textContent = lines.join(\"\\n\");
  setBadge(\"badge-sec4\", true);
}

function renderSection5Rows(rows){
  const el = document.getElementById(\"sec5Results\");
  if(!rows.length){ el.innerHTML = '<div class=\"small\">ไม่พบคำที่ค้นหา</div>'; return; }
  let html = '<table><thead><tr><th>คำจีน</th><th>คำแปลไทย</th><th>จัดการ</th></tr></thead><tbody>';
  rows.forEach((r, idx) => {
    html += \"<tr>\";
    html += `<td>${esc(r.chinese)}</td>`;
    html += `<td>${esc(r.thai)}</td>`;
    html += `<td><button class=\"confirm\" onclick=\"pickSection5Row(${idx})\">เลือกแก้ไข</button></td>`;
    html += \"</tr>\";
  });
  html += \"</tbody></table>\";
  el.innerHTML = html;
}

async function searchSection5(){
  const query = document.getElementById(\"sec5Query\").value || \"\";
  const mode = document.getElementById(\"sec5Mode\").value || \"contains\";
  const data = await postJson(\"/api/section5/search\", {query: query, mode: mode, limit: 200});
  lastSearchRows = data.rows || [];
  document.getElementById(\"sec5Meta\").textContent = \"ผลค้นหา (\" + mode + \"): \" + (data.total || 0) + \" รายการ\";
  renderSection5Rows(lastSearchRows);
}

function pickSection5Row(idx){
  const row = lastSearchRows[idx];
  if(!row){ return; }
  document.getElementById(\"sec5Original\").value = row.chinese || \"\";
  document.getElementById(\"sec5Chinese\").value = row.chinese || \"\";
  document.getElementById(\"sec5Thai\").value = row.thai || \"\";
}

async function saveSection5Edit(){
  const payload = {
    original_chinese: document.getElementById(\"sec5Original\").value || \"\",
    new_chinese: document.getElementById(\"sec5Chinese\").value || \"\",
    new_thai: document.getElementById(\"sec5Thai\").value || \"\"
  };
  const data = await postJson(\"/api/section5/update\", payload);
  document.getElementById(\"sec5Summary\").textContent = data.message || \"\";
  setBadge(\"badge-sec5\", !!data.ok);
  if(data.ok){ await searchSection5(); }
}

function renderSection6Rows(rows){
  const el = document.getElementById(\"sec6Results\");
  if(!rows.length){ el.innerHTML = '<div class=\"small\">ไม่พบกฎแทนคำ</div>'; return; }
  let html = '<table><thead><tr><th>คำเดิม (key)</th><th>คำแทน (value)</th><th>จัดการ</th></tr></thead><tbody>';
  rows.forEach((r, idx) => {
    html += \"<tr>\";
    html += `<td>${esc(r.key)}</td>`;
    html += `<td>${esc(r.value)}</td>`;
    html += `<td><button class=\"confirm\" onclick=\"pickSection6Row(${idx})\">เลือกแก้ไข</button> <button class=\"save\" onclick=\"pickSection6Delete(${idx})\">เลือกลบ</button></td>`;
    html += \"</tr>\";
  });
  html += \"</tbody></table>\";
  el.innerHTML = html;
}

async function searchSection6(){
  const query = document.getElementById(\"sec6Query\").value || \"\";
  const mode = document.getElementById(\"sec6Mode\").value || \"contains\";
  const data = await postJson(\"/api/section6/search\", {query: query, mode: mode, limit: 200});
  lastReplaceRows = data.rows || [];
  document.getElementById(\"sec6Meta\").textContent = \"ผลค้นหา (\" + mode + \"): \" + (data.total || 0) + \" รายการ\";
  renderSection6Rows(lastReplaceRows);
}

function pickSection6Row(idx){
  const row = lastReplaceRows[idx];
  if(!row){ return; }
  document.getElementById(\"sec6Key\").value = row.key || \"\";
  document.getElementById(\"sec6Value\").value = row.value || \"\";
}

function pickSection6Delete(idx){
  const row = lastReplaceRows[idx];
  if(!row){ return; }
  document.getElementById(\"sec6DeleteKey\").value = row.key || \"\";
  sec6DeleteArmedKey = \"\";
  document.getElementById(\"sec6Summary\").textContent = \"เลือก key สำหรับลบแล้ว: \" + (row.key || \"\");
}

async function saveSection6Rule(){
  const payload = {
    key: document.getElementById(\"sec6Key\").value || \"\",
    value: document.getElementById(\"sec6Value\").value || \"\"
  };
  const data = await postJson(\"/api/section6/upsert\", payload);
  document.getElementById(\"sec6Summary\").textContent = data.message || \"\";
  setBadge(\"badge-sec6\", !!data.ok);
  if(data.ok){ await searchSection6(); }
}

function armDeleteSection6(){
  const key = document.getElementById(\"sec6DeleteKey\").value || \"\";
  if(!key){
    document.getElementById(\"sec6Summary\").textContent = \"ยังไม่ได้เลือก key ที่จะลบ\";
    return;
  }
  sec6DeleteArmedKey = key;
  document.getElementById(\"sec6Summary\").textContent = \"ยืนยันชั้นที่ 1 แล้ว: \" + key + \" | กดชั้นที่ 2 เพื่อลบจริง\";
  setBadge(\"badge-sec6\", false);
}

async function confirmDeleteSection6(){
  const key = document.getElementById(\"sec6DeleteKey\").value || \"\";
  if(!key){
    document.getElementById(\"sec6Summary\").textContent = \"ยังไม่ได้เลือก key ที่จะลบ\";
    return;
  }
  if(sec6DeleteArmedKey !== key){
    document.getElementById(\"sec6Summary\").textContent = \"ต้องผ่านยืนยันชั้นที่ 1 ก่อน (กด เตรียมลบ)\";
    return;
  }
  const data = await postJson(\"/api/section6/delete\", {key: key});
  document.getElementById(\"sec6Summary\").textContent = data.message || \"\";
  if(data.ok){
    sec6DeleteArmedKey = \"\";
    document.getElementById(\"sec6DeleteKey\").value = \"\";
    setBadge(\"badge-sec6\", true);
    await searchSection6();
  }
}

async function copyText(id){
  const text = document.getElementById(id).value || \"\";
  await navigator.clipboard.writeText(text);
}

function markPendingOnInput(inputId, badgeId){
  const el = document.getElementById(inputId);
  if(!el){ return; }
  el.addEventListener(\"input\", () => setBadge(badgeId, false));
}

markPendingOnInput(\"sec1Input\", \"badge-sec1\");
markPendingOnInput(\"sec2Input\", \"badge-sec2\");
markPendingOnInput(\"sec5Query\", \"badge-sec5\");
markPendingOnInput(\"sec6Key\", \"badge-sec6\");
markPendingOnInput(\"sec6Value\", \"badge-sec6\");
markPendingOnInput(\"sec6DeleteKey\", \"badge-sec6\");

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
                self._send_json(process_section1(payload.get("source_text", "")))
                return
            if path == "/api/section2":
                self._send_json(process_section2(payload.get("text", "")))
                return
            if path == "/api/section3":
                rows = payload.get("rows", [])
                source_text = payload.get("source_text", "")
                self._send_json({"rows": process_section3_rows(rows, source_text)})
                return
            if path == "/api/section4/save":
                self._send_json(save_section4_rows(payload.get("rows", [])))
                return
            if path == "/api/section5/search":
                self._send_json(
                    search_vocab_entries(
                        payload.get("query", ""),
                        payload.get("limit", 200),
                        payload.get("mode", "contains"),
                    )
                )
                return
            if path == "/api/section5/update":
                self._send_json(
                    update_vocab_entry(
                        payload.get("original_chinese", ""),
                        payload.get("new_chinese", ""),
                        payload.get("new_thai", ""),
                    )
                )
                return
            if path == "/api/section6/search":
                self._send_json(
                    search_replace_rules(
                        payload.get("query", ""),
                        payload.get("limit", 200),
                        payload.get("mode", "contains"),
                    )
                )
                return
            if path == "/api/section6/upsert":
                self._send_json(upsert_replace_rule(payload.get("key", ""), payload.get("value", "")))
                return
            if path == "/api/section6/delete":
                self._send_json(delete_replace_rule(payload.get("key", "")))
                return
            self.send_error(404, "Not Found")
        except Exception as e:
            self._send_json({"error": str(e)}, status=500)


def run(host="0.0.0.0", port=5000):
    server = ThreadingHTTPServer((host, port), AppHandler)
    print(f"Server running at http://{host}:{port}")
    server.serve_forever()


if __name__ == "__main__":
    run()
