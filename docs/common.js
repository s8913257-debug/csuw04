// 共用純前端 CSV 解析與匯出工具（離線、無後端即可運作）

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

async function readFileAsTextAuto(file) {
  const buf = await file.arrayBuffer();
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(buf);
  } catch (_) {
    try {
      return new TextDecoder("big5", { fatal: false }).decode(buf);
    } catch (__) {
      return new TextDecoder("utf-8").decode(buf);
    }
  }
}

function parseCsvText(text) {
  const clean = text.replace(/^\uFEFF/, "");
  const rows = [];
  let row = [];
  let cell = "";
  let inQuotes = false;

  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    const next = clean[i + 1];
    if (inQuotes) {
      if (ch === '"' && next === '"') {
        cell += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        cell += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === ",") {
        row.push(cell.trim());
        cell = "";
      } else if (ch === "\r" && next === "\n") {
        row.push(cell.trim());
        if (row.some(c => c !== "")) rows.push(row);
        row = [];
        cell = "";
        i++;
      } else if (ch === "\n" || ch === "\r") {
        row.push(cell.trim());
        if (row.some(c => c !== "")) rows.push(row);
        row = [];
        cell = "";
      } else {
        cell += ch;
      }
    }
  }
  if (cell.length > 0 || row.length > 0) {
    row.push(cell.trim());
    if (row.some(c => c !== "")) rows.push(row);
  }

  if (rows.length === 0) return { columns: [], records: [] };
  const columns = rows[0].map(c => c.trim());
  const records = [];
  for (let r = 1; r < rows.length; r++) {
    const obj = {};
    columns.forEach((col, idx) => {
      if (col) obj[col] = (rows[r][idx] ?? "").trim();
    });
    records.push(obj);
  }
  return { columns: columns.filter(Boolean), records };
}

function downloadCsv(filename, columns, rows) {
  const esc = v => {
    const s = String(v ?? "");
    return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  const lines = [columns.map(esc).join(",")];
  for (const r of rows) {
    lines.push(columns.map(c => esc(r[c] ?? "")).join(","));
  }
  const blob = new Blob(["\uFEFF" + lines.join("\r\n")], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}
