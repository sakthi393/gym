const http = require("http");
const fs = require("fs");
const path = require("path");
const url = require("url");

const PORT = process.env.PORT || 3000;
const DATA_DIR = path.join(__dirname, "data");
/** Excel opens this as a workbook (XML SpreadsheetML). */
const DATA_FILE = path.join(DATA_DIR, "members.xls");
const LEGACY_JSON = path.join(DATA_DIR, "members.json");
const SHEET_NAME = "Members";
const PUBLIC_DIR = path.join(__dirname, "public");

/** Allowed membership packages (stored exactly as shown). */
const PACKAGE_MODES = [
  "cardio",
  "workout",
  "cardio with workout",
  "workout 3 month",
  "cardio 3 month",
];

/** Internal field order when writing / reading data rows. */
const EXCEL_HEADERS = [
  "id",
  "date",
  "day",
  "clientName",
  "mobileNumber",
  "memberId",
  "packageMode",
  "paymentMethod",
  "paymentDetails",
  "gymFees",
  "renewalReminder",
];

/** Row 1 labels in Excel (human-readable). */
const EXCEL_COLUMN_LABELS = [
  "ID",
  "Date",
  "Day",
  "Client name",
  "Mobile number",
  "Member ID",
  "Package",
  "Payment method",
  "Payment details",
  "Gym fees",
  "Renewal reminder",
];

/** Older sheets saved before package column (column 6 was paymentMethod). */
const LEGACY_EXCEL_HEADERS = [
  "id",
  "date",
  "day",
  "clientName",
  "mobileNumber",
  "memberId",
  "paymentMethod",
  "paymentDetails",
  "gymFees",
  "renewalReminder",
];

function escapeXml(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function unescapeXml(s) {
  return String(s ?? "")
    .replace(/&quot;/g, '"')
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&amp;/g, "&");
}

function cellString(value) {
  return `<Cell><Data ss:Type="String">${escapeXml(value)}</Data></Cell>`;
}

function cellNumber(value) {
  const n = Number(value);
  if (Number.isNaN(n)) return cellString("");
  return `<Cell><Data ss:Type="Number">${n}</Data></Cell>`;
}

function rowToMember(row) {
  if (!row || typeof row !== "object") return null;
  const pick = (keys) => {
    for (const k of keys) {
      if (row[k] !== undefined && row[k] !== null && String(row[k]).trim() !== "") {
        return row[k];
      }
    }
    const lower = Object.keys(row).reduce((acc, key) => {
      acc[key.toLowerCase()] = row[key];
      return acc;
    }, {});
    for (const k of keys) {
      const v = lower[k.toLowerCase()];
      if (v !== undefined && v !== null && String(v).trim() !== "") return v;
    }
    return "";
  };
  const id = String(pick(["id", "ID"]) || "").trim();
  if (!id) return null;
  const rawPackage = String(pick(["packageMode", "Package", "Package mode", "PACKAGE", "package"]) ?? "").trim();
  const packageMode = normalizePackageMode(rawPackage) || rawPackage;
  return {
    id,
    date: String(pick(["date", "Date"]) || "").slice(0, 10),
    day: String(pick(["day", "Day"]) || ""),
    clientName: String(pick(["clientName", "Client name", "Client Name"]) || "").trim(),
    mobileNumber: String(pick(["mobileNumber", "Mobile number", "Mobile"]) || "").trim(),
    memberId: String(pick(["memberId", "Member ID", "Member id"]) || "").trim(),
    paymentMethod: String(pick(["paymentMethod", "Payment method"]) || "QR").trim() || "QR",
    packageMode,
    paymentDetails: String(pick(["paymentDetails", "Payment details", "QR payment details"]) || "").trim(),
    gymFees: Number(pick(["gymFees", "Gym fees", "Fees"])) || 0,
    renewalReminder: String(pick(["renewalReminder", "Renewal reminder"]) || "").slice(0, 10),
  };
}

/** Map Excel header cell text → internal field key (null = unknown column). */
function excelHeaderLabelToFieldKey(label) {
  const compact = String(label ?? "")
    .trim()
    .replace(/^\uFEFF/, "")
    .toLowerCase()
    .replace(/\s+/g, "");
  const map = {
    id: "id",
    date: "date",
    day: "day",
    clientname: "clientName",
    client: "clientName",
    mobilenumber: "mobileNumber",
    mobile: "mobileNumber",
    memberid: "memberId",
    memberno: "memberId",
    packagemode: "packageMode",
    package: "packageMode",
    packages: "packageMode",
    plan: "packageMode",
    membershippackage: "packageMode",
    paymentmethod: "paymentMethod",
    paymentdetails: "paymentDetails",
    gymfees: "gymFees",
    fees: "gymFees",
    renewalreminder: "renewalReminder",
  };
  return map[compact] || null;
}

function parseCellInnerValue(inner) {
  if (!inner || !String(inner).trim()) return "";
  const dm = inner.match(
    /<(?:[\w]*:)?Data\b[^>]*\b(?:ss:)?Type\s*=\s*"([^"]*)"[^>]*>([\s\S]*?)<\/(?:[\w]*:)?Data>/i
  );
  if (!dm) return "";
  const t = String(dm[1]).toLowerCase();
  let val = unescapeXml(String(dm[2]).trim());
  return t === "number" ? Number(val) : val;
}

/**
 * One value per logical column. Handles:
 * - ss:Cell / ss:Data namespaces (Excel re-save)
 * - Empty <Cell/> and cells with no <Data>
 * - ss:Index="n" (1-based column; Excel uses this when columns are sparse)
 */
function parseRowCells(rowXml) {
  if (!rowXml) return [];
  const normalized = rowXml.replace(/<(?:[\w]*:)?Cell\b([^>]*?)\/>/gi, "<Cell$1></Cell>");
  const out = [];
  const cellRe = /<(?:[\w]*:)?Cell\b([^>]*?)>([\s\S]*?)<\/(?:[\w]*:)?Cell>/gi;
  let m;
  let nextCol = 0;
  while ((m = cellRe.exec(normalized))) {
    const attrs = m[1] || "";
    const inner = m[2] || "";
    const idxM = attrs.match(/\b(?:ss:)?Index\s*=\s*"(\d+)"/i);
    let col;
    if (idxM) {
      col = parseInt(idxM[1], 10) - 1;
      if (Number.isNaN(col) || col < 0) col = 0;
    } else {
      col = nextCol;
    }
    while (out.length < col) out.push("");
    out[col] = parseCellInnerValue(inner);
    nextCol = col + 1;
  }
  return out;
}

function readMembers() {
  if (!fs.existsSync(DATA_FILE)) {
    if (fs.existsSync(LEGACY_JSON)) {
      try {
        const raw = fs.readFileSync(LEGACY_JSON, "utf8");
        const data = JSON.parse(raw);
        if (Array.isArray(data) && data.length) {
          writeMembers(data);
          return data;
        }
      } catch {
        /* ignore */
      }
    }
    return [];
  }
  try {
    const xml = fs.readFileSync(DATA_FILE, "utf8");
    const tableMatch = xml.match(/<Table>([\s\S]*?)<\/Table>/i);
    if (!tableMatch) return [];
    const rowRe = /<Row[^>]*>([\s\S]*?)<\/Row>/gi;
    const rowBodies = [];
    let rm;
    while ((rm = rowRe.exec(tableMatch[1]))) rowBodies.push(rm[1]);
    if (rowBodies.length <= 1) return [];
    const headerLabels = parseRowCells(rowBodies[0]).map((h) => String(h).trim());
    const fieldKeys = headerLabels.map(excelHeaderLabelToFieldKey);
    const useLegacy =
      headerLabels[6] === "paymentMethod" ||
      (fieldKeys[6] === "paymentMethod" &&
        fieldKeys[7] === "paymentDetails" &&
        !fieldKeys.includes("packageMode"));

    const members = [];
    for (let i = 1; i < rowBodies.length; i++) {
      let vals = parseRowCells(rowBodies[i]);
      const padTo = Math.max(headerLabels.length, vals.length, EXCEL_HEADERS.length);
      while (vals.length < padTo) vals.push("");
      const o = {};
      if (useLegacy) {
        LEGACY_EXCEL_HEADERS.forEach((k, j) => {
          o[k] = vals[j] !== undefined ? vals[j] : "";
        });
        o.packageMode = "";
      } else {
        headerLabels.forEach((_label, j) => {
          const fk = fieldKeys[j];
          if (!fk) return;
          o[fk] = vals[j] !== undefined && vals[j] !== null ? vals[j] : "";
        });
        if (!Object.prototype.hasOwnProperty.call(o, "packageMode")) o.packageMode = "";
      }
      const m = rowToMember(o);
      if (m) members.push(m);
    }
    return members;
  } catch {
    return [];
  }
}

function writeMembers(members) {
  fs.mkdirSync(DATA_DIR, { recursive: true });
  const headerRow = `<Row>${EXCEL_COLUMN_LABELS.map((h) => cellString(h)).join("")}</Row>`;
  const body = members
    .map(
      (m) =>
        `<Row>${[
          cellString(m.id),
          cellString(m.date),
          cellString(m.day),
          cellString(m.clientName),
          cellString(m.mobileNumber),
          cellString(m.memberId),
          cellString(m.packageMode || ""),
          cellString(m.paymentMethod || "QR"),
          cellString(m.paymentDetails),
          cellNumber(m.gymFees),
          cellString(m.renewalReminder),
        ].join("")}</Row>`
    )
    .join("");
  const xml = `<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
<DocumentProperties xmlns="urn:schemas-microsoft-com:office:office">
  <Title>REBORN FITNESS CENTER</Title>
</DocumentProperties>
<Styles>
  <Style ss:ID="Default" ss:Name="Normal">
   <Alignment ss:Vertical="Bottom"/>
   <Borders/>
   <Font ss:FontName="Calibri" x:Family="Swiss" ss:Size="11"/>
   <Interior/>
   <NumberFormat/>
   <Protection/>
  </Style>
</Styles>
<Worksheet ss:Name="${escapeXml(SHEET_NAME)}">
<Table>${headerRow}${body}</Table>
</Worksheet>
</Workbook>`;
  fs.writeFileSync(DATA_FILE, xml, "utf8");
}

function dayFromDate(dateStr) {
  if (!dateStr) return "";
  const d = new Date(dateStr + (dateStr.length === 10 ? "T12:00:00" : ""));
  if (Number.isNaN(d.getTime())) return "";
  return d.toLocaleDateString("en-IN", { weekday: "long" });
}

function sendJson(res, status, body) {
  const payload = JSON.stringify(body);
  res.writeHead(status, {
    "Content-Type": "application/json; charset=utf-8",
    "Content-Length": Buffer.byteLength(payload),
  });
  res.end(payload);
}

function parseBody(req) {
  return new Promise((resolve, reject) => {
    let raw = "";
    req.on("data", (chunk) => {
      raw += chunk;
      if (raw.length > 1_000_000) {
        reject(new Error("Payload too large"));
        req.destroy();
      }
    });
    req.on("end", () => {
      if (!raw) return resolve({});
      try {
        resolve(JSON.parse(raw));
      } catch {
        reject(new Error("Invalid JSON"));
      }
    });
    req.on("error", reject);
  });
}

const MIME = {
  ".html": "text/html; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".ico": "image/x-icon",
  ".png": "image/png",
  ".svg": "image/svg+xml",
};

function serveStatic(res, pathname) {
  let rel = pathname === "/" ? "index.html" : pathname.slice(1);
  rel = path.normalize(rel).replace(/^(\.\.(\/|\\|$))+/, "");
  let filePath = path.join(PUBLIC_DIR, rel);
  if (!filePath.startsWith(PUBLIC_DIR)) {
    res.writeHead(403);
    return res.end("Forbidden");
  }
  fs.stat(filePath, (err, stat) => {
    if (err || !stat.isFile()) {
      res.writeHead(404);
      return res.end("Not found");
    }
    const ext = path.extname(filePath).toLowerCase();
    res.writeHead(200, { "Content-Type": MIME[ext] || "application/octet-stream" });
    fs.createReadStream(filePath).pipe(res);
  });
}

function normalizePackageMode(raw) {
  const s = String(raw ?? "")
    .trim()
    .replace(/\s+/g, " ");
  if (!s) return "";
  const lower = s.toLowerCase();
  const found = PACKAGE_MODES.find((p) => p.toLowerCase() === lower);
  if (found) return found;
  const squish = lower.replace(/\s/g, "");
  const found2 = PACKAGE_MODES.find((p) => p.toLowerCase().replace(/\s/g, "") === squish);
  return found2 || "";
}

function normalizeMember(body, existingId) {
  const date = String(body.date || "").slice(0, 10);
  const day = body.day ? String(body.day) : dayFromDate(date);
  return {
    id: existingId,
    date,
    day,
    clientName: String(body.clientName || "").trim(),
    mobileNumber: String(body.mobileNumber || "").trim(),
    memberId: String(body.memberId || "").trim(),
    packageMode: normalizePackageMode(body.packageMode != null ? String(body.packageMode) : ""),
    paymentMethod: "QR",
    paymentDetails: String(body.paymentDetails || "").trim(),
    gymFees: Number(body.gymFees) || 0,
    renewalReminder: String(body.renewalReminder || "").slice(0, 10),
  };
}

function validateMember(m) {
  const errors = [];
  if (!m.date) errors.push("Date is required.");
  if (!m.clientName) errors.push("Client name is required.");
  if (!m.mobileNumber) errors.push("Mobile number is required.");
  if (!m.memberId) errors.push("Member ID is required.");
  if (!m.packageMode) errors.push("Package mode is required.");
  else if (!PACKAGE_MODES.includes(m.packageMode)) {
    errors.push(`Package must be one of: ${PACKAGE_MODES.join(", ")}.`);
  }
  if (!m.paymentDetails) errors.push("QR payment details are required.");
  if (!m.renewalReminder) errors.push("Renewal reminder date is required.");
  return errors;
}

const server = http.createServer(async (req, res) => {
  const parsed = url.parse(req.url, true);
  const pathname = parsed.pathname || "/";

  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "GET,POST,PUT,DELETE,OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type");

  if (req.method === "OPTIONS") {
    res.writeHead(204);
    return res.end();
  }

  if (pathname === "/api/members" && req.method === "GET") {
    return sendJson(res, 200, readMembers());
  }

  if (pathname === "/api/members" && req.method === "POST") {
    try {
      const body = await parseBody(req);
      const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
      const member = normalizeMember(body, id);
      const errors = validateMember(member);
      if (errors.length) return sendJson(res, 400, { errors });
      const members = readMembers();
      members.unshift(member);
      writeMembers(members);
      return sendJson(res, 201, member);
    } catch (e) {
      return sendJson(res, 400, { errors: [e.message || "Bad request"] });
    }
  }

  const match = pathname.match(/^\/api\/members\/([^/]+)$/);
  if (match) {
    const id = decodeURIComponent(match[1]);
    const members = readMembers();
    const idx = members.findIndex((m) => m.id === id);

    if (req.method === "GET") {
      if (idx === -1) return sendJson(res, 404, { errors: ["Member not found."] });
      return sendJson(res, 200, members[idx]);
    }

    if (req.method === "PUT") {
      try {
        if (idx === -1) return sendJson(res, 404, { errors: ["Member not found."] });
        const body = await parseBody(req);
        const member = normalizeMember(body, id);
        const errors = validateMember(member);
        if (errors.length) return sendJson(res, 400, { errors });
        members[idx] = member;
        writeMembers(members);
        return sendJson(res, 200, member);
      } catch (e) {
        return sendJson(res, 400, { errors: [e.message || "Bad request"] });
      }
    }

    if (req.method === "DELETE") {
      if (idx === -1) return sendJson(res, 404, { errors: ["Member not found."] });
      members.splice(idx, 1);
      writeMembers(members);
      res.writeHead(204);
      return res.end();
    }
  }

  if (req.method === "GET" && !pathname.startsWith("/api")) {
    return serveStatic(res, pathname);
  }

  res.writeHead(404);
  res.end("Not found");
});

server.listen(PORT, () => {
  console.log(`REBORN FITNESS CENTER — gym manager at http://localhost:${PORT}`);
  console.log(`Member database (Excel): ${DATA_FILE}`);
});
