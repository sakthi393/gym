const $ = (sel, root = document) => root.querySelector(sel);

const form = $("#member-form");
const recordId = $("#record-id");
const dateInput = $("#date");
const dayInput = $("#day");
const submitBtn = $("#submit-btn");
const resetBtn = $("#reset-btn");
const errorsEl = $("#form-errors");
const tbody = $("#member-rows");
const countBadge = $("#count-badge");
const detailDialog = $("#detail-dialog");
const detailDl = $("#detail-dl");
const searchInput = $("#member-search");
const downloadReportExcelBtn = $("#download-report-excel");
const downloadReportPdfBtn = $("#download-report-pdf");

const GYM_NAME = "REBORN FITNESS CENTER";
const REPORT_EXCEL_LABELS = [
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

/** Full list from server; table shows a filtered slice. */
let allMembers = [];

const fmtMoney = (n) =>
  new Intl.NumberFormat("en-IN", { style: "currency", currency: "INR", maximumFractionDigits: 0 }).format(
    Number(n) || 0
  );

function showErrors(messages) {
  if (!messages || !messages.length) {
    errorsEl.hidden = true;
    errorsEl.textContent = "";
    return;
  }
  errorsEl.hidden = false;
  errorsEl.innerHTML = messages.map((m) => `• ${escapeHtml(m)}`).join("<br>");
}

function escapeHtml(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function weekdayFromInputDate(value) {
  if (!value || value.length < 10) return "";
  const d = new Date(value + "T12:00:00");
  if (Number.isNaN(d.getTime())) return "";
  return d.toLocaleDateString("en-IN", { weekday: "long" });
}

dateInput.addEventListener("change", () => {
  dayInput.value = weekdayFromInputDate(dateInput.value);
});

dateInput.addEventListener("input", () => {
  dayInput.value = weekdayFromInputDate(dateInput.value);
});

async function api(path, options = {}) {
  const res = await fetch(path, {
    headers: { "Content-Type": "application/json", ...(options.headers || {}) },
    ...options,
  });
  const text = await res.text();
  let data = null;
  if (text) {
    try {
      data = JSON.parse(text);
    } catch {
      data = { errors: ["Invalid server response."] };
    }
  }
  if (!res.ok) {
    const err = new Error(data?.errors?.join(" ") || res.statusText);
    err.data = data;
    err.status = res.status;
    throw err;
  }
  return data;
}

function renewalClass(isoDate) {
  if (!isoDate) return "";
  const end = new Date(isoDate + "T23:59:59");
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const diffDays = Math.ceil((end - today) / 86400000);
  if (diffDays <= 7 && diffDays >= 0) return "renewal-soon";
  if (diffDays < 0) return "renewal-soon";
  return "";
}

function getSearchQuery() {
  return searchInput.value.trim().toLowerCase();
}

function memberHaystack(m) {
  return [
    m.date,
    m.day,
    m.clientName,
    m.mobileNumber,
    m.memberId,
    m.packageMode,
    m.renewalReminder,
    m.paymentDetails,
    m.paymentMethod,
    m.id,
    String(m.gymFees ?? ""),
  ]
    .filter(Boolean)
    .join(" ")
    .toLowerCase();
}

function filterMembers(members, q) {
  if (!q) return members;
  return members.filter((m) => memberHaystack(m).includes(q));
}

function renderRows(members) {
  const q = getSearchQuery();
  if (!allMembers.length) {
    countBadge.textContent = "0";
    tbody.innerHTML =
      '<tr class="empty-row"><td colspan="7">No members yet. Add one using the form.</td></tr>';
    return;
  }
  if (!members.length) {
    countBadge.textContent = q ? `0 / ${allMembers.length}` : "0";
    tbody.innerHTML =
      '<tr class="empty-row"><td colspan="7">No members match your search.</td></tr>';
    return;
  }
  countBadge.textContent = q ? `${members.length} / ${allMembers.length}` : String(members.length);
  tbody.innerHTML = members
    .map(
      (m) => `
    <tr data-id="${escapeHtml(m.id)}">
      <td>
        <strong>${escapeHtml(m.date || "—")}</strong>
        <span class="cell-sub">${escapeHtml(m.day || "")}</span>
      </td>
      <td>
        ${escapeHtml(m.clientName || "")}
        <span class="cell-sub">${escapeHtml(m.mobileNumber || "")}</span>
      </td>
      <td><span class="fees">${escapeHtml(m.memberId || "")}</span></td>
      <td>${escapeHtml(m.packageMode || "—")}</td>
      <td><span class="fees">${fmtMoney(m.gymFees)}</span></td>
      <td><span class="${renewalClass(m.renewalReminder)}">${escapeHtml(m.renewalReminder || "—")}</span></td>
      <td class="row-actions">
        <button type="button" class="btn ghost icon" data-action="view">View</button>
        <button type="button" class="btn ghost icon" data-action="edit">Edit</button>
        <button type="button" class="btn ghost compact" data-action="invoice-excel">Inv. Excel</button>
        <button type="button" class="btn ghost compact" data-action="invoice-pdf">Inv. PDF</button>
        <button type="button" class="btn danger" data-action="delete">Delete</button>
      </td>
    </tr>`
    )
    .join("");
}

function refreshTable() {
  renderRows(filterMembers(allMembers, getSearchQuery()));
}

async function loadMembers() {
  allMembers = await api("/api/members");
  refreshTable();
}

function downloadTextFile(filename, text, mime) {
  const blob = new Blob([text], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.rel = "noopener";
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

function escapeXmlCell(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function xlString(value) {
  return `<Cell><Data ss:Type="String">${escapeXmlCell(value)}</Data></Cell>`;
}

function xlNumber(value) {
  const n = Number(value);
  if (Number.isNaN(n)) return xlString("");
  return `<Cell><Data ss:Type="Number">${n}</Data></Cell>`;
}

function buildSpreadsheetXml(sheetName, headerRowXml, bodyRowsXml) {
  return `<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
<DocumentProperties xmlns="urn:schemas-microsoft-com:office:office">
  <Title>${escapeXmlCell(GYM_NAME)}</Title>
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
<Worksheet ss:Name="${escapeXmlCell(sheetName)}">
<Table>${headerRowXml}${bodyRowsXml}</Table>
</Worksheet>
</Workbook>`;
}

function buildMembersReportExcelXml(members) {
  const headerRow = `<Row>${REPORT_EXCEL_LABELS.map((h) => xlString(h)).join("")}</Row>`;
  const body = members
    .map(
      (m) =>
        `<Row>${[
          xlString(m.id),
          xlString(m.date),
          xlString(m.day),
          xlString(m.clientName),
          xlString(m.mobileNumber),
          xlString(m.memberId),
          xlString(m.packageMode || ""),
          xlString(m.paymentMethod || "QR"),
          xlString(m.paymentDetails || ""),
          xlNumber(m.gymFees),
          xlString(m.renewalReminder || ""),
        ].join("")}</Row>`
    )
    .join("");
  return buildSpreadsheetXml("Members", headerRow, body);
}

function buildInvoiceExcelXml(m) {
  const pairs = [
    ["Client name", m.clientName],
    ["Mobile", m.mobileNumber],
    ["Member ID", m.memberId],
    ["Date", m.date],
    ["Day", m.day],
    ["Package", m.packageMode || "—"],
    ["Gym fees", m.gymFees != null ? String(m.gymFees) : ""],
    ["Renewal reminder", m.renewalReminder || ""],
    ["Payment method", m.paymentMethod || "QR"],
    ["QR payment details", m.paymentDetails || ""],
  ];
  const title = `<Row>${xlString(`${GYM_NAME} — INVOICE`)}</Row>`;
  const meta = `<Row>${xlString("Generated")}${xlString(
    new Date().toISOString().slice(0, 19).replace("T", " ")
  )}</Row><Row>${xlString("")}</Row>`;
  const header = `<Row>${xlString("Field")}${xlString("Value")}</Row>`;
  const rows = pairs.map(([k, v]) => `<Row>${xlString(k)}${xlString(v)}</Row>`).join("");
  return buildSpreadsheetXml("Invoice", title + meta + header + rows, "");
}

function jsPdfReady() {
  return typeof window.jspdf !== "undefined" && typeof window.jspdf.jsPDF === "function";
}

function downloadMembersReportPdf(rows) {
  if (!jsPdfReady()) {
    alert("PDF library failed to load. Check your network and refresh the page.");
    return;
  }
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: "pt", format: "a4" });
  const margin = 40;
  const pageW = doc.internal.pageSize.getWidth();
  const maxW = pageW - margin * 2;
  let y = margin;

  const addLine = (text, size, gap) => {
    doc.setFontSize(size);
    const lines = doc.splitTextToSize(text, maxW);
    const lineH = size * 1.25;
    if (y + lines.length * lineH > doc.internal.pageSize.getHeight() - margin) {
      doc.addPage();
      y = margin;
    }
    doc.text(lines, margin, y);
    y += lines.length * lineH + (gap || 0);
  };

  addLine(`${GYM_NAME} — member report`, 14, 10);
  addLine(`Generated: ${new Date().toLocaleString("en-IN")}`, 9, 14);

  for (const m of rows) {
    const block = [
      `Date: ${m.date || "—"} (${m.day || ""})`,
      `Client: ${m.clientName || ""} · Mobile: ${m.mobileNumber || ""}`,
      `Member ID: ${m.memberId || ""} · Package: ${m.packageMode || "—"}`,
      `Fees: ${fmtMoney(m.gymFees)} · Renewal: ${m.renewalReminder || "—"}`,
      `Payment: ${m.paymentMethod || "QR"} · Details: ${m.paymentDetails || "—"}`,
    ].join("\n");
    addLine(block, 9, 12);
  }

  const stamp = new Date().toISOString().slice(0, 10);
  const suffix = getSearchQuery() ? "-filtered" : "";
  doc.save(`reborn-fitness-members-report${suffix}-${stamp}.pdf`);
}

function downloadInvoicePdf(m) {
  if (!jsPdfReady()) {
    alert("PDF library failed to load. Check your network and refresh the page.");
    return;
  }
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: "pt", format: "a4" });
  const margin = 40;
  const pageW = doc.internal.pageSize.getWidth();
  const maxW = pageW - margin * 2;
  let y = margin;

  const addLine = (text, size, gap) => {
    doc.setFontSize(size);
    const lines = doc.splitTextToSize(text, maxW);
    const lineH = size * 1.25;
    doc.text(lines, margin, y);
    y += lines.length * lineH + (gap || 0);
  };

  addLine(GYM_NAME, 16, 8);
  addLine("Payment / membership invoice", 11, 18);
  addLine(
    [
      `Client: ${m.clientName || ""}`,
      `Mobile: ${m.mobileNumber || ""}`,
      `Member ID: ${m.memberId || ""}`,
      `Entry date: ${m.date || "—"} (${m.day || ""})`,
      `Package: ${m.packageMode || "—"}`,
      `Gym fees: ${fmtMoney(m.gymFees)}`,
      `Renewal reminder: ${m.renewalReminder || "—"}`,
      `Payment method: ${m.paymentMethod || "QR"}`,
      `Payment details: ${m.paymentDetails || "—"}`,
    ].join("\n"),
    10,
    0
  );

  const safe = String(m.memberId || "member").replace(/[^\w\-]+/g, "_").slice(0, 40);
  doc.save(`reborn-fitness-invoice-${safe}-${new Date().toISOString().slice(0, 10)}.pdf`);
}

function getFilteredRowsForExport() {
  return filterMembers(allMembers, getSearchQuery());
}

function exportReportExcel() {
  const rows = getFilteredRowsForExport();
  if (!rows.length) {
    alert(
      allMembers.length === 0
        ? "There are no members to export."
        : "No members match the current search. Clear the search or change your keywords."
    );
    return;
  }
  const stamp = new Date().toISOString().slice(0, 10);
  const suffix = getSearchQuery() ? "-filtered" : "";
  downloadTextFile(
    `reborn-fitness-members-report${suffix}-${stamp}.xls`,
    buildMembersReportExcelXml(rows),
    "application/vnd.ms-excel;charset=utf-8"
  );
}

function exportReportPdf() {
  const rows = getFilteredRowsForExport();
  if (!rows.length) {
    alert(
      allMembers.length === 0
        ? "There are no members to export."
        : "No members match the current search. Clear the search or change your keywords."
    );
    return;
  }
  downloadMembersReportPdf(rows);
}

searchInput.addEventListener("input", () => {
  refreshTable();
});

downloadReportExcelBtn.addEventListener("click", () => exportReportExcel());
downloadReportPdfBtn.addEventListener("click", () => exportReportPdf());

function fillForm(m) {
  recordId.value = m.id || "";
  dateInput.value = m.date || "";
  dayInput.value = m.day || weekdayFromInputDate(m.date || "");
  $("#clientName").value = m.clientName || "";
  $("#mobileNumber").value = m.mobileNumber || "";
  $("#memberId").value = m.memberId || "";
  const pkg = $("#packageMode");
  pkg.querySelectorAll("option[data-dynamic]").forEach((o) => o.remove());
  const pm = (m.packageMode != null ? String(m.packageMode) : "").trim();
  if (pm && [...pkg.options].some((o) => o.value === pm)) {
    pkg.value = pm;
  } else if (pm) {
    const opt = document.createElement("option");
    opt.value = pm;
    opt.textContent = pm;
    opt.dataset.dynamic = "1";
    opt.selected = true;
    pkg.appendChild(opt);
  } else {
    pkg.value = "";
  }
  $("#gymFees").value = m.gymFees != null ? String(m.gymFees) : "";
  $("#renewalReminder").value = m.renewalReminder || "";
  $("#paymentDetails").value = m.paymentDetails || "";
  submitBtn.textContent = m.id ? "Update member" : "Save member";
}

function resetForm() {
  form.reset();
  recordId.value = "";
  dayInput.value = "";
  $("#packageMode").value = "";
  submitBtn.textContent = "Save member";
  showErrors([]);
}

form.addEventListener("submit", async (e) => {
  e.preventDefault();
  showErrors([]);
  const payload = {
    date: dateInput.value,
    day: dayInput.value,
    clientName: $("#clientName").value.trim(),
    mobileNumber: $("#mobileNumber").value.trim(),
    memberId: $("#memberId").value.trim(),
    packageMode: $("#packageMode").value.trim(),
    gymFees: $("#gymFees").value,
    renewalReminder: $("#renewalReminder").value,
    paymentDetails: $("#paymentDetails").value.trim(),
  };
  const id = recordId.value;
  try {
    if (id) {
      await api(`/api/members/${encodeURIComponent(id)}`, {
        method: "PUT",
        body: JSON.stringify(payload),
      });
    } else {
      await api("/api/members", { method: "POST", body: JSON.stringify(payload) });
    }
    resetForm();
    await loadMembers();
  } catch (err) {
    showErrors(err.data?.errors || [err.message || "Request failed"]);
  }
});

resetBtn.addEventListener("click", () => resetForm());

tbody.addEventListener("click", async (e) => {
  const btn = e.target.closest("button[data-action]");
  if (!btn) return;
  const tr = btn.closest("tr[data-id]");
  if (!tr) return;
  const id = tr.getAttribute("data-id");
  const action = btn.getAttribute("data-action");

  if (action === "invoice-excel" || action === "invoice-pdf") {
    let m = allMembers.find((x) => x.id === id);
    if (!m) {
      try {
        m = await api(`/api/members/${encodeURIComponent(id)}`);
      } catch (err) {
        alert(err.data?.errors?.join("\n") || err.message);
        return;
      }
    }
    const stamp = new Date().toISOString().slice(0, 10);
    const safe = String(m.memberId || "member").replace(/[^\w\-]+/g, "_").slice(0, 40);
    if (action === "invoice-excel") {
      downloadTextFile(
        `reborn-fitness-invoice-${safe}-${stamp}.xls`,
        buildInvoiceExcelXml(m),
        "application/vnd.ms-excel;charset=utf-8"
      );
    } else {
      downloadInvoicePdf(m);
    }
    return;
  }

  if (action === "view") {
    try {
      const m = await api(`/api/members/${encodeURIComponent(id)}`);
      detailDl.innerHTML = [
        ["Date", m.date],
        ["Day", m.day],
        ["Client name", m.clientName],
        ["Mobile", m.mobileNumber],
        ["Member ID", m.memberId],
        ["Package", m.packageMode],
        ["Gym fees", fmtMoney(m.gymFees)],
        ["Renewal reminder", m.renewalReminder],
        ["Payment method", m.paymentMethod || "QR"],
        ["QR payment details", m.paymentDetails],
      ]
        .map(
          ([k, v]) => `
        <div>
          <dt>${escapeHtml(k)}</dt>
          <dd>${k === "QR payment details" ? `<pre>${escapeHtml(v || "")}</pre>` : escapeHtml(v || "—")}</dd>
        </div>`
        )
        .join("");
      detailDialog.showModal();
    } catch (err) {
      alert(err.data?.errors?.join("\n") || err.message);
    }
    return;
  }

  if (action === "edit") {
    try {
      const m = await api(`/api/members/${encodeURIComponent(id)}`);
      fillForm(m);
      form.scrollIntoView({ behavior: "smooth", block: "start" });
    } catch (err) {
      alert(err.data?.errors?.join("\n") || err.message);
    }
    return;
  }

  if (action === "delete") {
    if (!confirm("Delete this member record?")) return;
    try {
      await api(`/api/members/${encodeURIComponent(id)}`, { method: "DELETE" });
      if (recordId.value === id) resetForm();
      await loadMembers();
    } catch (err) {
      alert(err.data?.errors?.join("\n") || err.message);
    }
  }
});

loadMembers().catch((err) => {
  showErrors([err.message || "Could not load members. Is the server running?"]);
});
