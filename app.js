import {
  ABBR_GLOSSARY,
  CRAFTON_CONFIG,
  DROPDOWNS,
  HOW_TO_USE_STEPS,
  STATUTORY_GUIDES,
} from "./constants.mjs";
import {
  computeGrnQuantities,
  computeImportLandedCost,
  computeMsmeDueDate,
  computePaymentMetrics,
  computePurchaseOrderTotals,
  computeQuoteComparison,
  formatINR,
  round2,
  toNum,
} from "./formulas.mjs";
import { MODULES, MODULE_MAP } from "./modules.mjs";
import * as Store from "./store.mjs";
import { BackupReminderWidget } from "./reminder.mjs";

const { useState, useEffect, useMemo, useCallback } = React;
const h = React.createElement;

const GROUPS = [
  "Procurement Cycle",
  "Receiving, Quality & Inventory",
  "Finance, GST & Compliance",
  "Extended Operations",
  "Masters & Governance",
];

// Clean inline SVG icon helper (zero external icon dependency)
function SvgIcon({ path, className = "h-4 w-4" }) {
  return h(
    "svg",
    {
      xmlns: "http://www.w3.org/2000/svg",
      viewBox: "0 0 24 24",
      fill: "none",
      stroke: "currentColor",
      strokeWidth: 2,
      strokeLinecap: "round",
      strokeLinejoin: "round",
      className,
    },
    h("path", { d: path })
  );
}

const ICONS = {
  menu: "M3 12h18M3 6h18M3 18h18",
  close: "M18 6L6 18M6 6l12 12",
  dashboard: "M3 3h7v9H3zM14 3h7v5h-7zM14 12h7v9h-7zM3 16h7v5H3z",
  plus: "M12 5v14M5 12h14",
  download: "M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M7 10l5 5 5-5M12 15V3",
  book: "M4 19.5A2.5 2.5 0 0 1 6.5 17H20M6.5 2H20v20H6.5A2.5 2.5 0 0 1 4 19.5v-15A2.5 2.5 0 0 1 6.5 2z",
  scale: "M12 3v18M3 9l9-6 9 6M5 9l-2 7h4l-2-7zM19 9l-2 7h4l-2-7z",
  arrow: "M5 12h14M12 5l7 7-7 7",
  pin: "M12 17v5M9 10.76a2 2 0 0 1-1.11 1.79l-1.78.9A2 2 0 0 0 5 15.24V16a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-.76a2 2 0 0 0-1.11-1.79l-1.78-.9A2 2 0 0 1 15 10.76V7a1 1 0 0 1 1-1 2 2 0 0 0 0-4H8a2 2 0 0 0 0 4 1 1 0 0 1 1 1z",
};

async function downloadFormattedExcelTable({ sheetName, fileName, headers, rows }) {
  if (window.ExcelJS) {
    const wb = new window.ExcelJS.Workbook();
    wb.creator = "Crafton Purchase System";
    const safeSheet = sheetName.replace(/[\\/*?:[\]]/g, "").slice(0, 31) || "Sheet1";
    const ws = wb.addWorksheet(safeSheet, {
      views: [{ state: "frozen", ySplit: 1 }],
    });

    const tableRows = rows.length > 0 ? rows : [headers.map(() => "")];

    ws.addTable({
      name: "CraftonDataTable",
      ref: "A1",
      headerRow: true,
      totalsRow: false,
      style: {
        theme: "TableStyleMedium7",
        showRowStripes: true,
      },
      columns: headers.map((hdr) => ({ name: hdr, filterButton: true })),
      rows: tableRows,
    });

    // Style header row (Black background, white bold text, green accent border)
    const headerRow = ws.getRow(1);
    headerRow.height = 26;
    headerRow.eachCell((cell) => {
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF111111" },
      };
      cell.font = {
        name: "Roboto Mono",
        size: 10,
        bold: true,
        color: { argb: "FFFFFFFF" },
      };
      cell.alignment = { vertical: "middle", horizontal: "left" };
      cell.border = {
        top: { style: "thin", color: { argb: "FF16A34A" } },
        bottom: { style: "medium", color: { argb: "FF16A34A" } },
        left: { style: "thin", color: { argb: "FF333333" } },
        right: { style: "thin", color: { argb: "FF333333" } },
      };
    });

    // Style data rows with borders & Roboto Mono font
    for (let r = 2; r <= tableRows.length + 1; r++) {
      const row = ws.getRow(r);
      row.height = 20;
      row.eachCell({ includeEmpty: true }, (cell) => {
        cell.font = { name: "Roboto Mono", size: 9.5, color: { argb: "FF111111" } };
        cell.alignment = { vertical: "middle", horizontal: "left" };
        cell.border = {
          top: { style: "thin", color: { argb: "FFE5E7EB" } },
          bottom: { style: "thin", color: { argb: "FFE5E7EB" } },
          left: { style: "thin", color: { argb: "FFE5E7EB" } },
          right: { style: "thin", color: { argb: "FFE5E7EB" } },
        };
      });
    }

    // Auto-fit column widths
    headers.forEach((hdr, idx) => {
      let maxLen = hdr.length + 5;
      for (const r of tableRows) {
        const len = String(r[idx] ?? "").length + 3;
        if (len > maxLen) maxLen = len;
      }
      ws.getColumn(idx + 1).width = Math.min(Math.max(maxLen, 14), 45);
    });

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    return;
  }

  // Fallback to SheetJS if ExcelJS isn't loaded
  if (window.XLSX) {
    const ws = window.XLSX.utils.aoa_to_sheet([headers, ...rows]);
    ws["!cols"] = headers.map((hdr) => ({ wch: Math.max(hdr.length + 4, 16) }));
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 30));
    window.XLSX.writeFile(wb, fileName);
  }
}

const ABBR_REGEX = new RegExp(`\\b(${Object.keys(ABBR_GLOSSARY).join("|")})\\b`, "g");

function renderWithAbbrTooltips(text) {
  if (typeof text !== "string") return text;
  const parts = text.split(ABBR_REGEX);
  if (parts.length === 1) return text;
  return parts.map((part, i) => {
    const meaning = ABBR_GLOSSARY[part];
    if (!meaning) return part;
    return h(
      "span",
      {
        key: i,
        title: `${part}: ${meaning}`,
        className: "cursor-help border-b border-dotted border-current/50",
      },
      part
    );
  });
}

function badgeClass(val) {
  const s = String(val ?? "").toLowerCase();
  if (["approved", "accepted", "paid", "matched", "pass", "yes", "closed", "healthy", "a"].includes(s)) {
    return "bg-black text-white border border-black";
  }
  if (
    ["pending", "pending approval", "draft", "due", "part paid", "part received", "pending grn/qc", "reorder now", "b"].includes(s)
  ) {
    return "bg-orange-100 text-orange-800 border border-orange-300";
  }
  if (
    ["rejected", "fail", "on hold", "hold", "disputed", "critical", "below min", "critical / out of stock", "d"].includes(s) ||
    s.includes("mismatch")
  ) {
    return "bg-orange-600 text-white border border-orange-700";
  }
  return "bg-neutral-100 text-neutral-800 border border-neutral-300";
}

function PrintModal({ mod, record, onClose }) {
  const docNo = String(record[mod.idField] || "");
  return h(
    "div",
    { className: "fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm" },
    h(
      "div",
      { className: "flex max-h-[92vh] w-full max-w-4xl flex-col overflow-hidden rounded-2xl border border-neutral-300 bg-white shadow-2xl" },
      h(
        "div",
        { className: "no-print flex items-center justify-between border-b border-neutral-200 bg-black px-6 py-3.5 text-white" },
        h("span", { className: "text-sm font-bold" }, `Print Preview — ${mod.title} (${docNo})`),
        h(
          "div",
          { className: "flex items-center gap-2" },
          h(
            "button",
            {
              onClick: () => window.print(),
              className: "rounded-lg bg-orange-600 px-4 py-1.5 text-xs font-bold text-white hover:bg-orange-500",
            },
            "Print / Save PDF"
          ),
          h(
            "button",
            {
              onClick: onClose,
              className: "rounded-lg border border-neutral-600 bg-neutral-900 px-3 py-1.5 text-xs font-bold text-white hover:bg-neutral-800",
            },
            "Close"
          )
        )
      ),
      h(
        "div",
        { className: "overflow-y-auto p-8 print:p-0" },
        h(
          "div",
          { className: "flex items-start justify-between border-b-2 border-black pb-4" },
          h(
            "div",
            { className: "flex items-center gap-4" },
            h("img", { src: CRAFTON_CONFIG.logoUrl, alt: "Crafton Logo", className: "h-12 w-auto object-contain" }),
            h(
              "div",
              null,
              h("h1", { className: "text-xl font-bold text-black" }, CRAFTON_CONFIG.companyName),
              h("p", { className: "text-xs text-neutral-600" }, `Indian Casting Foundry • ${CRAFTON_CONFIG.plantState}, India`)
            )
          ),
          h(
            "div",
            { className: "text-right" },
            h("div", { className: "inline-block rounded bg-orange-600 px-3 py-1 text-xs font-bold uppercase tracking-wider text-white" }, mod.title),
            h("p", { className: "mt-1.5 text-sm font-bold text-black" }, docNo)
          )
        ),
        h(
          "div",
          { className: "mt-6 grid grid-cols-2 gap-x-8 gap-y-3 text-xs sm:grid-cols-3" },
          mod.fields
            .filter((f) => record[f.key] !== undefined && record[f.key] !== null && record[f.key] !== "")
            .map((f) =>
              h(
                "div",
                { key: f.key, className: "border-b border-neutral-200 pb-1.5" },
                h("div", { className: "text-[10px] font-bold uppercase tracking-wider text-neutral-500" }, f.label),
                h(
                  "div",
                  { className: "mt-0.5 font-bold text-black tabular-nums" },
                  f.type === "currency" || (f.type === "computed" && f.label.includes("₹"))
                    ? formatINR(record[f.key])
                    : String(record[f.key])
                )
              )
            )
        ),
        h(
          "div",
          { className: "mt-12 grid grid-cols-3 gap-8 border-t border-neutral-300 pt-6 text-center text-xs text-neutral-700" },
          ["Prepared By", "Checked / QA / Finance", "Authorised Signatory"].map((sig) =>
            h("div", { key: sig }, h("div", { className: "h-10 border-b border-neutral-400" }), h("p", { className: "mt-1.5 font-bold" }, sig))
          )
        ),
        h(
          "div",
          { className: "mt-8 border-t border-neutral-200 pt-3 text-center text-[10px] text-neutral-500" },
          `${CRAFTON_CONFIG.appName} • ${CRAFTON_CONFIG.companyName} (${CRAFTON_CONFIG.plantState}) • Credit: ${CRAFTON_CONFIG.footerCredit}`
        )
      )
    )
  );
}

const FONT_OPTIONS = [
  { id: "roboto-mono", label: "Roboto Mono", sample: "Technical monospace for precision LFC numbers", css: '"Roboto Mono", monospace' },
  { id: "montreal", label: "Montserrat / Montreal", sample: "Clean geometric sans-serif executive look", css: '"Montserrat", "Neue Montreal", sans-serif' },
  { id: "barlow", label: "Barlow", sample: "Industrial condensed-feel foundry typography", css: '"Barlow", sans-serif' },
  { id: "inter", label: "Inter", sample: "Ultra-legible modern UI & table font", css: '"Inter", sans-serif' },
  { id: "poppins", label: "Poppins", sample: "Friendly rounded geometric enterprise style", css: '"Poppins", sans-serif' },
  { id: "aptos", label: "Aptos Display / Segoe UI", sample: "Crisp Microsoft Office / Excel matching font", css: '"Aptos Display", "Aptos", "Segoe UI", sans-serif' },
];

const THEME_OPTIONS = [
  { id: "green", label: "Black, White & Green", desc: "High-contrast industrial green", swatch: "#16a34a" },
  { id: "orange", label: "Black, White & Orange", desc: "Crafton Technocast classic orange", swatch: "#ea580c" },
  { id: "steel", label: "Midnight Steel & Blue", desc: "Deep slate & steel blue", swatch: "#2563eb" },
  { id: "mono", label: "Classic Monochrome", desc: "Pure black, white & charcoal", swatch: "#262626" },
];

function AppearanceView({ fontId, setFontId, themeId, setThemeId }) {
  return h(
    "div",
    { className: "space-y-6" },
    h(
      "div",
      { className: "rounded-2xl bg-black p-6 text-white shadow-md" },
      h("h2", { className: "text-xl font-bold" }, "Theme & Font Studio"),
      h("p", { className: "mt-1 text-xs text-neutral-300" }, "Customize your Crafton Purchase & Material Control System appearance. Changes apply immediately and save automatically.")
    ),
    h(
      "div",
      { className: "rounded-2xl border border-neutral-200 bg-white p-6 shadow-sm" },
      h("h3", { className: "text-sm font-bold uppercase tracking-wider text-black" }, "Select Color Theme"),
      h(
        "div",
        { className: "mt-4 grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4" },
        THEME_OPTIONS.map((t) =>
          h(
            "button",
            {
              key: t.id,
              onClick: () => setThemeId(t.id),
              className: `flex flex-col items-start rounded-xl border-2 p-4 text-left transition ${
                themeId === t.id ? "border-orange-600 bg-orange-50 shadow-md" : "border-neutral-200 bg-white hover:border-black"
              }`,
            },
            h("div", { className: "flex w-full items-center justify-between" }, h("span", { className: "h-6 w-6 rounded-full border border-black/20", style: { backgroundColor: t.swatch } }), themeId === t.id && h("span", { className: "rounded-full bg-black px-2 py-0.5 text-[10px] font-bold text-white" }, "ACTIVE")),
            h("div", { className: "mt-3 text-sm font-bold text-black" }, t.label),
            h("div", { className: "mt-1 text-xs text-neutral-600" }, t.desc)
          )
        )
      )
    ),
    h(
      "div",
      { className: "rounded-2xl border border-neutral-200 bg-white p-6 shadow-sm" },
      h("h3", { className: "text-sm font-bold uppercase tracking-wider text-black" }, "Select Font Family"),
      h(
        "div",
        { className: "mt-4 grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-3" },
        FONT_OPTIONS.map((f) =>
          h(
            "button",
            {
              key: f.id,
              onClick: () => setFontId(f.id),
              style: { fontFamily: f.css },
              className: `flex flex-col items-start rounded-xl border-2 p-4 text-left transition ${
                fontId === f.id ? "border-orange-600 bg-orange-50 shadow-md" : "border-neutral-200 bg-white hover:border-black"
              }`,
            },
            h("div", { className: "flex w-full items-center justify-between" }, h("span", { className: "text-sm font-bold text-black" }, f.label), fontId === f.id && h("span", { className: "rounded-full bg-black px-2 py-0.5 text-[10px] font-bold text-white" }, "ACTIVE")),
            h("div", { className: "mt-1.5 text-xs text-neutral-600" }, f.sample),
            h("div", { className: "mt-2 text-xs font-bold text-orange-600 tabular-nums" }, "PO-2026-0001 • ₹1,25,000.00")
          )
        )
      )
    )
  );
}

function DashboardView({ onNavigate }) {
  const [data, setData] = useState(null);
  const [loading, setLoading] = useState(true);

  useEffect(() => {
    setData(Store.getDashboardMetrics());
    setLoading(false);
  }, []);

  const kpis = data?.kpis || {};
  const rev = data?.operatingReview || {};

  const kpiCards = [
    { label: "Open Indents", value: kpis.openIndents ?? 0, target: "indents", accent: "border-l-black", icon: "M9 5H7a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-2M9 5a2 2 0 0 0 2 2h2a2 2 0 0 0 2-2M9 5a2 2 0 0 1 2-2h2a2 2 0 0 1 2 2", badgeBg: "bg-black text-white" },
    { label: "Open Purchase Orders", value: kpis.openPos ?? 0, target: "purchase-orders", accent: "border-l-orange-600", icon: "M6 2L3 6v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V6l-3-4zM3 6h18M16 10a4 4 0 0 1-8 0", badgeBg: "bg-orange-600 text-white" },
    { label: "GRNs Awaiting QC", value: kpis.grnsAwaitingQc ?? 0, target: "grns", accent: "border-l-black", icon: "M9 11l3 3L22 4M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11", badgeBg: "bg-black text-white" },
    { label: "Invoices On Hold", value: kpis.invoicesOnHold ?? 0, target: "invoices", accent: "border-l-orange-500", icon: "M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0zM12 9v4M12 17h.01", badgeBg: "bg-orange-100 text-orange-700" },
    {
      label: "Overdue Payments",
      value: kpis.overduePayments ?? 0,
      sub: kpis.overdueMsmeCount ? `${kpis.overdueMsmeCount} MSME` : null,
      target: "payments",
      accent: "border-l-orange-600",
      icon: "M12 8v4l3 3m6-3a9 9 0 1 1-18 0 9 9 0 0 1 18 0z",
      badgeBg: "bg-orange-600 text-white",
    },
    { label: "Open Supplier NCRs", value: kpis.openNcrs ?? 0, target: "ncrs", accent: "border-l-black", icon: "M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z", badgeBg: "bg-black text-white" },
    { label: "Purchase Budget (₹)", value: formatINR(kpis.totalBudget ?? 0), target: "budgets", accent: "border-l-black", isCurrency: true, icon: "M3 3v18h18M18 17V9M13 17V5M8 17v-3", badgeBg: "bg-black text-white" },
    { label: "Actual Invoice Value (₹)", value: formatINR(kpis.actualInvoiceValue ?? 0), target: "invoices", accent: "border-l-orange-600", isCurrency: true, icon: "M12 1v22M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6", badgeBg: "bg-orange-600 text-white" },
  ];

  const budgetVal = toNum(kpis.totalBudget);
  const actualVal = toNum(kpis.actualInvoiceValue);
  const utilPct = budgetVal > 0 ? Math.min(100, Math.round((actualVal / budgetVal) * 100)) : 0;

  const pillars = [
    { num: "01", title: "Procurement Cycle", desc: "Indent ageing, RFQ coverage, quotation competition, approval delays and PO delivery performance.", action: "Go to Indents", target: "indents", metric: `${kpis.openIndents ?? 0} Open Indents • ${kpis.openPos ?? 0} Open POs` },
    { num: "02", title: "Material Availability", desc: "Reorder alerts, stock below minimum, critical foundry material coverage and consumption trends.", action: "View Stock Summary", target: "stock-summary", metric: `${rev.lowStockCount ?? 0} Items Below Reorder / Min` },
    { num: "03", title: "Quality & Traceability", desc: "Incoming inspection pending, supplier rejection rate, heat/lot traceability, MTC/COA compliance & open NCRs.", action: "Open Incoming QC", target: "qc-reports", metric: `${kpis.grnsAwaitingQc ?? 0} Pending QC • ${kpis.openNcrs ?? 0} Open NCRs` },
    { num: "04", title: "Commercial & Budgets", desc: "Landed cost comparison, PO vs invoice variance, freight/packing charges, budget utilisation & savings.", action: "Compare Quotations", target: "comparisons", metric: `${formatINR(kpis.actualInvoiceValue ?? 0)} / ${formatINR(kpis.totalBudget ?? 0)}` },
    { num: "05", title: "Working Capital & MSME", desc: "Supplier due dates, MSMED 45-day payment monitoring, advances, overdue invoices and disputed balances.", action: "Open Payment Tracker", target: "payments", metric: `${kpis.overduePayments ?? 0} Overdue (${kpis.overdueMsmeCount ?? 0} MSME)` },
    { num: "06", title: "Governance & Compliance", desc: "Supplier approval status, GSTIN / Udyam verification, approval limits, document expiry & PO amendments.", action: "Supplier Master", target: "suppliers", metric: `${rev.totalSuppliers ?? 0} Suppliers • ${rev.blacklistedSuppliers ?? 0} Blacklisted` },
  ];

  return h(
    "div",
    { className: "space-y-6" },
    // Executive Hero Banner
    h(
      "div",
      { className: "relative overflow-hidden rounded-2xl border border-neutral-800 bg-gradient-to-br from-black via-neutral-950 to-neutral-900 p-6 text-white shadow-xl sm:p-7" },
      h("div", { className: "pointer-events-none absolute -right-12 -top-12 h-56 w-56 rounded-full bg-orange-600/20 blur-2xl" }),
      h("div", { className: "pointer-events-none absolute right-0 top-0 h-full w-1/3 bg-gradient-to-l from-orange-600/15 to-transparent" }),
      h(
        "div",
        { className: "relative flex flex-col justify-between gap-5 md:flex-row md:items-center" },
        h(
          "div",
          null,
          h("h2", { className: "text-2xl font-extrabold tracking-tight text-white sm:text-3xl" }, "Crafton Purchase System"),
          h(
            "p",
            { className: "mt-2.5 max-w-2xl text-xs leading-relaxed text-neutral-300 sm:text-sm" },
            "Real-time procurement, incoming QC, heat/lot inventory, GST 3-way match, and MSMED 45-day payment monitoring."
          )
        ),
        h(
          "div",
          { className: "flex flex-wrap gap-2.5" },
          h(
            "button",
            {
              onClick: () => onNavigate("how-to-use"),
              className: "rounded-xl border border-neutral-700 bg-neutral-900/90 px-4 py-2.5 text-xs font-bold text-white transition hover:border-orange-500 hover:bg-neutral-800",
            },
            "How to Use Guide"
          ),
          h(
            "button",
            {
              onClick: () => onNavigate("suppliers"),
              className: "rounded-xl bg-orange-600 px-4 py-2.5 text-xs font-bold text-white shadow-md transition hover:bg-orange-500",
            },
            "+ Add Supplier / Master"
          )
        )
      ),
      // Budget Utilisation Strip
      h(
        "div",
        { className: "relative mt-5 grid grid-cols-1 gap-3 border-t border-neutral-800 pt-4 sm:grid-cols-3" },
        h(
          "div",
          { className: "flex items-center justify-between rounded-xl bg-white/5 px-3.5 py-2.5" },
          h("span", { className: "text-[11px] font-semibold text-neutral-400" }, "Registered Suppliers"),
          h("span", { className: "text-sm font-bold text-white tabular-nums" }, loading ? "—" : rev.totalSuppliers ?? 0)
        ),
        h(
          "div",
          { className: "flex items-center justify-between rounded-xl bg-white/5 px-3.5 py-2.5" },
          h("span", { className: "text-[11px] font-semibold text-neutral-400" }, "Catalogued Items"),
          h("span", { className: "text-sm font-bold text-white tabular-nums" }, loading ? "—" : rev.totalItems ?? 0)
        ),
        h(
          "div",
          { className: "rounded-xl bg-white/5 px-3.5 py-2.5" },
          h(
            "div",
            { className: "flex items-center justify-between text-[11px] font-semibold" },
            h("span", { className: "text-neutral-400" }, "Budget Utilisation"),
            h("span", { className: "text-orange-400 tabular-nums" }, `${utilPct}%`)
          ),
          h(
            "div",
            { className: "mt-1.5 h-1.5 w-full overflow-hidden rounded-full bg-neutral-800" },
            h("div", { className: "h-full rounded-full bg-orange-500 transition-all", style: { width: `${utilPct}%` } })
          )
        )
      )
    ),
    // 8 KPI Cards
    h(
      "div",
      null,
      h(
        "div",
        { className: "mb-3 flex flex-wrap items-center justify-between gap-2" },
        h("h2", { className: "text-xs font-bold uppercase tracking-wider text-neutral-600" }, "Purchase Department • Live Control KPIs"),
        h("span", { className: "text-xs text-neutral-500" }, "Click any card to open its register")
      ),
      h(
        "div",
        { className: "grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4" },
        kpiCards.map((c) =>
          h(
            "button",
            {
              key: c.label,
              onClick: () => onNavigate(c.target),
              className: `group flex flex-col justify-between rounded-2xl border border-neutral-200 border-l-4 bg-white p-5 text-left shadow-sm transition-all duration-150 hover:-translate-y-0.5 hover:border-orange-500 hover:shadow-lg ${c.accent}`,
            },
            h(
              "div",
              { className: "flex items-center justify-between gap-2" },
              h("span", { className: "text-[11px] font-bold uppercase tracking-wide text-neutral-500 group-hover:text-black" }, c.label),
              h("span", { className: `flex h-8 w-8 shrink-0 items-center justify-center rounded-xl ${c.badgeBg}` }, h(SvgIcon, { path: c.icon, className: "h-4 w-4" }))
            ),
            h(
              "div",
              { className: "mt-3 flex items-baseline justify-between gap-2" },
              h("span", { className: `font-extrabold text-black tabular-nums ${c.isCurrency ? "text-xl" : "text-3xl"}` }, loading ? "—" : c.value),
              c.sub ? h("span", { className: "rounded-full bg-orange-600 px-2.5 py-0.5 text-[10px] font-bold text-white" }, c.sub) : null
            )
          )
        )
      )
    ),
    // 6 Operating Review Pillars
    h(
      "div",
      null,
      h("h2", { className: "mb-3 text-xs font-bold uppercase tracking-wider text-neutral-600" }, "Operating Review Controls"),
      h(
        "div",
        { className: "grid grid-cols-1 gap-4 md:grid-cols-2 xl:grid-cols-3" },
        pillars.map((p) =>
          h(
            "div",
            { key: p.title, className: "group flex flex-col justify-between rounded-2xl border border-neutral-200 bg-white p-5 shadow-sm transition hover:border-black hover:shadow-md" },
            h(
              "div",
              null,
              h(
                "div",
                { className: "flex items-center justify-between" },
                h(
                  "div",
                  { className: "flex items-center gap-2.5" },
                  h("span", { className: "flex h-7 w-7 items-center justify-center rounded-lg bg-black text-[11px] font-extrabold text-white group-hover:bg-orange-600 transition" }, p.num),
                  h("h3", { className: "text-sm font-bold text-black" }, p.title)
                ),
                h("span", { className: "h-2 w-2 rounded-full bg-orange-600" })
              ),
              h("p", { className: "mt-2.5 text-xs leading-relaxed text-neutral-600" }, p.desc)
            ),
            h(
              "div",
              { className: "mt-4 flex items-center justify-between gap-2 border-t border-neutral-100 pt-3" },
              h("span", { className: "text-xs font-bold text-neutral-800 tabular-nums" }, p.metric),
              h(
                "button",
                { onClick: () => onNavigate(p.target), className: "whitespace-nowrap text-xs font-bold text-orange-600 hover:text-black" },
                `${p.action} →`
              )
            )
          )
        )
      )
    ),
    // Material Reorder Alerts Preview on Dashboard
    rev.lowStockItems &&
      rev.lowStockItems.length > 0 &&
      h(
        "div",
        { className: "rounded-2xl border border-orange-300 bg-white p-5 shadow-sm" },
        h(
          "div",
          { className: "mb-3 flex items-center justify-between" },
          h("h3", { className: "text-sm font-bold text-black" }, `Material Reorder Alerts (${rev.lowStockCount})`),
          h("button", { onClick: () => onNavigate("stock-summary"), className: "text-xs font-bold text-orange-600 hover:underline" }, "View Stock Summary →")
        ),
        h(
          "div",
          { className: "overflow-x-auto" },
          h(
            "table",
            { className: "w-full text-left text-xs" },
            h(
              "thead",
              { className: "border-b border-neutral-200 text-neutral-500" },
              h("tr", null, ["Item Code", "Description", "Available", "Reorder Level", "Status"].map((c) => h("th", { key: c, className: "py-2 pr-4" }, c)))
            ),
            h(
              "tbody",
              null,
              rev.lowStockItems.map((it) =>
                h(
                  "tr",
                  { key: it.itemCode, className: "border-b border-neutral-100" },
                  h("td", { className: "py-2 pr-4 font-bold" }, it.itemCode),
                  h("td", { className: "py-2 pr-4" }, it.itemDescription),
                  h("td", { className: "py-2 pr-4 tabular-nums" }, `${it.availableQty} ${it.uom}`),
                  h("td", { className: "py-2 pr-4 tabular-nums" }, `${it.reorderLevel} ${it.uom}`),
                  h("td", { className: "py-2" }, h("span", { className: `rounded-full px-2 py-0.5 text-[10px] font-bold ${badgeClass(it.stockStatus)}` }, it.stockStatus))
                )
              )
            )
          )
        )
      )
  );
}

function StockSummaryView({ onRaiseIndent }) {
  const [rows, setRows] = useState([]);
  const [loading, setLoading] = useState(true);
  const [search, setSearch] = useState("");
  const [statusFilter, setStatusFilter] = useState("ALL");

  const load = () => {
    setLoading(true);
    setRows(Store.getStockSummaryRows());
    setLoading(false);
  };

  useEffect(() => {
    load();
  }, []);

  const filtered = rows.filter((r) => {
    const q = search.toLowerCase();
    const okSearch = !q || r.itemCode.toLowerCase().includes(q) || r.itemDescription.toLowerCase().includes(q) || r.purchaseCategory.toLowerCase().includes(q);
    const okStatus = statusFilter === "ALL" || r.stockStatus === statusFilter;
    return okSearch && okStatus;
  });

  const exportExcel = async () => {
    const headers = [
      "Item Code",
      "Description",
      "Category",
      "UOM",
      "On Hand Qty",
      "Min Stock",
      "Reorder Level",
      "Suggested Order Qty",
      "Last Purchase Rate (₹)",
      "Batch Stock Value (₹)",
      "Stock Status",
    ];
    const dataRows = filtered.map((r) => [
      r.itemCode,
      r.itemDescription,
      r.purchaseCategory,
      r.uom,
      r.onHandQty,
      r.minStock,
      r.reorderLevel,
      r.suggestedOrderQty,
      r.lastPurchaseRate,
      r.exactStockValue,
      r.stockStatus,
    ]);
    await downloadFormattedExcelTable({
      sheetName: "Stock Summary",
      fileName: `Crafton_Stock_Summary_${new Date().toISOString().slice(0, 10)}.xlsx`,
      headers,
      rows: dataRows,
    });
  };

  return h(
    "div",
    { className: "space-y-4" },
    h(
      "div",
      { className: "flex flex-col justify-between gap-3 rounded-xl border border-neutral-200 bg-white px-5 py-3.5 shadow-sm lg:flex-row lg:items-center" },
      h(
        "div",
        { className: "group relative inline-flex items-center gap-2 cursor-help" },
        h("h2", { className: "text-lg font-bold text-black" }, "Stock Summary & Reorder Alerts"),
        h("span", { className: "inline-flex h-5 w-5 items-center justify-center rounded-full border border-neutral-300 bg-neutral-100 text-[10px] font-bold text-neutral-600 group-hover:border-green-600 group-hover:text-green-700" }, "i"),
        h(
          "div",
          { className: "pointer-events-none absolute left-0 top-full z-30 mt-2 hidden w-80 rounded-xl border border-green-600 bg-black p-3 text-[11px] leading-relaxed text-white shadow-xl group-hover:block" },
          "Live balances computed from Item Master + Stock Ledger movements."
        )
      ),
      h(
        "div",
        { className: "flex gap-2" },
        h("button", { onClick: load, className: "rounded-lg border border-neutral-300 bg-white px-3.5 py-2 text-xs font-bold text-black hover:bg-neutral-100" }, "Refresh"),
        h("button", { onClick: exportExcel, className: "rounded-lg bg-black px-3.5 py-2 text-xs font-bold text-white hover:bg-neutral-800" }, "Export Excel")
      )
    ),
    h(
      "div",
      { className: "flex flex-wrap gap-3" },
      h("input", {
        value: search,
        onChange: (e) => setSearch(e.target.value),
        placeholder: "Search Item Code, Description, or Category...",
        className: "min-w-[220px] flex-1 rounded-xl border border-neutral-300 bg-white px-4 py-2.5 text-xs focus:border-orange-600 focus:outline-none",
      }),
      h(
        "select",
        {
          value: statusFilter,
          onChange: (e) => setStatusFilter(e.target.value),
          className: "rounded-xl border border-neutral-300 bg-white px-3 py-2.5 text-xs font-bold text-black focus:border-orange-600 focus:outline-none",
        },
        ["ALL", "Critical / Out of Stock", "Below Min", "Reorder Now", "Healthy", "Overstock"].map((s) =>
          h("option", { key: s, value: s }, s === "ALL" ? "All Stock Statuses" : s)
        )
      )
    ),
    h(
      "div",
      { className: "overflow-x-auto rounded-xl border border-neutral-200 bg-white shadow-sm" },
      h(
        "table",
        { className: "w-full text-left text-xs" },
        h(
          "thead",
          { className: "border-b border-neutral-200 bg-black text-[11px] font-bold uppercase text-white" },
          h(
            "tr",
            null,
            ["Item Code", "Description", "Category", "On Hand", "Min / Reorder", "Suggested Order", "Batch Stock Value", "Status", "Action"].map((col) =>
              h("th", { key: col, className: "whitespace-nowrap px-4 py-3" }, col)
            )
          )
        ),
        h(
          "tbody",
          { className: "divide-y divide-neutral-100" },
          loading
            ? h("tr", null, h("td", { colSpan: 9, className: "px-4 py-8 text-center text-neutral-500" }, "Calculating stock summary..."))
            : filtered.length === 0
            ? h("tr", null, h("td", { colSpan: 9, className: "px-4 py-10 text-center text-neutral-500" }, "No items found. Add items in Item Master first."))
            : filtered.map((r) =>
                h(
                  "tr",
                  { key: r.id, className: "hover:bg-orange-50/40" },
                  h("td", { className: "px-4 py-3 font-bold text-black" }, r.itemCode),
                  h("td", { className: "px-4 py-3 font-medium" }, r.itemDescription),
                  h("td", { className: "px-4 py-3 text-neutral-600" }, r.purchaseCategory),
                  h("td", { className: "px-4 py-3 tabular-nums font-bold" }, `${r.onHandQty} ${r.uom}`),
                  h("td", { className: "px-4 py-3 tabular-nums text-neutral-600" }, `${r.minStock} / ${r.reorderLevel}`),
                  h("td", { className: "px-4 py-3 tabular-nums font-bold text-orange-600" }, r.suggestedOrderQty > 0 ? `${r.suggestedOrderQty} ${r.uom}` : "—"),
                  h("td", { className: "px-4 py-3 tabular-nums font-bold text-black" }, r.exactStockValue > 0 ? formatINR(r.exactStockValue) : "—"),
                  h("td", { className: "px-4 py-3" }, h("span", { className: `rounded-full px-2.5 py-0.5 text-[11px] font-bold ${badgeClass(r.stockStatus)}` }, r.stockStatus)),
                  h(
                    "td",
                    { className: "px-4 py-3" },
                    h(
                      "button",
                      {
                        onClick: () =>
                          onRaiseIndent({
                            indentDate: new Date().toISOString().slice(0, 10),
                            itemCode: r.itemCode,
                            itemDescription: r.itemDescription,
                            qtyRequired: r.suggestedOrderQty || r.reorderLevel || 1,
                            uom: r.uom,
                            estimatedRate: r.lastPurchaseRate,
                            preferredSupplier: r.preferredSupplierId,
                            priority: r.criticalItem === "Yes" ? "Critical" : "High",
                            approvalStatus: "Draft",
                          }),
                        className: "rounded-lg bg-orange-600 px-3 py-1 text-[11px] font-bold text-white hover:bg-orange-500",
                      },
                      "+ Raise Indent"
                    )
                  )
                )
              )
        )
      )
    )
  );
}

function GuidesView({ mode, onNavigate }) {
  if (mode === "how-to-use") {
    return h(
      "div",
      { className: "space-y-6" },
      h(
        "div",
        { className: "rounded-2xl bg-black p-6 text-white shadow-md" },
        h("div", { className: "inline-block rounded-full bg-orange-600 px-3 py-0.5 text-[10px] font-bold uppercase tracking-wider text-white" }, "Operating Manual"),
        h("h2", { className: "mt-2 text-xl font-bold" }, "How to Use Crafton Purchase System"),
        h(
          "p",
          { className: "mt-1 text-xs text-neutral-300" },
          "Complete step-by-step operating manual for Crafton Cast (Gujarat Foundry) — from Master Setup to 3-Way Match & MSME Payments."
        )
      ),
      h(
        "div",
        { className: "grid grid-cols-1 gap-4 lg:grid-cols-2" },
        HOW_TO_USE_STEPS.map((s) =>
          h(
            "div",
            { key: s.step, className: "flex flex-col justify-between rounded-xl border border-neutral-200 bg-white p-5 shadow-sm transition hover:border-orange-500" },
            h(
              "div",
              null,
              h(
                "div",
                { className: "flex items-center gap-2.5 text-xs font-bold uppercase tracking-wider text-orange-600" },
                h("span", { className: "flex h-6 w-6 items-center justify-center rounded-full bg-black text-xs font-bold text-white" }, s.step),
                s.module
              ),
              h("h3", { className: "mt-3 text-base font-bold text-black" }, s.title),
              h("p", { className: "mt-1.5 text-xs leading-relaxed text-neutral-600" }, s.description),
              h(
                "ul",
                { className: "mt-3 space-y-1.5" },
                s.tips.map((tip, i) =>
                  h("li", { key: i, className: "flex items-start gap-2 text-xs text-neutral-800" }, h("span", { className: "font-bold text-orange-600" }, "■"), h("span", null, tip))
                )
              )
            ),
            h(
              "div",
              { className: "mt-4 border-t border-neutral-100 pt-3" },
              h(
                "button",
                { onClick: () => onNavigate(s.target), className: "text-xs font-bold text-orange-600 hover:text-black" },
                `Open ${s.module} →`
              )
            )
          )
        )
      )
    );
  }

  return h(
    "div",
    { className: "space-y-4" },
    h(
      "div",
      { className: "rounded-2xl bg-black p-6 text-white shadow-md" },
      h("h2", { className: "text-lg font-bold" }, "Statutory & Indian Foundry Reference Guide"),
      h("p", { className: "mt-1 text-xs text-neutral-300" }, "Official CBIC GST, MSMED Act 45-Day Payment, MSME Samadhaan, and BIS Foundry Standards (IS 210, IS 1865, Silica Sand).")
    ),
    h(
      "div",
      { className: "grid grid-cols-1 gap-4 md:grid-cols-2" },
      STATUTORY_GUIDES.map((g) =>
        h(
          "div",
          { key: g.topic, className: "flex flex-col justify-between rounded-xl border border-neutral-200 bg-white p-5 shadow-sm" },
          h(
            "div",
            null,
            h(
              "div",
              { className: "flex items-center justify-between gap-2" },
              h("h3", { className: "text-sm font-bold text-black" }, g.topic),
              h("span", { className: "rounded-full bg-black px-2.5 py-0.5 text-[10px] font-bold text-white" }, g.source)
            ),
            h("p", { className: "mt-2 text-xs leading-relaxed text-neutral-700" }, g.control),
            h("p", { className: "mt-2 rounded-lg border border-orange-200 bg-orange-50 p-2.5 text-[11px] text-neutral-900" }, h("strong", null, "Note: "), g.note)
          ),
          h(
            "div",
            { className: "mt-3 border-t border-neutral-100 pt-3" },
            h("a", { href: g.url, target: "_blank", rel: "noopener noreferrer", className: "text-xs font-bold text-orange-600 hover:underline" }, "Open Official Reference ↗")
          )
        )
      )
    )
  );
}

function ModuleWorkspace({ moduleSlug, authUser, initialDraft, onClearDraft, onTransition }) {
  const mod = MODULE_MAP.get(moduleSlug);
  const [records, setRecords] = useState([]);
  const [loading, setLoading] = useState(true);
  const [search, setSearch] = useState("");
  const [modalOpen, setModalOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [formData, setFormData] = useState({});
  const [saving, setSaving] = useState(false);
  const [errorMsg, setErrorMsg] = useState(null);
  const [printRecord, setPrintRecord] = useState(null);
  const [relations, setRelations] = useState({});

  const loadRecords = async () => {
    setLoading(true);
    try {
      setRecords(Store.listRecords(moduleSlug));
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    loadRecords();
    const relModules = Array.from(new Set(mod.fields.map((f) => f.relationModule).filter(Boolean)));
    const map = {};
    for (const rm of relModules) map[rm] = Store.listRecords(rm);
    setRelations(map);
  }, [moduleSlug]);

  useEffect(() => {
    if (initialDraft) {
      setEditingId(null);
      setFormData(initialDraft);
      setErrorMsg(null);
      setModalOpen(true);
      onClearDraft?.();
    }
  }, [initialDraft, onClearDraft]);

  const tableFields = useMemo(() => mod.fields.filter((f) => f.showInTable), [mod]);
  const filteredRecords = useMemo(() => {
    if (!search.trim()) return records;
    const q = search.toLowerCase();
    return records.filter((r) => Object.values(r.data).some((v) => String(v ?? "").toLowerCase().includes(q)));
  }, [records, search]);

  const liveFormData = useMemo(() => {
    const d = { ...formData };
    if (moduleSlug === "indents") {
      d.estimatedValue = round2(toNum(d.qtyRequired) * toNum(d.estimatedRate));
    } else if (moduleSlug === "comparisons") {
      Object.assign(
        d,
        computeQuoteComparison({
          quotedQty: toNum(d.quotedQty),
          basicRate: toNum(d.basicRate),
          discountPerUnit: toNum(d.discountPerUnit),
          packingPerUnit: toNum(d.packingPerUnit),
          freightPerUnit: toNum(d.freightPerUnit),
          insurancePerUnit: toNum(d.insurancePerUnit),
          otherChargesPerUnit: toNum(d.otherChargesPerUnit),
          gstRateStr: String(d.gstRate || "18%"),
          qualityScore: toNum(d.qualityScore),
          commercialScore: toNum(d.commercialScore),
        })
      );
    } else if (moduleSlug === "purchase-orders") {
      Object.assign(
        d,
        computePurchaseOrderTotals({
          qtyOrdered: toNum(d.qtyOrdered),
          basicRate: toNum(d.basicRate),
          discount: toNum(d.discount),
          packing: toNum(d.packing),
          freight: toNum(d.freight),
          otherCharges: toNum(d.otherCharges),
          gstRateStr: String(d.gstRate || "18%"),
          supplierState: String(d.supplierState || ""),
        })
      );
    } else if (moduleSlug === "grns") {
      Object.assign(d, computeGrnQuantities({ poQty: toNum(d.poQty), receivedQty: toNum(d.receivedQty) }));
    } else if (moduleSlug === "stock-ledger") {
      const net = round2(toNum(d.qtyIn) - toNum(d.qtyOut));
      d.netQty = net;
      d.movementValue = round2(net * toNum(d.unitRate));
    } else if (moduleSlug === "invoices") {
      d.invoiceTotal = round2(toNum(d.taxableValue) + toNum(d.cgst) + toNum(d.sgst) + toNum(d.igst) + toNum(d.otherCharges) - toNum(d.tdsTcs));
      d.paymentDueDateMsme = computeMsmeDueDate({
        acceptanceDate: String(d.acceptanceDate || ""),
        contractualDueDate: String(d.dueDate || ""),
        msmeClass: String(d.msmeClass || ""),
      }).effectiveDueDate;
    } else if (moduleSlug === "payments") {
      Object.assign(
        d,
        computePaymentMetrics({
          invoiceAmount: toNum(d.invoiceAmount),
          advancePaid: toNum(d.advancePaid),
          otherPayments: toNum(d.otherPayments),
          effectiveDueDate: String(d.msmePaymentDueDate || d.contractualDueDate || ""),
          paymentStatus: String(d.paymentStatus || ""),
        })
      );
    } else if (moduleSlug === "budgets") {
      const b = toNum(d.budget);
      const a = toNum(d.actualInvoiceValue);
      d.varianceVsBudget = round2(b - a);
      d.utilisationPct = b > 0 ? round2((a / b) * 100) : 0;
    } else if (moduleSlug === "imports") {
      Object.assign(
        d,
        computeImportLandedCost({
          foreignValue: toNum(d.foreignCurrencyValue),
          exchangeRate: toNum(d.exchangeRate),
          bcd: toNum(d.bcd),
          sws: toNum(d.sws),
          igstImport: toNum(d.igstOnImport),
          chaCharges: toNum(d.chaCharges),
          freight: toNum(d.oceanAirFreight),
          insurance: toNum(d.insurance),
          portCharges: toNum(d.portCfsCharges),
          inlandFreight: toNum(d.inlandFreight),
        })
      );
    } else if (moduleSlug === "transport") {
      d.totalFreight = round2(toNum(d.freightAmount) + toNum(d.detention) + toNum(d.otherCharges));
    } else if (moduleSlug === "material-issues") {
      const preview = Store.previewMaterialIssueCost({
        itemCode: String(d.itemCode || ""),
        qtyIssued: toNum(d.qtyIssued),
        batchHeatLotNo: String(d.batchHeatLotNo || ""),
      });
      d.totalIssueCost = preview.totalIssueCost;
      d.costBreakdown = preview.costBreakdown;
    }
    return d;
  }, [formData, moduleSlug]);

  const handleFieldChange = (key, value) => {
    setFormData((prev) => {
      const next = { ...prev, [key]: value };
      if (key === "supplierId" && relations["suppliers"]) {
        const sup = relations["suppliers"].find((s) => s.docNo === value);
        if (sup) {
          next.supplierName = sup.data.legalName || "";
          if (moduleSlug === "purchase-orders") {
            next.supplierGstin = sup.data.gstin || "";
            next.supplierState = sup.data.state || "Gujarat";
          }
          if (moduleSlug === "invoices") {
            next.gstin = sup.data.gstin || "";
            next.msmeClass = sup.data.msmeClass || "";
            next.msmeSupplier = sup.data.msmeClass === "Micro" || sup.data.msmeClass === "Small" ? "Yes" : "No";
          }
        }
      }
      if (key === "itemCode" && relations["items"]) {
        const itm = relations["items"].find((i) => i.docNo === value);
        if (itm) {
          next.itemDescription = itm.data.itemDescription || "";
          next.uom = itm.data.uom || "";
          if (itm.data.specificationGrade) next.specificationGrade = itm.data.specificationGrade;
          if (itm.data.gstRate) next.gstRate = itm.data.gstRate;
          if (moduleSlug === "indents" && itm.data.lastPurchaseRate) next.estimatedRate = itm.data.lastPurchaseRate;
          if (moduleSlug === "purchase-orders" && itm.data.lastPurchaseRate) next.basicRate = itm.data.lastPurchaseRate;
        }
      }
      if (key === "poNo" && relations["purchase-orders"]) {
        const po = relations["purchase-orders"].find((p) => p.docNo === value);
        if (po) {
          next.supplierId = po.data.supplierId || "";
          next.supplierName = po.data.supplierName || "";
          next.itemCode = po.data.itemCode || "";
          next.itemDescription = po.data.itemDescription || "";
          next.uom = po.data.uom || "";
          if (moduleSlug === "grns") next.poQty = po.data.qtyOrdered || 0;
        }
      }
      return next;
    });
  };

  const openNew = () => {
    setEditingId(null);
    const today = new Date().toISOString().slice(0, 10);
    const defaults = {};
    for (const f of mod.fields) {
      if (f.type === "date" && f.required) defaults[f.key] = today;
    }
    if (moduleSlug === "suppliers") {
      defaults.country = "India";
      defaults.state = "Gujarat";
      defaults.currency = "INR";
      defaults.approvedSupplier = "Yes";
      defaults.blacklisted = "No";
    }
    if (moduleSlug === "material-issues") {
      defaults.issuedBy = authUser || "Purchase Manager";
    }
    setFormData(defaults);
    setErrorMsg(null);
    setModalOpen(true);
  };

  const handleSave = async (e) => {
    e.preventDefault();
    setSaving(true);
    setErrorMsg(null);
    try {
      if (editingId) {
        Store.updateRecord(moduleSlug, editingId, liveFormData);
      } else {
        Store.createRecord(moduleSlug, liveFormData);
      }
      setModalOpen(false);
      await loadRecords();
    } catch (saveErr) {
      setErrorMsg(saveErr.message || "Failed to save record");
    } finally {
      setSaving(false);
    }
  };

  const handleDelete = async (id) => {
    if (!confirm("Delete this record permanently?")) return;
    Store.deleteRecord(moduleSlug, id);
    await loadRecords();
  };

  const fileInputRef = React.useRef(null);
  const [importStatus, setImportStatus] = useState(null);

  const exportSheet = async (fmt) => {
    const headers = mod.fields.map((f) => f.label);
    const dataRows = filteredRecords.map((r) =>
      mod.fields.map((f) => {
        const val = r.data[f.key];
        return val === undefined || val === null ? "" : val;
      })
    );

    if (fmt === "csv") {
      if (!window.XLSX) return;
      const ws = window.XLSX.utils.aoa_to_sheet([headers, ...dataRows]);
      const csvText = window.XLSX.utils.sheet_to_csv(ws);
      const blob = new Blob(["\uFEFF" + csvText], { type: "text/csv;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `Crafton_${mod.slug}_${new Date().toISOString().slice(0, 10)}.csv`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      return;
    }

    await downloadFormattedExcelTable({
      sheetName: mod.shortTitle,
      fileName: `Crafton_${mod.slug}_${new Date().toISOString().slice(0, 10)}.xlsx`,
      headers,
      rows: dataRows,
    });
  };

  const handleImportFile = async (e) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file || !window.XLSX) return;

    try {
      const buf = await file.arrayBuffer();
      const wb = window.XLSX.read(buf, { type: "array" });
      const sheetName = wb.SheetNames[0];
      const ws = wb.Sheets[sheetName];
      const rawRows = window.XLSX.utils.sheet_to_json(ws, { defval: "" });
      if (!rawRows.length) {
        setImportStatus({ type: "error", text: "The selected file has no data rows." });
        return;
      }

      // Map either exact Label or exact Key (case-insensitive) to module field keys
      const labelToKey = new Map();
      for (const f of mod.fields) {
        labelToKey.set(f.label.trim().toLowerCase(), f.key);
        labelToKey.set(f.key.trim().toLowerCase(), f.key);
      }

      const mappedRows = rawRows.map((row) => {
        const obj = {};
        for (const [colName, val] of Object.entries(row)) {
          const key = labelToKey.get(String(colName).trim().toLowerCase());
          if (key && val !== "") {
            obj[key] = val;
          }
        }
        return obj;
      });

      const json = Store.importRows(moduleSlug, mappedRows);
      setImportStatus({
        type: "success",
        text: `Imported ${json.imported} record(s) into ${mod.title}.${json.errors?.length ? ` (${json.errors.length} skipped)` : ""}`,
      });
      await loadRecords();
    } catch {
      setImportStatus({ type: "error", text: "Could not read file. Please export the template first and use .xlsx or .csv format." });
    }
  };

  return h(
    "div",
    { className: "space-y-4" },
    h(
      "div",
      { className: "flex flex-col justify-between gap-3 rounded-2xl border border-neutral-200 bg-white px-5 py-3.5 shadow-sm lg:flex-row lg:items-center" },
      h(
        "div",
        { className: "group relative inline-flex items-center gap-2 cursor-help" },
        h("h2", { className: "text-lg font-bold text-black" }, mod.title),
        h("span", { className: "inline-flex h-5 w-5 items-center justify-center rounded-full border border-neutral-300 bg-neutral-100 text-[10px] font-bold text-neutral-600 group-hover:border-green-600 group-hover:text-green-700" }, "i"),
        h(
          "div",
          { className: "pointer-events-none absolute left-0 top-full z-30 mt-2 hidden w-80 rounded-xl border border-green-600 bg-black p-3 text-[11px] leading-relaxed text-white shadow-xl group-hover:block" },
          mod.description
        )
      ),
      h(
        "div",
        { className: "flex flex-wrap items-center gap-2 lg:flex-nowrap" },
        h("input", {
          ref: fileInputRef,
          type: "file",
          accept: ".xlsx,.xls,.csv",
          onChange: handleImportFile,
          className: "hidden",
        }),
        h(
          "div",
          { className: "group relative inline-block" },
          h(
            "button",
            {
              onClick: () => fileInputRef.current?.click(),
              title: "Please export the Excel/CSV file first to get the exact column format, fill in your data, and import it here.",
              className: "rounded-xl border border-black bg-white px-3.5 py-2 text-xs font-bold text-black hover:bg-neutral-100",
            },
            "Import (.xlsx / .csv)"
          ),
          h(
            "div",
            {
              className: "pointer-events-none absolute left-0 top-full z-30 mt-2 hidden w-72 rounded-xl border border-orange-500 bg-black p-3 text-[11px] leading-relaxed text-white shadow-xl group-hover:block sm:left-auto sm:right-0",
            },
            h("div", { className: "font-bold text-orange-400" }, "Import Format Tip"),
            h("div", { className: "mt-0.5 text-neutral-200" }, "Please export the Excel or CSV file first to get the exact column names, add your rows in that format, and then import it here.")
          )
        ),
        h("button", { onClick: () => exportSheet("xlsx"), className: "rounded-xl border border-neutral-300 bg-white px-3.5 py-2 text-xs font-bold text-black hover:bg-neutral-100" }, "Export Excel"),
        h("button", { onClick: () => exportSheet("csv"), className: "rounded-xl border border-neutral-300 bg-white px-3.5 py-2 text-xs font-bold text-black hover:bg-neutral-100" }, "Export CSV"),
        h("button", { onClick: openNew, className: "rounded-xl bg-orange-600 px-4 py-2 text-xs font-bold text-white shadow-sm hover:bg-orange-500" }, `+ New ${mod.shortTitle}`)
      )
    ),
    importStatus &&
      h(
        "div",
        {
          className: `flex items-center justify-between rounded-xl border px-4 py-2.5 text-xs font-bold ${
            importStatus.type === "error"
              ? "border-orange-400 bg-orange-50 text-orange-900"
              : "border-black bg-neutral-900 text-white"
          }`,
        },
        h("span", null, importStatus.text),
        h("button", { onClick: () => setImportStatus(null), className: "ml-4 text-xs underline" }, "Dismiss")
      ),
    h("input", {
      value: search,
      onChange: (e) => setSearch(e.target.value),
      placeholder: `Search ${mod.title} by ID, supplier, item, or status...`,
      className: "w-full rounded-xl border border-neutral-300 bg-white px-4 py-2.5 text-xs focus:border-orange-600 focus:outline-none",
    }),
    h(
      "div",
      { className: "overflow-x-auto rounded-2xl border border-neutral-200 bg-white shadow-sm" },
      h(
        "table",
        { className: "w-full text-left text-xs" },
        h(
          "thead",
          { className: "border-b border-neutral-200 bg-black text-[11px] font-bold uppercase text-white" },
          h(
            "tr",
            null,
            tableFields.map((f) => h("th", { key: f.key, className: "whitespace-nowrap px-4 py-3.5" }, f.label)),
            h("th", { className: "whitespace-nowrap px-4 py-3.5 text-right" }, "Actions")
          )
        ),
        h(
          "tbody",
          { className: "divide-y divide-neutral-100" },
          loading
            ? h("tr", null, h("td", { colSpan: tableFields.length + 1, className: "px-4 py-8 text-center text-neutral-500" }, "Loading records..."))
            : filteredRecords.length === 0
            ? h("tr", null, h("td", { colSpan: tableFields.length + 1, className: "px-4 py-12 text-center text-neutral-500" }, `No records yet in ${mod.title}. Click "+ New ${mod.shortTitle}" to add one.`))
            : filteredRecords.map((row) =>
                h(
                  "tr",
                  { key: row.id, className: "hover:bg-orange-50/40" },
                  tableFields.map((f) => {
                    const val = row.data[f.key];
                    const isStatus = ["status", "recommended", "passFail", "disposition", "blacklisted", "approvedSupplier", "priority", "rating"].some((k) =>
                      f.key.toLowerCase().includes(k.toLowerCase())
                    );
                    return h(
                      "td",
                      { key: f.key, className: "whitespace-nowrap px-4 py-3 tabular-nums" },
                      f.key === mod.idField
                        ? h("span", { className: "font-bold text-black" }, String(val ?? ""))
                        : isStatus && val
                        ? h("span", { className: `inline-block rounded-full px-2.5 py-0.5 text-[11px] font-bold ${badgeClass(val)}` }, String(val))
                        : f.type === "currency" || (f.type === "computed" && f.label.includes("₹"))
                        ? formatINR(val)
                        : String(val ?? "—")
                    );
                  }),
                  h(
                    "td",
                    { className: "whitespace-nowrap px-4 py-3 text-right" },
                    h(
                      "div",
                      { className: "inline-flex items-center gap-1.5" },
                      moduleSlug === "indents" &&
                        h(
                          "button",
                          {
                            onClick: () =>
                              onTransition("rfqs", {
                                rfqDate: new Date().toISOString().slice(0, 10),
                                indentNo: row.docNo,
                                itemCode: row.data.itemCode,
                                itemDescription: row.data.itemDescription,
                                qty: row.data.qtyRequired,
                                uom: row.data.uom,
                                requiredDeliveryDate: row.data.requiredByDate,
                              }),
                            className: "rounded-lg bg-black px-2.5 py-1 text-[11px] font-bold text-white hover:bg-neutral-800",
                          },
                          "→ RFQ"
                        ),
                      moduleSlug === "comparisons" &&
                        h(
                          "button",
                          {
                            onClick: () =>
                              onTransition("purchase-orders", {
                                poDate: new Date().toISOString().slice(0, 10),
                                rfqComparisonId: row.docNo,
                                supplierId: row.data.supplierId,
                                supplierName: row.data.supplierName,
                                itemCode: row.data.itemCode,
                                qtyOrdered: row.data.quotedQty,
                                uom: row.data.uom,
                                basicRate: row.data.basicRate,
                                gstRate: row.data.gstRate,
                                paymentTerms: row.data.paymentTerms,
                                approvalStatus: "Draft",
                                poStatus: "Draft",
                              }),
                            className: "rounded-lg bg-orange-600 px-2.5 py-1 text-[11px] font-bold text-white hover:bg-orange-500",
                          },
                          "→ PO"
                        ),
                      moduleSlug === "purchase-orders" &&
                        h(
                          "button",
                          {
                            onClick: () =>
                              onTransition("grns", {
                                receiptDate: new Date().toISOString().slice(0, 10),
                                poNo: row.docNo,
                                supplierId: row.data.supplierId,
                                supplierName: row.data.supplierName,
                                itemCode: row.data.itemCode,
                                itemDescription: row.data.itemDescription,
                                poQty: row.data.qtyOrdered,
                                uom: row.data.uom,
                                qcStatus: "Pending",
                              }),
                            className: "rounded-lg bg-orange-600 px-2.5 py-1 text-[11px] font-bold text-white hover:bg-orange-500",
                          },
                          "→ GRN"
                        ),
                      moduleSlug === "grns" &&
                        h(
                          "button",
                          {
                            onClick: () =>
                              onTransition("qc-reports", {
                                inspectionDate: new Date().toISOString().slice(0, 10),
                                grnNo: row.docNo,
                                supplierId: row.data.supplierId,
                                itemCode: row.data.itemCode,
                                itemDescription: row.data.itemDescription,
                                batchHeatLotNo: row.data.batchHeatLotNo,
                                disposition: "Pending",
                              }),
                            className: "rounded-lg bg-black px-2.5 py-1 text-[11px] font-bold text-white hover:bg-neutral-800",
                          },
                          "→ QC"
                        ),
                      mod.printable &&
                        h(
                          "button",
                          { onClick: () => setPrintRecord(row.data), className: "rounded-lg border border-neutral-300 bg-white px-2.5 py-1 text-[11px] font-bold text-black hover:bg-neutral-100" },
                          "Print"
                        ),
                      h(
                        "button",
                        {
                          onClick: () => {
                            setEditingId(row.id);
                            setFormData({ ...row.data });
                            setErrorMsg(null);
                            setModalOpen(true);
                          },
                          className: "rounded-lg border border-orange-300 bg-orange-50 px-2.5 py-1 text-[11px] font-bold text-orange-700 hover:bg-orange-100",
                        },
                        "Edit"
                      ),
                      h(
                        "button",
                        {
                          onClick: () => handleDelete(row.id),
                          className: "rounded-lg border border-neutral-300 bg-white px-2.5 py-1 text-[11px] font-bold text-neutral-700 hover:bg-black hover:text-white",
                        },
                        "Del"
                      )
                    )
                  )
                )
              )
        )
      )
    ),
    modalOpen &&
      h(
        "div",
        { className: "fixed inset-0 z-50 flex items-center justify-center bg-black/60 p-4 backdrop-blur-sm" },
        h(
          "div",
          { className: "flex max-h-[90vh] w-full max-w-4xl flex-col overflow-hidden rounded-2xl border border-neutral-300 bg-white shadow-2xl" },
          h(
            "div",
            { className: "flex items-center justify-between border-b border-neutral-200 bg-black px-6 py-4 text-white" },
            h(
              "div",
              null,
              h("h3", { className: "text-base font-bold" }, editingId ? `Edit ${mod.shortTitle}` : `New ${mod.shortTitle}`),
              h("p", { className: "text-xs text-neutral-300" }, `Leave ${mod.idField} blank to auto-generate (${mod.idPrefix}-${new Date().getFullYear()}-XXXX).`)
            ),
            h("button", { onClick: () => setModalOpen(false), className: "rounded-lg px-2 py-1 text-xs font-bold text-neutral-300 hover:bg-neutral-800 hover:text-white" }, "✕")
          ),
          h(
            "form",
            { onSubmit: handleSave, className: "flex flex-1 flex-col overflow-hidden" },
            h(
              "div",
              { className: "grid flex-1 grid-cols-1 gap-4 overflow-y-auto p-6 sm:grid-cols-2 lg:grid-cols-3" },
              errorMsg && h("div", { className: "col-span-full rounded-xl border border-orange-300 bg-orange-50 p-3 text-xs font-bold text-orange-800" }, errorMsg),
              mod.fields.map((f) => {
                const val = liveFormData[f.key] ?? "";
                const relList = f.relationModule ? relations[f.relationModule] || [] : [];
                const batchOptions =
                  moduleSlug === "material-issues" && f.key === "batchHeatLotNo" && liveFormData.itemCode
                    ? Store.computeItemLotLayers(String(liveFormData.itemCode)).openLots
                    : null;
                return h(
                  "div",
                  { key: f.key, className: f.type === "textarea" ? "sm:col-span-2 lg:col-span-3" : "" },
                  h(
                    "label",
                    { className: "mb-1 block text-[11px] font-bold text-black" },
                    f.label,
                    f.required && f.key !== mod.idField ? h("span", { className: "ml-0.5 text-orange-600" }, "*") : null,
                    f.type === "computed" ? h("span", { className: "ml-1.5 rounded bg-orange-100 px-1.5 py-0.5 text-[9px] font-bold text-orange-800" }, "AUTO") : null
                  ),
                  batchOptions
                    ? h(
                        "select",
                        {
                          value: String(val),
                          onChange: (e) => handleFieldChange(f.key, e.target.value),
                          required: f.required,
                          className: "w-full rounded-lg border border-neutral-300 bg-white px-3 py-2 text-xs font-bold focus:border-orange-600 focus:outline-none",
                        },
                        h("option", { value: "" }, batchOptions.length ? "-- Select Available Batch / Lot --" : "-- No open batches for this item --"),
                        batchOptions.map((b, bi) => {
                          const batchCode = b.batch || b.ref;
                          return h(
                            "option",
                            { key: `${batchCode}-${bi}`, value: batchCode },
                            `${batchCode} — Avail: ${b.remainingQty} @ ₹${b.unitRate.toFixed(2)}`
                          );
                        })
                      )
                    : moduleSlug === "material-issues" && f.key === "issuedBy"
                    ? (() => {
                        const presets = ["Purchase Manager", "Admin", "Store Keeper", "Production Supervisor"];
                        const isCustom = val !== "" && !presets.includes(String(val));
                        const selectVal = isCustom ? "__CUSTOM__" : String(val);
                        return h(
                          "div",
                          { className: "space-y-1.5" },
                          h(
                            "select",
                            {
                              value: selectVal,
                              onChange: (e) => {
                                if (e.target.value === "__CUSTOM__") {
                                  handleFieldChange("issuedBy", "");
                                } else {
                                  handleFieldChange("issuedBy", e.target.value);
                                }
                              },
                              className: "w-full rounded-lg border border-neutral-300 bg-white px-3 py-2 text-xs font-bold focus:border-orange-600 focus:outline-none",
                            },
                            h("option", { value: "" }, "-- Select Issued By --"),
                            presets.map((p) => h("option", { key: p, value: p }, p)),
                            h("option", { value: "__CUSTOM__" }, "Custom (Type Name)")
                          ),
                          (isCustom || selectVal === "__CUSTOM__" || val === "") &&
                            h("input", {
                              type: "text",
                              value: String(val),
                              onChange: (e) => handleFieldChange("issuedBy", e.target.value),
                              placeholder: "Enter custom name...",
                              className: "w-full rounded-lg border border-neutral-300 bg-white px-3 py-1.5 text-xs focus:border-orange-600 focus:outline-none",
                            })
                        );
                      })()
                    : f.relationModule && relList.length > 0
                    ? h(
                        "select",
                        {
                          value: String(val),
                          onChange: (e) => handleFieldChange(f.key, e.target.value),
                          required: f.required && f.key !== mod.idField,
                          className: "w-full rounded-lg border border-neutral-300 bg-white px-3 py-2 text-xs focus:border-orange-600 focus:outline-none",
                        },
                        h("option", { value: "" }, `-- Select ${f.label} --`),
                        relList.map((r) =>
                          h(
                            "option",
                            { key: r.id, value: r.docNo },
                            `${r.docNo}${r.data.legalName ? ` — ${r.data.legalName}` : r.data.itemDescription ? ` — ${r.data.itemDescription}` : r.data.departmentName ? ` — ${r.data.departmentName}` : ""}`
                          )
                        )
                      )
                    : f.type === "select"
                    ? h(
                        "select",
                        {
                          value: String(val),
                          onChange: (e) => handleFieldChange(f.key, e.target.value),
                          required: f.required && f.key !== mod.idField,
                          className: "w-full rounded-lg border border-neutral-300 bg-white px-3 py-2 text-xs focus:border-orange-600 focus:outline-none",
                        },
                        h("option", { value: "" }, "-- Select --"),
                        (f.options || []).map((opt) => h("option", { key: opt, value: opt }, opt))
                      )
                    : f.type === "textarea"
                    ? h("textarea", {
                        rows: 2,
                        value: String(val),
                        onChange: (e) => handleFieldChange(f.key, e.target.value),
                        placeholder: f.placeholder,
                        className: "w-full rounded-lg border border-neutral-300 bg-white px-3 py-2 text-xs focus:border-orange-600 focus:outline-none",
                      })
                    : h("input", {
                        type: f.type === "date" ? "date" : f.type === "number" || f.type === "currency" ? "number" : "text",
                        step: f.type === "number" || f.type === "currency" ? "any" : undefined,
                        readOnly: f.readOnly,
                        value: String(val),
                        onChange: (e) => handleFieldChange(f.key, e.target.value),
                        required: f.required && f.key !== mod.idField,
                        placeholder: f.key === mod.idField ? `Auto (${mod.idPrefix}-${new Date().getFullYear()}-XXXX)` : f.placeholder,
                        className: `w-full rounded-lg border px-3 py-2 text-xs focus:outline-none ${
                          f.readOnly ? "border-orange-200 bg-orange-50/60 font-bold text-black tabular-nums" : "border-neutral-300 bg-white focus:border-orange-600"
                        }`,
                      })
                );
              })
            ),
            h(
              "div",
              { className: "flex items-center justify-end gap-2 border-t border-neutral-200 bg-neutral-50 px-6 py-3.5" },
              h("button", { type: "button", onClick: () => setModalOpen(false), className: "rounded-xl border border-neutral-300 bg-white px-4 py-2 text-xs font-bold text-black hover:bg-neutral-100" }, "Cancel"),
              h("button", { type: "submit", disabled: saving, className: "rounded-xl bg-orange-600 px-5 py-2 text-xs font-bold text-white hover:bg-orange-500 disabled:opacity-50" }, saving ? "Saving..." : editingId ? "Update Record" : "Save Record")
            )
          )
        )
      ),
    printRecord && h(PrintModal, { mod, record: printRecord, onClose: () => setPrintRecord(null) })
  );
}

const AUTH_USERS = {
  "Purchase Manager": "Crafton_P2026",
  Admin: "Jignesh999999",
};

function LoginModal({ onSuccess }) {
  const [user, setUser] = useState("Purchase Manager");
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");

  const handleSubmit = (e) => {
    e.preventDefault();
    if (AUTH_USERS[user] && password === AUTH_USERS[user]) {
      sessionStorage.setItem("crafton_auth_user", user);
      onSuccess(user);
    } else {
      setError("Invalid password. Please check and try again.");
    }
  };

  return h(
    "div",
    { className: "fixed inset-0 z-50 flex items-center justify-center bg-white p-4" },
    h(
      "div",
      { className: "w-full max-w-md overflow-hidden rounded-3xl border border-neutral-200 bg-white shadow-2xl" },
      // Top White Logo & Title Header
      h(
        "div",
        { className: "flex flex-col items-center border-b border-neutral-100 bg-white px-6 pb-5 pt-7 text-center" },
        h("img", {
          src: CRAFTON_CONFIG.logoUrl,
          alt: "Crafton Logo",
          className: "h-14 w-auto object-contain",
        }),
        h(
          "h2",
          { className: "mt-4 text-base font-bold leading-snug text-black sm:text-lg" },
          "Crafton Purchase & Material Control System"
        ),
        h(
          "div",
          { className: "mt-2 inline-flex items-center rounded-full border border-green-200 bg-green-50 px-3 py-0.5 text-[11px] font-bold text-green-700" },
          "Lost Foam Casting Foundry"
        ),
        h(
          "a",
          {
            href: "https://www.craftoncast.com",
            target: "_blank",
            rel: "noopener noreferrer",
            className: "mt-1.5 text-[11px] font-semibold text-neutral-500 hover:text-green-600 hover:underline",
          },
          "www.craftoncast.com"
        )
      ),
      // Login Form
      h(
        "form",
        { onSubmit: handleSubmit, className: "space-y-4 bg-white px-7 py-6" },
        error &&
          h(
            "div",
            { className: "rounded-xl border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs font-bold text-red-700" },
            error
          ),
        h(
          "div",
          null,
          h("label", { className: "mb-1.5 block text-xs font-bold text-black" }, "Select User"),
          h(
            "select",
            {
              value: user,
              onChange: (e) => {
                setUser(e.target.value);
                setError("");
              },
              className: "w-full rounded-xl border border-neutral-300 bg-neutral-50 px-3.5 py-2.5 text-xs font-bold text-black focus:border-green-600 focus:bg-white focus:outline-none",
            },
            h("option", { value: "Purchase Manager" }, "Purchase Manager"),
            h("option", { value: "Admin" }, "Admin")
          )
        ),
        h(
          "div",
          null,
          h("label", { className: "mb-1.5 block text-xs font-bold text-black" }, "Password"),
          h("input", {
            type: "password",
            value: password,
            onChange: (e) => {
              setPassword(e.target.value);
              setError("");
            },
            placeholder: "Enter password",
            required: true,
            autoFocus: true,
            className: "w-full rounded-xl border border-neutral-300 bg-neutral-50 px-3.5 py-2.5 text-xs font-bold text-black focus:border-green-600 focus:bg-white focus:outline-none",
          })
        ),
        h(
          "button",
          {
            type: "submit",
            className: "w-full rounded-xl bg-green-600 py-3 text-xs font-bold uppercase tracking-wider text-white shadow-md transition hover:bg-green-700",
          },
          "Login to Platform"
        ),
        h(
          "div",
          { className: "border-t border-neutral-100 pt-3.5 text-center text-[11px] text-neutral-500" },
          "Built by ",
          h("strong", { className: "text-black" }, CRAFTON_CONFIG.footerCredit)
        )
      )
    )
  );
}

function App() {
  const [authUser, setAuthUser] = useState(() => sessionStorage.getItem("crafton_auth_user") || "");
  const [activeView, setActiveView] = useState("dashboard");
  const [fontId, setFontId] = useState(() => localStorage.getItem("crafton_font") || "barlow");
  const [themeId, setThemeId] = useState(() => localStorage.getItem("crafton_theme") || "orange");
  // Auto-hide sidebar by default so user gets 100% screen width; opens as sleek drawer or can be pinned
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [sidebarPinned, setSidebarPinned] = useState(false);
  const [reorderMode, setReorderMode] = useState(false);

  useEffect(() => {
    const f = FONT_OPTIONS.find((x) => x.id === fontId) || FONT_OPTIONS[0];
    document.documentElement.style.setProperty("--app-font", f.css);
    localStorage.setItem("crafton_font", fontId);
  }, [fontId]);

  useEffect(() => {
    document.documentElement.setAttribute("data-theme", themeId);
    localStorage.setItem("crafton_theme", themeId);
  }, [themeId]);
  const [menuOrder, setMenuOrder] = useState(() => {
    try {
      const saved = localStorage.getItem("crafton_menu_order_v1");
      return saved ? JSON.parse(saved) : {};
    } catch {
      return {};
    }
  });
  const [draftPrefill, setDraftPrefill] = useState(null);

  const getGroupItems = (group) => {
    const base = MODULES.filter((m) => m.group === group).map((m) => ({ slug: m.slug, title: m.title }));
    if (group === "Receiving, Quality & Inventory") {
      base.push({ slug: "stock-summary", title: "Stock Summary & Alerts" });
    }
    const savedSlugs = menuOrder[group];
    if (!Array.isArray(savedSlugs) || savedSlugs.length === 0) return base;
    const map = new Map(base.map((b) => [b.slug, b]));
    const ordered = [];
    for (const sl of savedSlugs) {
      if (map.has(sl)) {
        ordered.push(map.get(sl));
        map.delete(sl);
      }
    }
    for (const rest of map.values()) ordered.push(rest);
    return ordered;
  };

  const moveMenuItem = (group, idx, dir) => {
    const items = getGroupItems(group);
    const target = idx + dir;
    if (target < 0 || target >= items.length) return;
    const slugs = items.map((i) => i.slug);
    const tmp = slugs[idx];
    slugs[idx] = slugs[target];
    slugs[target] = tmp;
    const next = { ...menuOrder, [group]: slugs };
    setMenuOrder(next);
    localStorage.setItem("crafton_menu_order_v1", JSON.stringify(next));
  };

  const resetMenuOrder = () => {
    setMenuOrder({});
    localStorage.removeItem("crafton_menu_order_v1");
  };
  const [restoreVersion, setRestoreVersion] = useState(0);
  const restoreInputRef = React.useRef(null);

  const handleRestoreFile = async (e) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file) return;
    try {
      const text = await file.text();
      Store.restoreFullBackupJson(text);
      setRestoreVersion((v) => v + 1);
      alert("Backup restored successfully! All registers and masters are now loaded.");
    } catch {
      alert("Invalid backup file. Please select a valid Crafton_Backup_*.json file.");
    }
  };

  useEffect(() => {
    window.scrollTo({ top: 0, behavior: "smooth" });
  }, [activeView]);

  const selectView = (view) => {
    setActiveView(view);
    if (!sidebarPinned) setSidebarOpen(false);
  };

  const handleTransition = useCallback((targetSlug, prefill) => {
    setDraftPrefill(prefill);
    setActiveView(targetSlug);
  }, []);

  const clearDraft = useCallback(() => setDraftPrefill(null), []);

  const navItemCls = (active) =>
    `flex w-full items-center gap-2 rounded-lg pl-4 pr-3 py-2 text-left text-xs font-medium leading-snug transition whitespace-normal ${
      active
        ? "bg-orange-600 font-bold text-white shadow-sm border-l-4 border-white"
        : "text-white hover:bg-neutral-800 hover:text-white"
    }`;

  const activeTitle =
    activeView === "dashboard"
      ? "Live Control Dashboard"
      : activeView === "stock-summary"
      ? "Stock Summary & Reorder Alerts"
      : activeView === "how-to-use"
      ? "How to Use Guide"
      : activeView === "statutory-guide"
      ? "Statutory & Foundry Reference Guide"
      : activeView === "appearance"
      ? "Theme & Font Studio"
      : MODULE_MAP.get(activeView)?.title || "Module";

  const showSidebar = sidebarPinned || sidebarOpen;

  if (!authUser) {
    return h(LoginModal, { onSuccess: (u) => setAuthUser(u) });
  }

  return h(
    "div",
    { className: "flex min-h-screen bg-neutral-50 text-black" },
    // Auto-hide backdrop when unpinned drawer is open
    !sidebarPinned &&
      sidebarOpen &&
      h("div", { className: "fixed inset-0 z-30 bg-black/50 backdrop-blur-[1px]", onClick: () => setSidebarOpen(false) }),

    // Left Auto-Hide Sidebar
    h(
      "aside",
      {
        className: `no-print fixed inset-y-0 left-0 z-40 flex w-80 flex-col bg-black text-white shadow-2xl transition-transform duration-200 ${
          sidebarPinned ? "lg:static" : ""
        } ${showSidebar ? "translate-x-0" : "-translate-x-full"}`,
      },
      h(
        "div",
        { className: "flex items-start justify-between gap-2 border-b border-neutral-800 px-4 py-4" },
        h(
          "div",
          { className: "flex-1" },
          h(
            "div",
            { className: "flex items-center justify-center rounded-xl bg-white px-3 py-2.5 shadow-sm" },
            h("img", { src: CRAFTON_CONFIG.logoUrl, alt: "Crafton Technocast Logo", className: "h-9 w-auto object-contain" })
          ),
          h("div", { className: "mt-2 text-center text-xs font-bold tracking-widest text-green-400" }, "LFC - ERP")
        ),
        h(
          "div",
          { className: "flex flex-col items-center gap-1" },
          h(
            "button",
            {
              title: sidebarPinned ? "Auto-hide sidebar" : "Pin sidebar open",
              onClick: () => {
                const next = !sidebarPinned;
                setSidebarPinned(next);
                setSidebarOpen(next);
              },
              className: `hidden rounded-lg p-1.5 text-xs lg:inline-flex ${sidebarPinned ? "bg-green-600 text-white" : "text-neutral-400 hover:bg-neutral-900 hover:text-white"}`,
            },
            h(SvgIcon, { path: ICONS.pin, className: "h-3.5 w-3.5" })
          ),
          h(
            "button",
            { onClick: () => { setSidebarOpen(false); setSidebarPinned(false); }, className: "rounded-lg p-1.5 text-neutral-400 hover:bg-neutral-900 hover:text-white" },
            h(SvgIcon, { path: ICONS.close, className: "h-4 w-4" })
          )
        )
      ),
      h(
        "nav",
        { className: "flex-1 space-y-4 overflow-y-auto px-3 py-4" },
        h(
          "div",
          null,
          h("div", { className: "menu-group-hdr mb-1.5 rounded-r-md px-3 py-1.5 text-[10.5px] font-extrabold uppercase tracking-widest" }, "Control Tower"),
          h("button", { onClick: () => selectView("dashboard"), className: navItemCls(activeView === "dashboard") }, "• Live Control Dashboard")
        ),
        GROUPS.map((group) => {
          const groupItems = getGroupItems(group);
          return h(
            "div",
            { key: group },
            h("div", { className: "menu-group-hdr mb-1.5 rounded-r-md px-3 py-1.5 text-[10.5px] font-extrabold uppercase tracking-widest" }, group),
            h(
              "div",
              { className: "space-y-0.5" },
              groupItems.map((item, idx) =>
                h(
                  "div",
                  { key: item.slug, className: "flex items-center gap-1" },
                  h(
                    "button",
                    {
                      onClick: () => selectView(item.slug),
                      className: navItemCls(activeView === item.slug),
                    },
                    `• ${item.title}`
                  ),
                  reorderMode &&
                    h(
                      "div",
                      { className: "flex shrink-0 items-center gap-0.5" },
                      h(
                        "button",
                        {
                          type: "button",
                          disabled: idx === 0,
                          onClick: () => moveMenuItem(group, idx, -1),
                          title: "Move Up",
                          className: "rounded bg-neutral-800 px-1.5 py-1 text-[10px] font-bold text-white hover:bg-green-600 disabled:opacity-30",
                        },
                        "↑"
                      ),
                      h(
                        "button",
                        {
                          type: "button",
                          disabled: idx === groupItems.length - 1,
                          onClick: () => moveMenuItem(group, idx, 1),
                          title: "Move Down",
                          className: "rounded bg-neutral-800 px-1.5 py-1 text-[10px] font-bold text-white hover:bg-green-600 disabled:opacity-30",
                        },
                        "↓"
                      )
                    )
                )
              )
            )
          );
        }),
        h(
          "div",
          null,
          h("div", { className: "menu-group-hdr mb-1.5 rounded-r-md px-3 py-1.5 text-[10.5px] font-extrabold uppercase tracking-widest" }, "Guides & Settings"),
          h("button", { onClick: () => selectView("how-to-use"), className: navItemCls(activeView === "how-to-use") }, "• How to Use Guide"),
          h("button", { onClick: () => selectView("statutory-guide"), className: navItemCls(activeView === "statutory-guide") }, "• Statutory & BIS Guide"),
          h("button", { onClick: () => selectView("appearance"), className: navItemCls(activeView === "appearance") }, "• Theme & Font Studio")
        )
      ),
      h(
        "div",
        { className: "border-t border-neutral-800 px-4 py-3 text-[11px] text-neutral-400 space-y-2" },
        h(
          "div",
          { className: "flex items-center gap-1.5" },
          h(
            "button",
            {
              type: "button",
              onClick: () => setReorderMode((r) => !r),
              className: `flex-1 rounded-lg px-2.5 py-1.5 text-[11px] font-bold transition ${
                reorderMode ? "bg-green-600 text-white" : "bg-neutral-900 text-neutral-200 hover:bg-neutral-800"
              }`,
            },
            reorderMode ? "Done Reordering" : "⇅ Reorder Menu"
          ),
          reorderMode &&
            h(
              "button",
              {
                type: "button",
                onClick: resetMenuOrder,
                className: "rounded-lg border border-neutral-700 bg-neutral-900 px-2.5 py-1.5 text-[11px] font-bold text-neutral-300 hover:text-white",
              },
              "Reset"
            )
        ),
        h("div", null, "GST Home State: ", h("strong", { className: "text-white" }, CRAFTON_CONFIG.plantState)),
        h("div", null, "By ", h("strong", { className: "text-orange-500" }, CRAFTON_CONFIG.footerCredit))
      )
    ),

    // Main Full-Width Content Column
    h(
      "div",
      { className: "flex min-w-0 flex-1 flex-col" },
      h(
        "header",
        { className: "no-print sticky top-0 z-20 flex flex-wrap items-center justify-between gap-3 border-b border-neutral-200 bg-white/95 px-4 py-3 backdrop-blur sm:px-6" },
        h(
          "div",
          { className: "flex min-w-0 items-center gap-3" },
          h(
            "button",
            {
              onClick: () => setSidebarOpen((o) => !o),
              title: "Open Menu",
              className: "inline-flex shrink-0 items-center gap-2 rounded-xl bg-black px-3 py-2 text-xs font-bold text-white shadow-sm transition hover:bg-orange-600",
            },
            h(SvgIcon, { path: ICONS.menu, className: "h-4 w-4" }),
            h("span", { className: "hidden sm:inline" }, "Menu")
          ),
          h("img", { src: CRAFTON_CONFIG.logoUrl, alt: "Crafton", className: "hidden h-7 w-auto shrink-0 object-contain sm:block" }),
          h(
            "div",
            { className: "min-w-0 border-l border-neutral-200 pl-3" },
            h("div", { className: "truncate text-[11px] font-bold text-orange-600" }, `${CRAFTON_CONFIG.companyName} • ${CRAFTON_CONFIG.plantState}`),
            h("h1", { className: "truncate text-sm font-bold text-black sm:text-base" }, activeTitle)
          )
        ),
        h(
          "div",
          { className: "flex shrink-0 flex-wrap items-center gap-2" },
          h("input", {
            ref: restoreInputRef,
            type: "file",
            accept: ".json",
            onChange: handleRestoreFile,
            className: "hidden",
          }),
          activeView !== "dashboard" &&
            h(
              "button",
              {
                onClick: () => selectView("dashboard"),
                className: "hidden whitespace-nowrap rounded-xl border border-neutral-300 bg-white px-3 py-2 text-xs font-bold text-black hover:bg-neutral-100 md:inline-flex",
              },
              "Dashboard"
            ),
          h(
            "button",
            {
              onClick: () => {
                const blob = new Blob([Store.exportFullBackupJson()], { type: "application/json" });
                const u = URL.createObjectURL(blob);
                const a = document.createElement("a");
                a.href = u;
                a.download = "Crafton_Backup_" + new Date().toISOString().slice(0, 10) + ".json";
                a.click();
                URL.revokeObjectURL(u);
              },
              title: "Download full JSON backup of all registers",
              className: "whitespace-nowrap rounded-xl border border-neutral-300 bg-white px-3 py-2 text-xs font-bold text-black hover:border-orange-500",
            },
            "Backup"
          ),
          h(
            "button",
            {
              onClick: () => restoreInputRef.current?.click(),
              title: "Restore data from a previously downloaded Crafton_Backup_*.json file",
              className: "whitespace-nowrap rounded-xl border border-black bg-black px-3 py-2 text-xs font-bold text-white hover:bg-orange-600 hover:border-orange-600",
            },
            "Restore"
          ),
          h(
            "button",
            {
              onClick: () => selectView("how-to-use"),
              className: "hidden whitespace-nowrap rounded-xl border border-neutral-300 bg-white px-3 py-2 text-xs font-bold text-black hover:border-orange-500 lg:inline-flex",
            },
            "How to Use"
          ),
          h(
            "div",
            { className: "flex shrink-0 items-center gap-2 whitespace-nowrap rounded-xl border border-neutral-300 bg-neutral-50 px-3 py-1.5 text-xs font-bold text-black" },
            h("span", { className: "h-2 w-2 rounded-full bg-orange-600" }),
            h("span", null, authUser),
            h(
              "button",
              {
                onClick: () => {
                  sessionStorage.removeItem("crafton_auth_user");
                  setAuthUser("");
                },
                className: "ml-1 rounded-lg bg-black px-2 py-0.5 text-[10px] font-bold text-white hover:bg-orange-600",
              },
              "Logout"
            )
          )
        )
      ),
      h(
        "main",
        { key: restoreVersion, className: "mx-auto w-full max-w-[1600px] flex-1 p-4 sm:p-6" },
        activeView === "dashboard"
          ? h(DashboardView, { onNavigate: selectView })
          : activeView === "stock-summary"
          ? h(StockSummaryView, { onRaiseIndent: (p) => handleTransition("indents", p) })
          : activeView === "how-to-use"
          ? h(GuidesView, { mode: "how-to-use", onNavigate: selectView })
          : activeView === "statutory-guide"
          ? h(GuidesView, { mode: "statutory", onNavigate: selectView })
          : activeView === "appearance"
          ? h(AppearanceView, { fontId, setFontId, themeId, setThemeId })
          : h(ModuleWorkspace, { key: activeView, moduleSlug: activeView, authUser, initialDraft: draftPrefill, onClearDraft: clearDraft, onTransition: handleTransition })
      ),
      h(
        "footer",
        { className: "no-print border-t border-neutral-200 bg-black px-6 py-4 text-xs text-neutral-400" },
        h(
          "div",
          { className: "mx-auto flex max-w-[1600px] flex-col items-center justify-between gap-2 sm:flex-row" },
          h(
            "div",
            { className: "flex items-center gap-2.5" },
            h("div", { className: "rounded bg-white px-1.5 py-0.5" }, h("img", { src: CRAFTON_CONFIG.logoUrl, alt: "Crafton", className: "h-4 w-auto object-contain" })),
            h("span", null, h("strong", { className: "text-white" }, CRAFTON_CONFIG.appName), ` • ${CRAFTON_CONFIG.subtitle}`)
          ),
          h("div", null, "Built by ", h("strong", { className: "font-bold text-orange-no-print border-t border-neutral-200 bg-black px-6 py-4 text-xs text-neutral-400" },
        h(
          "div",
          { className: "mx-auto flex max-w-[1600px] flex-col items-center justify-between gap-2 sm:flex-row" },
          h(
            "div",
            { className: "flex items-center gap-2.5" },
            h("div", { className: "rounded bg-white px-1.5 py-0.5" }, h("img", { src: CRAFTON_CONFIG.logoUrl, alt: "Crafton", className: "h-4 w-auto object-contain" })),
            h("span",NFIG.logoUrl, alt: "Crafton", className: "h-4 w-auto object-contain" })),
            h("span", null, h("strong", { className: "text-white" }, CRAFTON_CONFIG.appName), ` • ${CRAFTON_CONFIG.subtitle}`)
          ),
          h("div", null, "Built by ", h("strong", { className: "font-bold text-orange-500" }, CRAFTON_CONFIG.footerCredit))
        )
      )
    ),
    h(BackupReminderWidget)
  );
}

ReactDOM.createRoot(document.getElementById("root")).render(h(App));
