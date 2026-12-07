import { MODULE_MAP } from "./modules.mjs";
import {
  computeGrnQuantities,
  computeGstSplit,
  computeImportLandedCost,
  computeMsmeDueDate,
  computePaymentMetrics,
  computePurchaseOrderTotals,
  computeQuoteComparison,
  computeStockMetrics,
  computeThreeWayMatch,
  round2,
  toNum,
} from "./formulas.mjs";

const STORAGE_KEY = "crafton_purchase_db_v1";
const COUNTER_KEY = "crafton_purchase_counters_v1";

function loadDb() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    return raw ? JSON.parse(raw) : {};
  } catch {
    return {};
  }
}

function saveDb(db) {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(db));
}

function nextDocNumber(prefix) {
  const year = new Date().getFullYear();
  const key = `${prefix}-${year}`;
  let counters = {};
  try {
    counters = JSON.parse(localStorage.getItem(COUNTER_KEY) || "{}");
  } catch {
    counters = {};
  }
  const next = (counters[key] || 0) + 1;
  counters[key] = next;
  localStorage.setItem(COUNTER_KEY, JSON.stringify(counters));
  return `${key}-${String(next).padStart(4, "0")}`;
}

export function listRecords(moduleSlug) {
  const db = loadDb();
  return db[moduleSlug] || [];
}

function getRecordByDocNo(moduleSlug, docNo) {
  const list = listRecords(moduleSlug);
  return list.find((r) => r.docNo === docNo) || null;
}

export function getStockSummaryRows() {
  const items = listRecords("items");
  const ledger = listRecords("stock-ledger");
  const qtyByItem = new Map();
  for (const mov of ledger) {
    const code = String(mov.data.itemCode || "");
    if (!code) continue;
    qtyByItem.set(code, round2((qtyByItem.get(code) || 0) + toNum(mov.data.netQty)));
  }

  return items.map((item) => {
    const d = item.data;
    const itemCode = String(d.itemCode || item.docNo);
    const onHandQty = qtyByItem.get(itemCode) || 0;
    const metrics = computeStockMetrics({
      onHandQty,
      reservedQty: 0,
      minStock: toNum(d.minStock),
      maxStock: toNum(d.maxStock),
      reorderLevel: toNum(d.reorderLevel),
      avgDailyConsumption: 0,
      leadTimeDays: toNum(d.leadTimeDays),
      lastPurchaseRate: toNum(d.lastPurchaseRate || d.standardPurchaseRate),
    });
    return {
      id: item.id,
      itemCode,
      itemDescription: String(d.itemDescription || ""),
      purchaseCategory: String(d.purchaseCategory || ""),
      uom: String(d.uom || ""),
      criticalItem: String(d.criticalItem || "No"),
      onHandQty: metrics.onHandQty,
      reservedQty: 0,
      availableQty: metrics.availableQty,
      minStock: toNum(d.minStock),
      maxStock: toNum(d.maxStock),
      reorderLevel: toNum(d.reorderLevel),
      safetyStock: toNum(d.safetyStock),
      leadTimeDays: toNum(d.leadTimeDays),
      leadTimeDemand: metrics.leadTimeDemand,
      suggestedOrderQty: metrics.suggestedOrderQty,
      preferredSupplierId: String(d.preferredSupplierId || ""),
      lastPurchaseRate: toNum(d.lastPurchaseRate || d.standardPurchaseRate),
      estimatedPurchaseValue: metrics.estimatedPurchaseValue,
      stockStatus: metrics.stockStatus,
    };
  });
}

function enrichRecordData(moduleSlug, raw) {
  const data = { ...raw };

  if (moduleSlug === "suppliers") {
    const q = toNum(data.qualityRating);
    const c = toNum(data.commercialRating);
    if (q > 0 || c > 0) data.overallRating = round2((q + c) / (q > 0 && c > 0 ? 2 : 1));
  }

  if (moduleSlug === "indents") {
    const qty = toNum(data.qtyRequired);
    const rate = toNum(data.estimatedRate);
    data.estimatedValue = round2(qty * rate);
    const stockRows = getStockSummaryRows();
    const match = stockRows.find((s) => s.itemCode === String(data.itemCode || ""));
    const stockAvail = match ? match.availableQty : 0;
    data.stockAvailable = stockAvail;
    data.netRequirement = round2(Math.max(0, qty - stockAvail));
  }

  if (moduleSlug === "comparisons") {
    Object.assign(
      data,
      computeQuoteComparison({
        quotedQty: toNum(data.quotedQty),
        basicRate: toNum(data.basicRate),
        discountPerUnit: toNum(data.discountPerUnit),
        packingPerUnit: toNum(data.packingPerUnit),
        freightPerUnit: toNum(data.freightPerUnit),
        insurancePerUnit: toNum(data.insurancePerUnit),
        otherChargesPerUnit: toNum(data.otherChargesPerUnit),
        gstRateStr: String(data.gstRate || "18%"),
        qualityScore: toNum(data.qualityScore),
        commercialScore: toNum(data.commercialScore),
      })
    );
  }

  if (moduleSlug === "purchase-orders") {
    const sup = data.supplierId ? getRecordByDocNo("suppliers", String(data.supplierId)) : null;
    if (sup) {
      if (!data.supplierName) data.supplierName = sup.data.legalName;
      if (!data.supplierGstin) data.supplierGstin = sup.data.gstin;
      if (!data.supplierState) data.supplierState = sup.data.state;
    }
    const res = computePurchaseOrderTotals({
      qtyOrdered: toNum(data.qtyOrdered),
      basicRate: toNum(data.basicRate),
      discount: toNum(data.discount),
      packing: toNum(data.packing),
      freight: toNum(data.freight),
      otherCharges: toNum(data.otherCharges),
      gstRateStr: String(data.gstRate || "18%"),
      supplierState: String(data.supplierState || ""),
    });
    data.taxableValue = res.taxableValue;
    data.cgst = res.cgst;
    data.sgst = res.sgst;
    data.igst = res.igst;
    data.totalPoValue = res.totalPoValue;
  }

  if (moduleSlug === "grns") {
    Object.assign(data, computeGrnQuantities({ poQty: toNum(data.poQty), receivedQty: toNum(data.receivedQty) }));
  }

  if (moduleSlug === "qc-reports") {
    const m = data.measuredValue;
    const min = data.minLimit;
    const max = data.maxLimit;
    if (m !== undefined && m !== "" && (min !== undefined || max !== undefined)) {
      const val = toNum(m);
      const minOk = min === undefined || min === "" || val >= toNum(min);
      const maxOk = max === undefined || max === "" || val <= toNum(max);
      if (!data.passFail) data.passFail = minOk && maxOk ? "Pass" : "Fail";
    }
  }

  if (moduleSlug === "stock-ledger") {
    const net = round2(toNum(data.qtyIn) - toNum(data.qtyOut));
    data.netQty = net;
    data.movementValue = round2(net * toNum(data.unitRate));
  }

  if (moduleSlug === "service-pos") {
    const taxable = round2(toNum(data.qtyHoursLots) * toNum(data.rate));
    const sup = data.supplierId ? getRecordByDocNo("suppliers", String(data.supplierId)) : null;
    const gst = computeGstSplit({
      taxableValue: taxable,
      gstRateStr: String(data.gstRate || "18%"),
      supplierState: sup ? String(sup.data.state || "") : "",
    });
    data.taxableValue = taxable;
    data.gstAmount = gst.totalTax;
    data.totalValue = gst.totalValue;
  }

  if (moduleSlug === "invoices") {
    const total = round2(
      toNum(data.taxableValue) +
        toNum(data.cgst) +
        toNum(data.sgst) +
        toNum(data.igst) +
        toNum(data.otherCharges) -
        toNum(data.tdsTcs)
    );
    data.invoiceTotal = total;
    const po = data.poNo ? getRecordByDocNo("purchase-orders", String(data.poNo)) : null;
    const grn = data.grnNo ? getRecordByDocNo("grns", String(data.grnNo)) : null;
    if (po || grn) {
      const match = computeThreeWayMatch({
        poTotal: po ? toNum(po.data.totalPoValue) : total,
        invoiceTotal: total,
        grnAcceptedQty: grn ? toNum(grn.data.acceptedQty) : 0,
        poQty: po ? toNum(po.data.qtyOrdered) : 0,
        qcStatus: grn ? String(grn.data.qcStatus || "") : "",
      });
      data.threeWayMatchStatus = match.status;
      if (match.discrepancyReason && !data.discrepancyHoldReason) {
        data.discrepancyHoldReason = match.discrepancyReason;
      }
    } else {
      data.threeWayMatchStatus = "Pending GRN/QC";
    }
    const msme = computeMsmeDueDate({
      acceptanceDate: String(data.acceptanceDate || ""),
      contractualDueDate: String(data.dueDate || ""),
      msmeClass: String(data.msmeClass || ""),
    });
    data.paymentDueDateMsme = msme.effectiveDueDate;
  }

  if (moduleSlug === "payments") {
    const m = computePaymentMetrics({
      invoiceAmount: toNum(data.invoiceAmount),
      advancePaid: toNum(data.advancePaid),
      otherPayments: toNum(data.otherPayments),
      effectiveDueDate: String(data.msmePaymentDueDate || data.contractualDueDate || ""),
      paymentStatus: String(data.paymentStatus || ""),
    });
    data.balanceDue = m.balanceDue;
    data.daysOverdue = m.daysOverdue;
  }

  if (moduleSlug === "budgets") {
    const budget = toNum(data.budget);
    const actual = toNum(data.actualInvoiceValue);
    data.varianceVsBudget = round2(budget - actual);
    data.utilisationPct = budget > 0 ? round2((actual / budget) * 100) : 0;
  }

  if (moduleSlug === "imports") {
    Object.assign(
      data,
      computeImportLandedCost({
        foreignValue: toNum(data.foreignCurrencyValue),
        exchangeRate: toNum(data.exchangeRate),
        bcd: toNum(data.bcd),
        sws: toNum(data.sws),
        igstImport: toNum(data.igstOnImport),
        chaCharges: toNum(data.chaCharges),
        freight: toNum(data.oceanAirFreight),
        insurance: toNum(data.insurance),
        portCharges: toNum(data.portCfsCharges),
        inlandFreight: toNum(data.inlandFreight),
      })
    );
  }

  if (moduleSlug === "transport") {
    data.totalFreight = round2(toNum(data.freightAmount) + toNum(data.detention) + toNum(data.otherCharges));
  }

  if (moduleSlug === "supplier-evals") {
    const weighted = round2(
      toNum(data.onTimeDeliveryPct) * 0.25 +
        toNum(data.qualityAcceptancePct) * 0.3 +
        toNum(data.docCompliancePct) * 0.1 +
        toNum(data.priceCompetitiveness) * 20 * 0.15 +
        toNum(data.responsiveness) * 20 * 0.1 +
        toNum(data.service) * 20 * 0.1
    );
    data.weightedScore = weighted;
    data.rating = weighted >= 90 ? "A" : weighted >= 75 ? "B" : weighted >= 60 ? "C" : "D";
  }

  return data;
}

function applyCrossModuleEffects(moduleSlug, data) {
  const db = loadDb();

  if (moduleSlug === "qc-reports") {
    const grnNo = String(data.grnNo || "");
    const disposition = String(data.disposition || "");
    const grns = db["grns"] || [];
    const grnIdx = grns.findIndex((g) => g.docNo === grnNo);

    if (grnIdx !== -1 && (disposition === "Accepted" || disposition === "Accepted with Deviation")) {
      const grn = grns[grnIdx];
      grn.data = {
        ...grn.data,
        qcStatus: disposition,
        qcReference: String(data.qcReportNo || ""),
        acceptedQty: grn.data.acceptedQty || grn.data.receivedQty,
      };
      grn.updatedAt = new Date().toISOString();
      db["grns"] = grns;

      const ledger = db["stock-ledger"] || [];
      const exists = ledger.some(
        (m) => String(m.data.referenceNo || "") === grnNo && String(m.data.movementType || "") === "Receipt"
      );
      if (!exists && toNum(grn.data.acceptedQty) > 0) {
        const movId = nextDocNumber("MOV");
        const item = (db["items"] || []).find((i) => i.docNo === String(grn.data.itemCode || ""));
        const unitRate = item ? toNum(item.data.lastPurchaseRate || item.data.standardPurchaseRate) : 0;
        const qtyIn = toNum(grn.data.acceptedQty);
        ledger.unshift({
          id: crypto.randomUUID(),
          module: "stock-ledger",
          docNo: movId,
          data: {
            movementId: movId,
            date: new Date().toISOString().slice(0, 10),
            itemCode: String(grn.data.itemCode || ""),
            itemDescription: String(grn.data.itemDescription || ""),
            location: String(grn.data.unloadingLocation || "Main Foundry Store"),
            movementType: "Receipt",
            referenceNo: grnNo,
            batchHeatLotNo: String(grn.data.batchHeatLotNo || ""),
            qtyIn,
            qtyOut: 0,
            netQty: qtyIn,
            uom: String(grn.data.uom || ""),
            unitRate,
            movementValue: round2(qtyIn * unitRate),
            departmentCostCentre: "Store",
            recordedBy: String(data.approvedBy || data.inspectedBy || "QA Auto-Post"),
            remarks: `Auto-posted from QC ${data.qcReportNo || ""}`,
          },
          createdAt: new Date().toISOString(),
          updatedAt: new Date().toISOString(),
        });
        db["stock-ledger"] = ledger;
      }
      saveDb(db);
    } else if (grnIdx !== -1 && disposition === "Rejected") {
      const grn = grns[grnIdx];
      grn.data = {
        ...grn.data,
        qcStatus: "Rejected",
        qcReference: String(data.qcReportNo || ""),
        rejectedQty: grn.data.rejectedQty || grn.data.receivedQty,
        acceptedQty: 0,
      };
      grn.updatedAt = new Date().toISOString();
      db["grns"] = grns;
      saveDb(db);
    }
  }

  if (moduleSlug === "purchase-orders" && data.itemCode && toNum(data.basicRate) > 0) {
    const items = db["items"] || [];
    const idx = items.findIndex((i) => i.docNo === String(data.itemCode));
    if (idx !== -1) {
      items[idx].data.lastPurchaseRate = toNum(data.basicRate);
      items[idx].updatedAt = new Date().toISOString();
      db["items"] = items;
      saveDb(db);
    }
  }
}

export function createRecord(moduleSlug, rawInput) {
  const mod = MODULE_MAP.get(moduleSlug);
  if (!mod) throw new Error(`Unknown module: ${moduleSlug}`);
  const rawData = { ...rawInput };
  let docNo = String(rawData[mod.idField] || "").trim();
  if (!docNo) {
    docNo = nextDocNumber(mod.idPrefix);
    rawData[mod.idField] = docNo;
  }

  if (moduleSlug === "purchase-orders" && rawData.supplierId) {
    const sup = getRecordByDocNo("suppliers", String(rawData.supplierId));
    if (sup && String(sup.data.blacklisted || "") === "Yes") {
      throw new Error(`Supplier ${sup.data.legalName || rawData.supplierId} is BLACKLISTED and cannot receive new Purchase Orders.`);
    }
  }

  const db = loadDb();
  const list = db[moduleSlug] || [];
  if (list.some((r) => r.docNo === docNo)) {
    throw new Error(`Duplicate ID: ${docNo} already exists in ${mod.title}.`);
  }

  const enriched = enrichRecordData(moduleSlug, rawData);
  const now = new Date().toISOString();
  const record = {
    id: crypto.randomUUID(),
    module: moduleSlug,
    docNo,
    data: enriched,
    createdAt: now,
    updatedAt: now,
  };
  list.unshift(record);
  db[moduleSlug] = list;
  saveDb(db);
  applyCrossModuleEffects(moduleSlug, enriched);
  return record;
}

export function updateRecord(moduleSlug, id, rawInput) {
  const mod = MODULE_MAP.get(moduleSlug);
  if (!mod) throw new Error(`Unknown module: ${moduleSlug}`);
  const db = loadDb();
  const list = db[moduleSlug] || [];
  const idx = list.findIndex((r) => r.id === id);
  if (idx === -1) throw new Error("Record not found");

  const merged = { ...list[idx].data, ...rawInput };
  const docNo = String(merged[mod.idField] || list[idx].docNo).trim();
  merged[mod.idField] = docNo;

  if (moduleSlug === "purchase-orders" && merged.supplierId) {
    const sup = getRecordByDocNo("suppliers", String(merged.supplierId));
    if (sup && String(sup.data.blacklisted || "") === "Yes") {
      throw new Error(`Supplier ${sup.data.legalName || merged.supplierId} is BLACKLISTED.`);
    }
  }

  const enriched = enrichRecordData(moduleSlug, merged);
  list[idx] = {
    ...list[idx],
    docNo,
    data: enriched,
    updatedAt: new Date().toISOString(),
  };
  db[moduleSlug] = list;
  saveDb(db);
  applyCrossModuleEffects(moduleSlug, enriched);
  return list[idx];
}

export function deleteRecord(moduleSlug, id) {
  const db = loadDb();
  const list = db[moduleSlug] || [];
  db[moduleSlug] = list.filter((r) => r.id !== id);
  saveDb(db);
}

export function importRows(moduleSlug, rows) {
  const mod = MODULE_MAP.get(moduleSlug);
  if (!mod) throw new Error(`Unknown module: ${moduleSlug}`);
  let imported = 0;
  const errors = [];
  for (let i = 0; i < rows.length; i++) {
    try {
      const raw = { ...rows[i] };
      let docNo = String(raw[mod.idField] || "").trim();
      const existing = docNo ? getRecordByDocNo(moduleSlug, docNo) : null;
      if (existing) {
        updateRecord(moduleSlug, existing.id, raw);
      } else {
        createRecord(moduleSlug, raw);
      }
      imported++;
    } catch (e) {
      errors.push(`Row ${i + 1}: ${e.message}`);
    }
  }
  return { imported, errors };
}

export function getDashboardMetrics() {
  const indents = listRecords("indents");
  const pos = listRecords("purchase-orders");
  const grns = listRecords("grns");
  const invoices = listRecords("invoices");
  const payments = listRecords("payments");
  const ncrs = listRecords("ncrs");
  const budgets = listRecords("budgets");
  const suppliers = listRecords("suppliers");
  const stockSummary = getStockSummaryRows();

  const openIndents = indents.filter(
    (r) => !["Closed", "Cancelled", "Rejected"].includes(String(r.data.approvalStatus || "Draft"))
  ).length;
  const openPos = pos.filter(
    (r) => !["Closed", "Cancelled", "Rejected"].includes(String(r.data.poStatus || "Draft"))
  ).length;
  const grnsAwaitingQc = grns.filter((r) => String(r.data.qcStatus || "Pending") === "Pending").length;
  const invoicesOnHold = invoices.filter(
    (r) =>
      String(r.data.paymentStatus || "") === "On Hold" ||
      ["Hold", "Qty/Value Mismatch", "Rate/Tax Mismatch"].includes(String(r.data.threeWayMatchStatus || ""))
  ).length;
  const overduePaymentsList = payments.filter((r) => toNum(r.data.daysOverdue) > 0);
  const overduePayments = overduePaymentsList.length;
  const overdueMsmeCount = overduePaymentsList.filter((r) => String(r.data.msme || "") === "Yes").length;
  const openNcrs = ncrs.filter(
    (r) => !["Closed", "Cancelled"].includes(String(r.data.replacementReworkStatus || "Open"))
  ).length;
  const totalBudget = round2(budgets.reduce((sum, b) => sum + toNum(b.data.budget), 0));
  const actualInvoiceValue = round2(invoices.reduce((sum, i) => sum + toNum(i.data.invoiceTotal), 0));
  const lowStockItems = stockSummary.filter((s) =>
    ["Critical / Out of Stock", "Below Min", "Reorder Now"].includes(s.stockStatus)
  );

  return {
    kpis: {
      openIndents,
      openPos,
      grnsAwaitingQc,
      invoicesOnHold,
      overduePayments,
      overdueMsmeCount,
      openNcrs,
      totalBudget,
      actualInvoiceValue,
    },
    operatingReview: {
      lowStockCount: lowStockItems.length,
      lowStockItems: lowStockItems.slice(0, 8),
      blacklistedSuppliers: suppliers.filter((s) => String(s.data.blacklisted || "") === "Yes").length,
      unapprovedSuppliers: suppliers.filter((s) => String(s.data.approvedSupplier || "No") !== "Yes").length,
      totalSuppliers: suppliers.length,
      totalItems: stockSummary.length,
    },
  };
}

export function exportFullBackupJson() {
  return JSON.stringify(
    {
      app: "Crafton Purchase System",
      exportedAt: new Date().toISOString(),
      db: loadDb(),
      counters: JSON.parse(localStorage.getItem(COUNTER_KEY) || "{}"),
    },
    null,
    2
  );
}

export function restoreFullBackupJson(jsonText) {
  const parsed = JSON.parse(jsonText);
  if (!parsed || typeof parsed.db !== "object") throw new Error("Invalid backup file");
  saveDb(parsed.db);
  if (parsed.counters) localStorage.setItem(COUNTER_KEY, JSON.stringify(parsed.counters));
}
