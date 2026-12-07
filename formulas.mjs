import { CRAFTON_CONFIG } from "./constants.mjs";

export function toNum(val) {
  if (typeof val === "number" && Number.isFinite(val)) return val;
  if (typeof val === "string") {
    const cleaned = val.replace(/[₹,\s%]/g, "").trim();
    const parsed = Number(cleaned);
    return Number.isFinite(parsed) ? parsed : 0;
  }
  return 0;
}

export function round2(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

export function formatINR(value) {
  const num = toNum(value);
  return new Intl.NumberFormat("en-IN", {
    style: "currency",
    currency: "INR",
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(num);
}

export function parseGstRate(rateStr) {
  if (typeof rateStr === "number") return rateStr;
  if (!rateStr) return 0;
  const s = String(rateStr).trim().toLowerCase();
  if (s.includes("exempt") || s.includes("rcm")) return 0;
  return toNum(s);
}

export function computeGstSplit({ taxableValue, gstRateStr, supplierState, plantState }) {
  const taxable = Math.max(0, toNum(taxableValue));
  const gstPct = parseGstRate(gstRateStr);
  const plant = (plantState || CRAFTON_CONFIG.plantState).trim().toLowerCase();
  const supState = (supplierState || "").trim().toLowerCase();

  if (gstPct <= 0) {
    return {
      gstPct: 0,
      cgst: 0,
      sgst: 0,
      igst: 0,
      totalTax: 0,
      totalValue: round2(taxable),
      taxType: "EXEMPT_OR_RCM",
    };
  }

  const totalTax = round2((taxable * gstPct) / 100);
  const isIntraState = supState === "" ? true : supState === plant;

  if (isIntraState) {
    const cgst = round2(totalTax / 2);
    const sgst = round2(totalTax - cgst);
    return {
      gstPct,
      cgst,
      sgst,
      igst: 0,
      totalTax: round2(cgst + sgst),
      totalValue: round2(taxable + cgst + sgst),
      taxType: "INTRA_STATE",
    };
  }

  return {
    gstPct,
    cgst: 0,
    sgst: 0,
    igst: totalTax,
    totalTax,
    totalValue: round2(taxable + totalTax),
    taxType: "INTER_STATE",
  };
}

export function computeQuoteComparison({
  quotedQty,
  basicRate,
  discountPerUnit,
  packingPerUnit,
  freightPerUnit,
  insurancePerUnit,
  otherChargesPerUnit,
  gstRateStr,
  qualityScore,
  commercialScore,
}) {
  const qty = Math.max(0, toNum(quotedQty));
  const taxableRate = round2(
    Math.max(
      0,
      toNum(basicRate) -
        toNum(discountPerUnit) +
        toNum(packingPerUnit) +
        toNum(freightPerUnit) +
        toNum(insurancePerUnit) +
        toNum(otherChargesPerUnit)
    )
  );
  const gstPct = parseGstRate(gstRateStr);
  const gstPerUnit = round2((taxableRate * gstPct) / 100);
  const landedRate = round2(taxableRate + gstPerUnit);
  const totalLandedValue = round2(landedRate * qty);
  const totalScore = round2((toNum(qualityScore) + toNum(commercialScore)) / 2);

  return {
    taxableRate,
    gstPerUnit,
    landedRate,
    totalLandedValue,
    totalScore,
  };
}

export function computePurchaseOrderTotals({
  qtyOrdered,
  basicRate,
  discount,
  packing,
  freight,
  otherCharges,
  gstRateStr,
  supplierState,
}) {
  const base = toNum(qtyOrdered) * toNum(basicRate);
  const taxableValue = round2(
    Math.max(
      0,
      base - toNum(discount) + toNum(packing) + toNum(freight) + toNum(otherCharges)
    )
  );
  const gst = computeGstSplit({
    taxableValue,
    gstRateStr,
    supplierState,
  });
  return {
    taxableValue,
    cgst: gst.cgst,
    sgst: gst.sgst,
    igst: gst.igst,
    totalPoValue: gst.totalValue,
    taxType: gst.taxType,
  };
}

export function computeGrnQuantities({ poQty, receivedQty }) {
  const po = Math.max(0, toNum(poQty));
  const rec = Math.max(0, toNum(receivedQty));
  return {
    shortQty: round2(Math.max(0, po - rec)),
    excessQty: round2(Math.max(0, rec - po)),
  };
}

export function addDaysISO(dateStr, days) {
  if (!dateStr) return "";
  const d = new Date(dateStr);
  if (Number.isNaN(d.getTime())) return "";
  d.setDate(d.getDate() + days);
  return d.toISOString().slice(0, 10);
}

export function computeMsmeDueDate({ acceptanceDate, contractualDueDate, msmeClass }) {
  const cls = (msmeClass || "").trim().toLowerCase();
  const isMsmeEligible = cls === "micro" || cls === "small";
  const msmeLimitDate = acceptanceDate ? addDaysISO(acceptanceDate, 45) : "";

  if (!isMsmeEligible) {
    return {
      isMsmeEligible: false,
      msmeLimitDate: "",
      effectiveDueDate: contractualDueDate || "",
      exceeds45DaysWarning: false,
    };
  }

  const contractual = contractualDueDate || "";
  if (contractual && msmeLimitDate) {
    const exceeds = contractual > msmeLimitDate;
    return {
      isMsmeEligible: true,
      msmeLimitDate,
      effectiveDueDate: exceeds ? msmeLimitDate : contractual,
      exceeds45DaysWarning: exceeds,
    };
  }

  return {
    isMsmeEligible: true,
    msmeLimitDate,
    effectiveDueDate: msmeLimitDate || contractual,
    exceeds45DaysWarning: false,
  };
}

export function computePaymentMetrics({
  invoiceAmount,
  advancePaid,
  otherPayments,
  effectiveDueDate,
  paymentStatus,
  today,
}) {
  const balanceDue = round2(
    Math.max(0, toNum(invoiceAmount) - toNum(advancePaid) - toNum(otherPayments))
  );
  const status = (paymentStatus || "").toLowerCase();
  let daysOverdue = 0;

  if (balanceDue > 0 && status !== "paid" && effectiveDueDate) {
    const due = new Date(effectiveDueDate);
    const now = today ? new Date(today) : new Date();
    if (!Number.isNaN(due.getTime()) && !Number.isNaN(now.getTime())) {
      const diffMs = now.setHours(0, 0, 0, 0) - due.setHours(0, 0, 0, 0);
      daysOverdue = diffMs > 0 ? Math.floor(diffMs / (1000 * 60 * 60 * 24)) : 0;
    }
  }

  return { balanceDue, daysOverdue };
}

export function computeThreeWayMatch({ poTotal, invoiceTotal, grnAcceptedQty, poQty, qcStatus }) {
  if (!grnAcceptedQty && poQty > 0) {
    return { status: "Pending GRN/QC", discrepancyReason: "GRN not yet accepted" };
  }
  if ((qcStatus || "").toLowerCase() === "pending") {
    return { status: "Pending GRN/QC", discrepancyReason: "Incoming QC pending" };
  }
  if ((qcStatus || "").toLowerCase() === "rejected") {
    return { status: "Hold", discrepancyReason: "Material rejected in QC" };
  }

  const reasons = [];
  const qtyDiff = Math.abs(toNum(grnAcceptedQty) - toNum(poQty));
  if (qtyDiff > 0.001) {
    reasons.push(`Qty variance (PO: ${poQty}, Accepted: ${grnAcceptedQty})`);
  }

  const valDiff = Math.abs(toNum(invoiceTotal) - toNum(poTotal));
  if (valDiff > 1) {
    reasons.push(`Value variance (PO: ₹${round2(poTotal)}, Inv: ₹${round2(invoiceTotal)})`);
  }

  if (reasons.length === 0) {
    return { status: "Matched", discrepancyReason: "" };
  }

  return {
    status: valDiff > 1 && qtyDiff <= 0.001 ? "Rate/Tax Mismatch" : "Qty/Value Mismatch",
    discrepancyReason: reasons.join("; "),
  };
}

export function computeStockMetrics({
  onHandQty,
  reservedQty,
  minStock,
  maxStock,
  reorderLevel,
  avgDailyConsumption,
  leadTimeDays,
  lastPurchaseRate,
}) {
  const onHand = round2(toNum(onHandQty));
  const reserved = round2(Math.max(0, toNum(reservedQty)));
  const availableQty = round2(onHand - reserved);
  const minS = toNum(minStock);
  const maxS = toNum(maxStock);
  const reorder = toNum(reorderLevel);
  const leadTimeDemand = round2(toNum(avgDailyConsumption) * toNum(leadTimeDays));

  let stockStatus = "Healthy";
  if (availableQty <= 0) {
    stockStatus = "Critical / Out of Stock";
  } else if (minS > 0 && availableQty < minS) {
    stockStatus = "Below Min";
  } else if (reorder > 0 && availableQty <= reorder) {
    stockStatus = "Reorder Now";
  } else if (maxS > 0 && availableQty > maxS) {
    stockStatus = "Overstock";
  }

  const suggestedOrderQty =
    availableQty <= reorder || (minS > 0 && availableQty < minS)
      ? round2(Math.max(0, (maxS || reorder * 2) - availableQty))
      : 0;

  const estimatedPurchaseValue = round2(suggestedOrderQty * toNum(lastPurchaseRate));

  return {
    onHandQty: onHand,
    availableQty,
    leadTimeDemand,
    suggestedOrderQty,
    estimatedPurchaseValue,
    stockStatus,
  };
}

export function computeImportLandedCost({
  foreignValue,
  exchangeRate,
  bcd,
  sws,
  igstImport,
  chaCharges,
  freight,
  insurance,
  portCharges,
  inlandFreight,
}) {
  const inrValue = round2(toNum(foreignValue) * toNum(exchangeRate));
  const landedCost = round2(
    inrValue +
      toNum(bcd) +
      toNum(sws) +
      toNum(igstImport) +
      toNum(chaCharges) +
      toNum(freight) +
      toNum(insurance) +
      toNum(portCharges) +
      toNum(inlandFreight)
  );
  return { inrValue, landedCost };
}
