import { useMemo, useRef, useState, type FormEvent, type ReactNode } from "react";
import { useMutation, useQuery, useQueryClient } from "@tanstack/react-query";
import {
Bar, BarChart, CartesianGrid, Cell, Legend, Pie, PieChart, ResponsiveContainer, Tooltip, XAxis, YAxis,
} from "recharts";
import {
  AlertTriangle, ArrowLeft, BarChart3, Bot, Calculator, CalendarDays, Check,
  Download, FileSearch, FileText, FolderArchive, Gavel, IndianRupee, Landmark, LayoutDashboard, ListOrdered, Minus, PackageCheck,
  Menu, Scale, Search, Settings, ShieldCheck, Trophy, UploadCloud, Users, Wallet, X, type LucideIcon,
} from "lucide-react";
import { api, type ApiResponse } from "./api";
import { actionFields, fileToBase64 } from "./local-runtime";
import type { Actions } from "../../server/src/actions";

const FIELDS = actionFields<typeof Actions>();

type State = ApiResponse<typeof api, "getState">;
type Row = Record<string, unknown>;
const asRows = (v: unknown): Row[] => (Array.isArray(v) ? (v as Row[]) : []);
const s = (v: unknown): string => (v == null ? "" : String(v));
const n = (v: unknown): number => (typeof v === "number" ? v : Number(v) || 0);
const b = (v: unknown): boolean => v === 1 || v === true;

export const inr = (v: number): string =>
  "₹" + v.toLocaleString("en-IN", { maximumFractionDigits: 0 });
export const inrFull = (v: number): string =>
  "₹" + v.toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
export function fmtDate(iso: string): string {
  if (!iso) return "—";
  const d = new Date(`${iso.slice(0, 10)}T00:00:00`);
  if (Number.isNaN(d.getTime())) return iso;
  return d.toLocaleDateString("en-IN", { day: "2-digit", month: "2-digit", year: "numeric" }).replace(/\//g, "-");
}
export function daysUntil(iso: string): number | null {
  if (!iso) return null;
  const d = new Date(`${iso.slice(0, 10)}T00:00:00`);
  if (Number.isNaN(d.getTime())) return null;
  const now = new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  return Math.round((d.getTime() - today.getTime()) / 86400000);
}
export function downloadFile(name: string, content: string, mime: string) {
  const url = URL.createObjectURL(new Blob([content], { type: mime }));
  const a = document.createElement("a");
  a.href = url; a.download = name; a.click();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}
export function toCsv(rows: Row[], cols: [string, string][]): string {
  const esc = (v: unknown) => `"${String(v ?? "").replace(/"/g, '""')}"`;
  return [cols.map((c) => esc(c[1])).join(","), ...rows.map((r) => cols.map((c) => esc(r[c[0]])).join(","))].join("\n");
}
export function toExcelHtml(rows: Row[], cols: [string, string][], title: string): string {
  const esc = (v: unknown) => String(v ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;");
  return `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta charset="UTF-8"></head><body><h3>${esc(title)}</h3><table border="1"><tr>${cols.map((c) => `<th>${esc(c[1])}</th>`).join("")}</tr>${rows.map((r) => `<tr>${cols.map((c) => `<td>${esc(r[c[0]])}</td>`).join("")}</tr>`).join("")}</table></body></html>`;
}

export const STATUSES = [
  "New", "AI Processing", "Under Review", "Eligibility Pending", "Eligible", "Not Eligible",
  "Costing in Progress", "Ready for Approval", "Approved for Bidding", "Bid Submitted",
  "Technical Evaluation", "Financial Evaluation", "Negotiation", "Won", "Lost", "Cancelled",
  "On Hold", "Order Received", "Work in Progress", "Completed",
];
export const CATEGORIES = [
  "IP Video Surveillance", "Access Control", "Fire Detection & Suppression",
  "Building Management", "IT Networking & Wi-Fi", "PAGA & PIDS", "Other",
];
export const ROLES = ["Super Admin", "Management", "Tender Manager", "Tender Executive", "Accounts / Finance", "Viewer"];
export const DOC_TYPES = [
  "Company PAN", "GST Certificate", "MSME Certificate", "Udyam Registration", "Company Registration",
  "Audited Balance Sheet", "CA Turnover Certificate", "Work Order", "Completion Certificate",
  "Experience Certificate", "OEM Authorization Letter", "Technical Certification", "Bank Solvency Certificate",
  "EMD Document", "Affidavit", "Declaration", "Technical Bid", "Financial Bid", "Final BOQ",
  "EMD Proof", "Bid Acknowledgement", "Submission Confirmation", "Invoice", "Tender Document", "Other",
];
export const BID_STAGES = ["Prepared", "Cost Reviewed", "Management Approval", "Approved", "Submitted"];

export function statusColor(status: string): string {
  if (["Won", "Eligible", "Completed", "Order Received"].includes(status)) return "var(--good)";
  if (["Lost", "Not Eligible", "Cancelled"].includes(status)) return "var(--bad)";
  if (["Bid Submitted", "Technical Evaluation", "Financial Evaluation", "Work in Progress"].includes(status)) return "var(--accent)";
  if (["On Hold", "Eligibility Pending", "Under Review", "AI Processing"].includes(status)) return "var(--warn)";
  return "var(--dim)";
}

export interface CostingCalc { direct: number; indirect: number; totalCost: number; grossProfit: number; netProfit: number; margin: number; markup: number; gstAmount: number; totalQuote: number }
export function costingCalc(c: Row): CostingCalc {
  const direct = n(c.material) + n(c.labour) + n(c.installation) + n(c.transport) + n(c.accessories) + n(c.subcontractor) + n(c.otherDirect);
  const indirect = n(c.admin) + n(c.finance) + n(c.bank) + n(c.processing) + n(c.warrantyProv) + n(c.amcProv) + n(c.contingency) + n(c.otherOverhead);
  const totalCost = direct + indirect + n(c.nonRecoverableGst);
  const selling = n(c.sellingExGst);
  const grossProfit = selling - direct;
  const netProfit = selling - totalCost;
  const gstAmount = (selling * n(c.gstRate)) / 100;
  return {
    direct, indirect, totalCost, grossProfit, netProfit,
    margin: selling > 0 ? (netProfit / selling) * 100 : 0,
    markup: totalCost > 0 ? (netProfit / totalCost) * 100 : 0,
    gstAmount, totalQuote: selling + gstAmount,
  };
}
export function boqLandedUnit(i: Row): number {
  return n(i.purchase) + n(i.transport) + n(i.loading) + n(i.installation) + n(i.labour) + n(i.cabling) + n(i.configuration) + n(i.testing) + n(i.misc) + n(i.warrantyProvision) + n(i.otherCost);
}


export function blockedTotals(data: State): { emd: number; pbg: number } {
  const securities = asRows(data.securities);
  const tenders = asRows(data.tenders);
  const bids = asRows(data.bids);
  const orders = asRows(data.orders);
  let emd = 0, pbg = 0;
  for (const t of tenders) {
    const secEmd = securities.filter((x) => n(x.tenderId) === n(t.id) && s(x.kind) === "EMD" && s(x.status) === "Blocked").reduce((a, x) => a + n(x.amount), 0);
    if (secEmd > 0) emd += secEmd;
    else if (bids.some((x) => n(x.tenderId) === n(t.id) && b(x.emdSubmitted) && s(x.result) !== "Lost")) emd += n(t.emdAmount);
    const secPbg = securities.filter((x) => n(x.tenderId) === n(t.id) && s(x.kind) === "PBG" && s(x.status) === "Blocked").reduce((a, x) => a + n(x.amount), 0);
    if (secPbg > 0) pbg += secPbg;
    else {
      const o = orders.find((x) => n(x.tenderId) === n(t.id) && s(x.status) !== "Completed");
      if (o) pbg += n(o.pbgAmount);
    }
  }
  return { emd, pbg };
}

export interface EligCheck { label: string; requirement: string; companyValue: string; verdict: "Pass" | "Fail" | "Verify" | "Not Required" }
export function eligibilityChecks(tender: Row, profile: Row | null): { checks: EligCheck[]; pct: number; verdict: string } {
  const checks: EligCheck[] = [];
  const p = profile ?? {};
  if (n(tender.minTurnover) > 0) {
    const have = n(p.annualTurnover);
    checks.push({ label: "Annual Turnover", requirement: `Min ${inr(n(tender.minTurnover))}`, companyValue: have > 0 ? inr(have) : "Not recorded in profile", verdict: have === 0 ? "Verify" : have >= n(tender.minTurnover) ? "Pass" : "Fail" });
  }
  if (n(tender.reqExperienceYears) > 0) {
    const have = n(p.yearsExperience);
    checks.push({ label: "Years of Experience", requirement: `${n(tender.reqExperienceYears)} years`, companyValue: have > 0 ? `${have} years` : "Not recorded in profile", verdict: have === 0 ? "Verify" : have >= n(tender.reqExperienceYears) ? "Pass" : "Fail" });
  }
  if (s(tender.similarWork)) {
    const have = n(p.similarProjects);
    checks.push({ label: "Similar Work Experience", requirement: s(tender.similarWork), companyValue: have > 0 ? `${have} similar projects recorded` : "Not recorded in profile", verdict: have > 0 ? "Verify" : "Verify" });
  }
  // A credential that is simply not recorded in SAC's own profile is "Needs
  // Verification", never a Fail — absence from the profile does not prove the
  // company lacks the credential. Fail is reserved for recorded values that
  // genuinely fall short (e.g. turnover below the tender minimum).
  if (b(tender.gstRequired)) checks.push({ label: "GST Registration", requirement: "GSTIN required", companyValue: s(p.gstin) || "Not recorded in profile — add it in Settings to verify", verdict: s(p.gstin) ? "Pass" : "Verify" });
  if (b(tender.panRequired)) checks.push({ label: "PAN", requirement: "PAN required", companyValue: s(p.pan) || "Not recorded in profile — add it in Settings to verify", verdict: s(p.pan) ? "Pass" : "Verify" });
  if (b(tender.oemRequired)) {
    const oem = s(p.oemAuthorizations);
    checks.push({ label: "OEM Authorization", requirement: s(tender.manufacturerAuth) || "OEM / manufacturer authorization required", companyValue: oem || "None recorded in profile — record OEM authorizations in Settings / Document Repository to verify", verdict: "Verify" });
  }
  if (s(tender.msmeRequired)) {
    const msme = s(p.msmeStatus);
    checks.push({ label: "MSME / Udyam", requirement: s(tender.msmeRequired), companyValue: msme || "Not recorded in profile", verdict: msme ? "Verify" : "Verify" });
  }
  if (s(tender.certificationsRequired)) {
    const certs = s(p.certifications).toLowerCase();
    const req = s(tender.certificationsRequired);
    const first = (req.split(",")[0] ?? "").trim().toLowerCase();
    checks.push({ label: "Required Certifications", requirement: req, companyValue: s(p.certifications) || "None recorded in profile", verdict: first && certs.includes(first) ? "Pass" : "Verify" });
  }
  if (s(tender.techQualification)) checks.push({ label: "Technical Qualification", requirement: s(tender.techQualification), companyValue: "Manual verification required", verdict: "Verify" });
  if (s(tender.finQualification)) checks.push({ label: "Financial Qualification", requirement: s(tender.finQualification), companyValue: "Manual verification required", verdict: "Verify" });
  const verifiable = checks.filter((c) => c.verdict === "Pass" || c.verdict === "Fail");
  const passed = verifiable.filter((c) => c.verdict === "Pass").length;
  const pct = verifiable.length > 0 ? Math.round((passed / verifiable.length) * 100) : 0;
  const verdict = checks.some((c) => c.verdict === "Fail") ? "Not Eligible" : checks.length === 0 ? "Needs Verification" : verifiable.length === checks.length && pct === 100 ? "Eligible" : "Needs Verification";
  return { checks, pct, verdict };
}

/* ---------- shared UI bits ---------- */
export function Card({ children, className = "" }: { children: ReactNode; className?: string }) {
  return <div className={`rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-5 shadow-[var(--shadow-card)] transition-shadow duration-200 ${className}`}>{children}</div>;
}
export function SectionTitle({ children, right }: { children: ReactNode; right?: ReactNode }) {
  return (
    <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
      <h2 className="font-display flex items-center gap-2.5 text-lg font-bold text-[var(--text)]">
        <span aria-hidden="true" className="h-5 w-1 shrink-0 rounded-full bg-[var(--accent)]" />
        {children}
      </h2>
      {right}
    </div>
  );
}
export function Empty({ text }: { text: string }) {
  return <div className="rounded-[var(--radius)] border border-dashed border-[var(--border-strong)] bg-[var(--surface2)] px-4 py-8 text-center text-sm text-[var(--dim)]">{text}</div>;
}
export const inputCls = "w-full rounded-lg border border-[var(--border)] bg-[var(--surface)] px-3 py-2 text-sm text-[var(--text)] shadow-[inset_0_1px_2px_rgb(18_61_33/0.05)] transition placeholder:text-[#8fae97] hover:border-[var(--border-strong)] focus:border-[var(--accent)] focus:ring-2 focus:ring-[var(--accent)]/25 focus:outline-none";
export const btnPrimary = "inline-flex items-center justify-center gap-2 rounded-lg bg-[var(--accent)] px-4 py-2 text-sm font-semibold text-white shadow-[0_2px_8px_-2px_rgb(37_150_74/0.5)] transition hover:bg-[var(--accent-strong)] active:translate-y-px disabled:opacity-50 disabled:shadow-none";
export const btnGhost = "inline-flex items-center justify-center gap-2 rounded-lg border border-[var(--border)] bg-[var(--surface)] px-3 py-2 text-sm font-medium text-[var(--text)] transition hover:border-[var(--border-strong)] hover:bg-[var(--surface2)] active:translate-y-px disabled:opacity-50";
export const btnDanger = "inline-flex items-center justify-center gap-2 rounded-lg border border-[var(--bad)]/25 bg-[var(--bad-soft)] px-3 py-2 text-sm font-medium text-[var(--bad)] transition hover:bg-red-100 active:translate-y-px disabled:opacity-50";
export function Field({ label, children }: { label: string; children: ReactNode }) {
  return (
    <label className="block">
      <span className="mb-1 block text-xs font-semibold tracking-wide text-[var(--dim)] uppercase">{label}</span>
      {children}
    </label>
  );
}
export function NumField({ label, value, onChange, disabled }: { label: string; value: number; onChange: (v: number) => void; disabled?: boolean }) {
  return (
    <Field label={label}>
      <input aria-label={label} type="number" min={0} className={inputCls} disabled={disabled} value={value || ""} onChange={(e) => onChange(Number(e.target.value) || 0)} />
    </Field>
  );
}
export function Badge({ text, color }: { text: string; color?: string }) {
  const c = color ?? "var(--accent)";
  return (
    <span className="inline-flex items-center gap-1.5 rounded-full px-2.5 py-0.5 text-xs font-semibold whitespace-nowrap" style={{ color: c, background: `color-mix(in srgb, ${c} 10%, white)`, border: `1px solid color-mix(in srgb, ${c} 35%, white)` }}>
      <span aria-hidden="true" className="h-1.5 w-1.5 shrink-0 rounded-full" style={{ background: c }} />
      {text}
    </span>
  );
}
export function TenderPicker({ tenders, value, onChange, label = "Tender" }: { tenders: Row[]; value: number; onChange: (id: number) => void; label?: string }) {
  return (
    <Field label={label}>
      <select aria-label={label} className={inputCls} value={value || ""} onChange={(e) => onChange(Number(e.target.value))}>
        <option value="">Select a tender…</option>
        {tenders.map((t) => <option key={n(t.id)} value={n(t.id)}>{s(t.tenderNo)} — {s(t.title)}</option>)}
      </select>
    </Field>
  );
}

/* ---------- Tender form (create / edit / AI review) ---------- */
export type TenderFormState = Record<string, string | number>;
export function emptyTenderForm(): TenderFormState {
  return {
    tenderNo: "", refNo: "", title: "", department: "", buyer: "", category: "", productCategory: "",
    tenderType: "", procurementType: "", location: "", deliveryLocation: "", quantity: "",
    estValue: 0, docFee: 0, emdAmount: 0, emdExemption: "", status: "New",
    publishedDate: "", downloadStart: "", clarificationStart: "", clarificationEnd: "", preBidDate: "",
    submissionStart: "", deadline: "", techOpening: "", finOpening: "", resultDate: "",
    minTurnover: 0, reqExperienceYears: 0, similarWork: "", workOrdersReq: "", completionCertReq: "",
    oemRequired: 0, manufacturerAuth: "", gstRequired: 0, panRequired: 0, msmeRequired: "",
    startupExemption: "", techQualification: "", finQualification: "", certificationsRequired: "",
    emdValidity: "", pbgAmount: 0, pbgTerms: "", securityDeposit: "", paymentTerms: "", advanceTerms: "",
    deliveryPenalty: "", liquidatedDamages: "", warrantyPeriod: "", amcRequirements: "", additionalFinancial: "",
    techSpecs: "", brandRequirements: "", modelRequirements: "", standardsRequired: "", installationReq: "",
    testingReq: "", commissioningReq: "", afterSales: "", submissionInstructions: "", specialTerms: "",
    risks: "", extractionConfidence: 0, summary: "", sourceFileName: "", fieldSources: "{}", notes: "",
  };
}
export function tenderToForm(t: Row): TenderFormState {
  const f = emptyTenderForm();
  for (const k of Object.keys(f)) {
    const v = t[k];
    if (typeof v === "number") f[k] = v;
    else if (typeof v === "string") f[k] = v;
  }
  return f;
}
const TF_TEXT: [string, string][] = [
  ["tenderNo", "Tender ID / GeM Bid Number *"], ["refNo", "Tender Reference Number"], ["title", "Tender Title *"],
  ["department", "Department / Ministry"], ["buyer", "Buyer Organization / Procuring Entity"], ["productCategory", "Product / Service Category"],
  ["tenderType", "Tender Type"], ["procurementType", "Procurement Type"], ["location", "Tender Location"],
  ["deliveryLocation", "Delivery Location"], ["quantity", "Quantity"], ["emdExemption", "EMD Exemption Availability"],
];
const TF_DATES: [string, string][] = [
  ["publishedDate", "Published Date"], ["downloadStart", "Document Download Start"], ["clarificationStart", "Clarification Start"],
  ["clarificationEnd", "Clarification End"], ["preBidDate", "Pre-Bid Meeting"], ["submissionStart", "Bid Submission Start"],
  ["deadline", "Bid Submission Deadline"], ["techOpening", "Technical Bid Opening"], ["finOpening", "Financial Bid Opening"], ["resultDate", "Expected Result Date"],
];
const TF_ELIG: [string, string][] = [
  ["similarWork", "Similar Work Experience"], ["workOrdersReq", "Previous Work Orders Required"], ["completionCertReq", "Completion Certificates Required"],
  ["manufacturerAuth", "Manufacturer Authorization"], ["msmeRequired", "MSME Requirements"], ["startupExemption", "Startup Exemption"],
  ["techQualification", "Technical Qualification"], ["finQualification", "Financial Qualification"], ["certificationsRequired", "Required Certifications"],
];
const TF_FIN: [string, string][] = [
  ["emdValidity", "EMD Validity"], ["pbgTerms", "Performance Bank Guarantee Terms"], ["securityDeposit", "Security Deposit"],
  ["paymentTerms", "Payment Terms"], ["advanceTerms", "Advance Payment Conditions"], ["deliveryPenalty", "Delivery Penalty"],
  ["liquidatedDamages", "Liquidated Damages"], ["warrantyPeriod", "Warranty Period"], ["amcRequirements", "AMC Requirements"], ["additionalFinancial", "Additional Financial Conditions"],
];
const TF_TECH: [string, string][] = [
  ["techSpecs", "Product Specifications"], ["brandRequirements", "Brand Requirements"], ["modelRequirements", "Model Requirements"],
  ["standardsRequired", "Required Standards"], ["installationReq", "Installation Requirements"], ["testingReq", "Testing Requirements"],
  ["commissioningReq", "Commissioning Requirements"], ["afterSales", "After-Sales Service"], ["submissionInstructions", "Submission Instructions"],
  ["specialTerms", "Special Terms & Conditions"], ["risks", "Identified Risks"], ["notes", "Internal Notes"],
];

export function TenderForm({ form, setForm, pages, readOnly }: { form: TenderFormState; setForm: (f: TenderFormState) => void; pages?: Record<string, string>; readOnly?: boolean }) {
  const set = (k: string, v: string | number) => setForm({ ...form, [k]: v });
  const notFound = (k: string) => s(form[k]) === "Not Found";
  const pageTag = (k: string) => pages && pages[k] ? <span className="ml-1 font-normal text-[var(--accent)]">(p. {pages[k]})</span> : null;
  const textGrid = (fields: [string, string][]) => (
    <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
      {fields.map(([k, label]) => (
        <Field key={k} label={label}>
          <input aria-label={label} className={`${inputCls} ${notFound(k) ? "border-[var(--warn)] bg-[var(--warn-soft)]" : ""}`} disabled={readOnly}
            value={s(form[k])} onChange={(e) => set(k, e.target.value)} placeholder={notFound(k) ? "Not Found in document" : ""} />
          {pageTag(k)}
        </Field>
      ))}
    </div>
  );
  return (
    <div className="space-y-6">
      <div>
        <h3 className="font-display mb-3 border-b border-[var(--border)] pb-2 text-[13px] font-bold tracking-[0.1em] text-[var(--navy)] uppercase">A · Basic Tender Details</h3>
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
          <Field label="Status">
            <select aria-label="Status" className={inputCls} disabled={readOnly} value={s(form.status)} onChange={(e) => set("status", e.target.value)}>
              {STATUSES.map((st) => <option key={st} value={st}>{st}</option>)}
            </select>
          </Field>
          <Field label="Tender Category">
            <select aria-label="Tender Category" className={inputCls} disabled={readOnly} value={s(form.category)} onChange={(e) => set("category", e.target.value)}>
              <option value="">Select category…</option>
              {CATEGORIES.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
          </Field>
          <NumField label="Estimated Tender Value (₹)" value={n(form.estValue)} onChange={(v) => set("estValue", v)} disabled={readOnly} />
          <NumField label="Tender Document Fee (₹)" value={n(form.docFee)} onChange={(v) => set("docFee", v)} disabled={readOnly} />
          <NumField label="EMD Amount (₹)" value={n(form.emdAmount)} onChange={(v) => set("emdAmount", v)} disabled={readOnly} />
        </div>
        <div className="mt-3">{textGrid(TF_TEXT)}</div>
      </div>
      <div>
        <h3 className="font-display mb-3 border-b border-[var(--border)] pb-2 text-[13px] font-bold tracking-[0.1em] text-[var(--navy)] uppercase">B · Important Dates</h3>
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
          {TF_DATES.map(([k, label]) => (
            <Field key={k} label={label}>
              <input aria-label={label} type="date" className={inputCls} disabled={readOnly} value={s(form[k]).slice(0, 10)} onChange={(e) => set(k, e.target.value)} />
            </Field>
          ))}
        </div>
      </div>
      <div>
        <h3 className="font-display mb-3 border-b border-[var(--border)] pb-2 text-[13px] font-bold tracking-[0.1em] text-[var(--navy)] uppercase">C · Eligibility Conditions</h3>
        <div className="mb-3 grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
          <NumField label="Minimum Annual Turnover (₹)" value={n(form.minTurnover)} onChange={(v) => set("minTurnover", v)} disabled={readOnly} />
          <NumField label="Required Years of Experience" value={n(form.reqExperienceYears)} onChange={(v) => set("reqExperienceYears", v)} disabled={readOnly} />
          {([["oemRequired", "OEM Authorization Required"], ["gstRequired", "GST Registration Required"], ["panRequired", "PAN Required"]] as [string, string][]).map(([k, label]) => (
            <Field key={k} label={label}>
              <select aria-label={label} className={inputCls} disabled={readOnly} value={n(form[k])} onChange={(e) => set(k, Number(e.target.value))}>
                <option value={0}>No / Not stated</option><option value={1}>Yes</option>
              </select>
            </Field>
          ))}
        </div>
        {textGrid(TF_ELIG)}
      </div>
      <div>
        <h3 className="font-display mb-3 border-b border-[var(--border)] pb-2 text-[13px] font-bold tracking-[0.1em] text-[var(--navy)] uppercase">D · Financial Conditions</h3>
        <div className="mb-3 grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
          <NumField label="Performance Bank Guarantee (₹)" value={n(form.pbgAmount)} onChange={(v) => set("pbgAmount", v)} disabled={readOnly} />
        </div>
        {textGrid(TF_FIN)}
      </div>
      <div>
        <h3 className="font-display mb-3 border-b border-[var(--border)] pb-2 text-[13px] font-bold tracking-[0.1em] text-[var(--navy)] uppercase">E · Technical Conditions & Other</h3>
        {textGrid(TF_TECH)}
      </div>
    </div>
  );
}

const TENDER_NUM_FIELDS = new Set(["estValue", "docFee", "emdAmount", "minTurnover", "reqExperienceYears", "pbgAmount", "extractionConfidence"]);
const TENDER_BOOL_FIELDS = new Set(["oemRequired", "gstRequired", "panRequired"]);
// Mirrors the createTender/updateTender request caps in server/src/actions.ts.
// Extracted GeM clause text is truncated to the cap instead of failing the save.
const TENDER_TEXT_CAPS: Record<string, number> = {
  tenderNo: 120, refNo: 300, title: 1000, department: 1000, buyer: 1000, category: 500, productCategory: 500,
  tenderType: 300, procurementType: 300, location: 1000, deliveryLocation: 1000, quantity: 2000, emdExemption: 2000,
  status: 60, similarWork: 8000, workOrdersReq: 4000, completionCertReq: 4000, manufacturerAuth: 4000,
  msmeRequired: 1000, startupExemption: 1000, techQualification: 8000, finQualification: 8000,
  certificationsRequired: 4000, emdValidity: 1000, pbgTerms: 4000, securityDeposit: 4000, paymentTerms: 8000,
  advanceTerms: 4000, deliveryPenalty: 4000, liquidatedDamages: 4000, warrantyPeriod: 1000, amcRequirements: 4000,
  additionalFinancial: 8000, techSpecs: 20000, brandRequirements: 4000, modelRequirements: 4000,
  standardsRequired: 4000, installationReq: 8000, testingReq: 8000, commissioningReq: 8000, afterSales: 4000,
  submissionInstructions: 8000, specialTerms: 8000, risks: 8000, summary: 12000, sourceFileName: 300, fieldSources: 20000, notes: 8000,
};

export function formToPayload(f: TenderFormState) {
  const out: Record<string, string | number> = {};
  for (const [k, v] of Object.entries(f)) {
    if (TENDER_NUM_FIELDS.has(k)) {
      // A numeric field the document did not state arrives as "Not Found" or
      // "" — it must reach the server as the number 0, never as a string, or
      // request validation rejects the whole save.
      out[k] = typeof v === "number" ? v : Number(String(v).replace(/[^0-9.]/g, "")) || 0;
    } else if (TENDER_BOOL_FIELDS.has(k)) {
      out[k] = v === 1 || v === "1" || v === "Yes" ? 1 : 0;
    } else if (typeof v === "string") {
      const cleaned = v === "Not Found" ? "" : v;
      out[k] = cleaned.slice(0, TENDER_TEXT_CAPS[k] ?? 8000);
    } else {
      out[k] = v;
    }
  }
  return out;
}

// Turns an action failure into the specific reason (field-level validation
// issues when the server provides them) instead of a generic failure line.
export function errText(e: unknown, fallback: string): string {
  if (e && typeof e === "object") {
    const issues = (e as { issues?: unknown }).issues;
    if (Array.isArray(issues) && issues.length > 0) {
      return issues.map((i) => {
        const it = i as { path?: unknown; message?: unknown };
        const path = Array.isArray(it.path) ? it.path.map(String).join(".") : "";
        return `${path ? `${path}: ` : ""}${String(it.message ?? "invalid value")}`;
      }).join(" · ");
    }
    const msg = (e as { message?: unknown }).message;
    if (typeof msg === "string" && msg.trim() && !/something went wrong/i.test(msg)) return msg;
  }
  return fallback;
}

/* ================= VIEWS ================= */
function useInvalidate() {
  const qc = useQueryClient();
  return () => qc.invalidateQueries({ queryKey: ["state"] });
}

function Kpi({ label, value, sub, accent }: { label: string; value: string; sub?: string; accent?: string }) {
  return (
    <div className="relative overflow-hidden rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-3.5 shadow-[var(--shadow-card)]">
      <span aria-hidden="true" className="absolute inset-x-0 top-0 h-[3px]" style={{ background: accent ?? "var(--navy)" }} />
      <p className="text-[11px] font-semibold tracking-[0.08em] text-[var(--dim)] uppercase">{label}</p>
      <p className="font-display mt-1 text-[22px] leading-7 font-bold [font-variant-numeric:tabular-nums]" style={{ color: accent ?? "var(--navy)" }}>{value}</p>
      {sub && <p className="mt-0.5 text-xs text-[var(--dim)]">{sub}</p>}
    </div>
  );
}

export function Dashboard({ data, go, openTender }: { data: State; go: (v: string) => void; openTender: (id: number) => void }) {
  const tenders = asRows(data.tenders);
  const bids = asRows(data.bids);
  const orders = asRows(data.orders);
  const costings = asRows(data.costings);
  const expenses = asRows(data.expenses);
  const documents = asRows(data.documents);
  const costingByTender = useMemo(() => new Map(costings.map((c) => [n(c.tenderId), costingCalc(c)])), [costings]);
  const byStatus = (st: string) => tenders.filter((t) => s(t.status) === st).length;
  const submitted = bids.filter((x) => s(x.approvalStage) === "Submitted");
  const underEval = tenders.filter((t) => ["Bid Submitted", "Technical Evaluation", "Financial Evaluation", "Negotiation"].includes(s(t.status))).length;
  const won = tenders.filter((t) => s(t.status) === "Won" || bids.some((x) => n(x.tenderId) === n(t.id) && s(x.result) === "Won"));
  const lost = tenders.filter((t) => s(t.status) === "Lost" || bids.some((x) => n(x.tenderId) === n(t.id) && s(x.result) === "Lost"));
  const totalTenderValue = tenders.reduce((a, t) => a + n(t.estValue), 0);
  const totalQuoted = submitted.reduce((a, x) => a + n(x.quotedExGst) * (1 + n(x.gstRate) / 100), 0);
  const quotedEx = submitted.reduce((a, x) => a + n(x.quotedExGst), 0);
  let gross = 0, net = 0;
  for (const x of submitted) {
    const c = costingByTender.get(n(x.tenderId));
    if (c) { gross += n(x.quotedExGst) - c.direct; net += n(x.quotedExGst) - c.totalCost; }
  }
  const actualProfit = orders.reduce((a, o) => a + (n(o.awardValue) - expenses.filter((e) => n(e.orderId) === n(o.id)).reduce((x, e) => x + n(e.amount), 0)), 0);
  const bt = blockedTotals(data);
  const emdBlocked = bt.emd;
  const pbgBlocked = bt.pbg;

  const months = useMemo(() => {
    const out: { month: string; tenders: number; bidValue: number; won: number; lost: number }[] = [];
    const now = new Date();
    for (let i = 5; i >= 0; i--) {
      const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
      const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
      const label = d.toLocaleDateString("en-IN", { month: "short", year: "2-digit" });
      const mt = tenders.filter((t) => s(t.createdAt).slice(0, 7) === key);
      const mb = bids.filter((x) => s(x.submissionDate).slice(0, 7) === key || s(x.createdAt).slice(0, 7) === key);
      out.push({
        month: label, tenders: mt.length,
        bidValue: Math.round(mb.reduce((a, x) => a + n(x.quotedExGst), 0) / 100000),
        won: mt.filter((t) => s(t.status) === "Won").length, lost: mt.filter((t) => s(t.status) === "Lost").length,
      });
    }
    return out;
  }, [tenders, bids]);
  const winLoss = [
    { name: "Won", value: won.length, fill: "#43b06b" },
    { name: "Lost", value: lost.length, fill: "#cf222e" },
    { name: "In Progress", value: Math.max(0, tenders.length - won.length - lost.length), fill: "#25964a" },
  ].filter((x) => x.value > 0);
  const catData = CATEGORIES.map((c) => ({ name: c.length > 18 ? c.slice(0, 18) + "…" : c, count: tenders.filter((t) => s(t.category) === c).length })).filter((x) => x.count > 0);
  const profitCompare = tenders.filter((t) => costingByTender.has(n(t.id))).slice(0, 8).map((t) => {
    const c = costingByTender.get(n(t.id));
    const o = orders.find((x) => n(x.tenderId) === n(t.id));
    const actual = o ? n(o.awardValue) - expenses.filter((e) => n(e.orderId) === n(o.id)).reduce((a, e) => a + n(e.amount), 0) : 0;
    return { name: s(t.tenderNo).slice(0, 14), Estimated: Math.round((c?.netProfit ?? 0) / 100000), Actual: Math.round(actual / 100000) };
  });
  const deadlines = tenders
    .filter((t) => s(t.deadline) && !["Won", "Lost", "Cancelled", "Completed"].includes(s(t.status)))
    .map((t) => ({ t, d: daysUntil(s(t.deadline)) }))
    .filter((x) => x.d !== null)
    .sort((a, b2) => (a.d ?? 0) - (b2.d ?? 0))
    .slice(0, 6);
  const highValue = [...tenders].filter((t) => !["Won", "Lost", "Cancelled"].includes(s(t.status))).sort((a, b2) => n(b2.estValue) - n(a.estValue)).slice(0, 5);
  const today = new Date().toISOString().slice(0, 10);
  const pendingDocs = documents.filter((d) => !b(d.verified) || (s(d.expiryDate) && s(d.expiryDate) < today));

  return (
    <div className="space-y-5">
      <div className="grid grid-cols-2 gap-3 sm:grid-cols-3 xl:grid-cols-6">
        <Kpi label="Total Tenders" value={String(tenders.length)} />
        <Kpi label="New Tenders" value={String(byStatus("New") + byStatus("AI Processing"))} />
        <Kpi label="Under Review" value={String(byStatus("Under Review") + byStatus("Eligibility Pending"))} />
        <Kpi label="Eligible Tenders" value={String(byStatus("Eligible"))} accent="var(--good)" />
        <Kpi label="Not Eligible" value={String(byStatus("Not Eligible"))} accent="var(--bad)" />
        <Kpi label="Bids Submitted" value={String(submitted.length)} />
        <Kpi label="Bids Under Evaluation" value={String(underEval)} />
        <Kpi label="Tenders Won" value={String(won.length)} accent="var(--good)" />
        <Kpi label="Tenders Lost" value={String(lost.length)} accent="var(--bad)" />
        <Kpi label="Active Orders" value={String(orders.filter((o) => s(o.status) === "Active" || s(o.status) === "Work in Progress").length)} />
        <Kpi label="Total Tender Value" value={inr(totalTenderValue)} />
        <Kpi label="Total Quoted Value" value={inr(totalQuoted)} sub="incl. GST, submitted bids" />
        <Kpi label="Expected Revenue" value={inr(quotedEx)} sub="excl. GST, submitted bids" />
        <Kpi label="Est. Gross Profit" value={inr(gross)} accent={gross >= 0 ? "var(--good)" : "var(--bad)"} />
        <Kpi label="Est. Net Profit" value={inr(net)} accent={net >= 0 ? "var(--good)" : "var(--bad)"} />
        <Kpi label="Actual Realized Profit" value={inr(actualProfit)} sub="from orders, net of actual expenses" accent={actualProfit >= 0 ? "var(--good)" : "var(--bad)"} />
        <Kpi label="EMD Blocked" value={inr(emdBlocked)} accent="var(--warn)" />
        <Kpi label="PBG / Security Blocked" value={inr(pbgBlocked)} accent="var(--warn)" />
      </div>

      {(() => {
        const openT = tenders.filter((t) => !["Won", "Lost", "Cancelled", "Completed", "Order Received", "Work in Progress"].includes(s(t.status)));
        const decs = openT.map((t) => ({ t, d: evaluateDecision(t, data, { advancePct: 50, collectionDays: 45 }) }));
        const below = decs.filter((x) => x.d.belowMinValue);
        const notRec = decs.filter((x) => x.d.recommendation === "NOT RECOMMENDED" || x.d.recommendation === "NOT ELIGIBLE");
        const top = [...decs].sort((a, b2) => b2.d.score - a.d.score)[0];
        if (decs.length === 0) return null;
        return (
          <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
            <button type="button" className="rounded-[var(--radius)] border border-[var(--bad)]/25 bg-[var(--bad-soft)] p-4 text-left shadow-[var(--shadow-card)] transition hover:shadow-[var(--shadow-pop)]" onClick={() => go("decision")}>
              <p className="text-[11px] font-bold tracking-[0.08em] text-[var(--bad)] uppercase">Below SAC Minimum / Not Recommended</p>
              <p className="font-display mt-1.5 text-xl font-bold text-[var(--bad)]">{below.length} below minimum · {notRec.length} not recommended</p>
              <p className="mt-1 text-xs leading-5 text-[var(--dim)]">Minimum tender value: {inr(n((data.rules as unknown as Row | null)?.minTenderValue))}. Open the Decision Engine to review or override with a recorded reason.</p>
            </button>
            <button type="button" className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-4 text-left shadow-[var(--shadow-card)] transition hover:border-[var(--border-strong)] hover:shadow-[var(--shadow-pop)]" onClick={() => go("decision")}>
              <p className="text-[11px] font-bold tracking-[0.08em] text-[var(--dim)] uppercase">Highest-Ranked Open Tender</p>
              <p className="font-display mt-1.5 text-base font-bold text-[var(--navy)]">{top ? `${s(top.t.tenderNo)} — Score ${top.d.score}/100` : "—"}</p>
              <p className="mt-1 text-xs leading-5 text-[var(--dim)]">{top ? `${top.d.recommendation} · ${s(top.t.title).slice(0, 60)}` : ""}</p>
            </button>
            <button type="button" className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-4 text-left shadow-[var(--shadow-card)] transition hover:border-[var(--border-strong)] hover:shadow-[var(--shadow-pop)]" onClick={() => go("finance")}>
              <p className="text-[11px] font-bold tracking-[0.08em] text-[var(--dim)] uppercase">Financial Capacity</p>
              <p className="font-display mt-1.5 text-base font-bold text-[var(--navy)]">WC {inr(n((data.rules as unknown as Row | null)?.workingCapital))} · EMD avail. {inr(Math.max(0, n((data.rules as unknown as Row | null)?.emdBudget) - emdBlocked))}</p>
              <p className="mt-1 text-xs leading-5 text-[var(--dim)]">Open the Financial Dashboard for profit, cash flow and capacity analysis.</p>
            </button>
          </div>
        );
      })()}

      {tenders.length === 0 && (
        <Card>
          <p className="text-sm text-[var(--dim)]">No tender records yet — every figure above is calculated live from stored records, so the dashboard starts at zero. Begin by uploading a GeM tender document for AI extraction, or add a tender manually.</p>
          <div className="mt-3 flex flex-wrap gap-2">
            <button type="button" className={btnPrimary} onClick={() => go("upload")}>Upload Tender (AI)</button>
            <button type="button" className={btnGhost} onClick={() => go("tenders")}>Go to All Tenders</button>
          </div>
        </Card>
      )}

      <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
        <Card>
          <SectionTitle>Monthly Tender Participation</SectionTitle>
          {tenders.length === 0 ? <Empty text="No tenders recorded yet." /> : (
            <ResponsiveContainer width="100%" height={230}>
              <BarChart data={months}>
                <CartesianGrid strokeDasharray="3 3" stroke="#cfe7d2" />
                <XAxis dataKey="month" fontSize={12} /><YAxis fontSize={12} allowDecimals={false} />
                <Tooltip /><Legend />
                <Bar dataKey="tenders" name="Tenders added" fill="#17512c" radius={[4, 4, 0, 0]} />
                <Bar dataKey="won" name="Won" fill="#43b06b" radius={[4, 4, 0, 0]} />
                <Bar dataKey="lost" name="Lost" fill="#cf222e" radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          )}
        </Card>
        <Card>
          <SectionTitle>Win / Loss Ratio & Monthly Bidding Value</SectionTitle>
          {tenders.length === 0 ? <Empty text="No tenders recorded yet." /> : (
            <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
              <ResponsiveContainer width="100%" height={210}>
                <PieChart>
                  <Pie data={winLoss} dataKey="value" nameKey="name" innerRadius={45} outerRadius={75} paddingAngle={2}>
                    {winLoss.map((w) => <Cell key={w.name} fill={w.fill} />)}
                  </Pie>
                  <Tooltip /><Legend />
                </PieChart>
              </ResponsiveContainer>
              <ResponsiveContainer width="100%" height={210}>
                <BarChart data={months}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#cfe7d2" />
                  <XAxis dataKey="month" fontSize={11} /><YAxis fontSize={11} />
                  <Tooltip formatter={(v) => [`₹${v} lakh`, "Bid value"]} />
                  <Bar dataKey="bidValue" name="Bid value (₹ lakh)" fill="#25964a" radius={[4, 4, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          )}
          {tenders.length > 0 && <p className="mt-1 text-xs text-[var(--dim)]">Win rate: {won.length + lost.length > 0 ? Math.round((won.length / (won.length + lost.length)) * 100) : 0}% of decided tenders ({won.length} won / {lost.length} lost).</p>}
        </Card>
        <Card>
          <SectionTitle>Estimated vs Actual Profit (₹ lakh)</SectionTitle>
          {profitCompare.length === 0 ? <Empty text="Add a costing to a tender to see profit comparison." /> : (
            <ResponsiveContainer width="100%" height={230}>
              <BarChart data={profitCompare}>
                <CartesianGrid strokeDasharray="3 3" stroke="#cfe7d2" />
                <XAxis dataKey="name" fontSize={11} /><YAxis fontSize={12} />
                <Tooltip formatter={(v) => [`₹${v} lakh`]} /><Legend />
                <Bar dataKey="Estimated" fill="#25964a" radius={[4, 4, 0, 0]} />
                <Bar dataKey="Actual" fill="#43b06b" radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          )}
        </Card>
        <Card>
          <SectionTitle>Category-wise Performance</SectionTitle>
          {catData.length === 0 ? <Empty text="No categorized tenders yet." /> : (
            <ResponsiveContainer width="100%" height={230}>
              <BarChart data={catData} layout="vertical">
                <CartesianGrid strokeDasharray="3 3" stroke="#cfe7d2" />
                <XAxis type="number" fontSize={12} allowDecimals={false} /><YAxis type="category" dataKey="name" fontSize={11} width={130} />
                <Tooltip />
                <Bar dataKey="count" name="Tenders" fill="#17512c" radius={[0, 4, 4, 0]} />
              </BarChart>
            </ResponsiveContainer>
          )}
        </Card>
      </div>

      <div className="grid grid-cols-1 gap-4 lg:grid-cols-3">
        <Card>
          <SectionTitle>Upcoming Deadlines</SectionTitle>
          {deadlines.length === 0 ? <Empty text="No upcoming bid deadlines." /> : (
            <ul className="space-y-2">
              {deadlines.map(({ t, d }) => (
                <li key={n(t.id)}>
                  <button type="button" className="w-full text-left" onClick={() => openTender(n(t.id))}>
                    <span className="flex items-center justify-between gap-2">
                      <span className="text-sm font-medium text-[var(--text)]">{s(t.tenderNo)} — {s(t.title).slice(0, 42)}</span>
                      <Badge text={d !== null && d < 0 ? `${Math.abs(d)}d overdue` : d === 0 ? "Today" : `${d}d left`} color={d !== null && d <= 1 ? "var(--bad)" : d !== null && d <= 3 ? "var(--warn)" : "var(--accent)"} />
                    </span>
                    <span className="text-xs text-[var(--dim)]">Closes {fmtDate(s(t.deadline))}</span>
                  </button>
                </li>
              ))}
            </ul>
          )}
        </Card>
        <Card>
          <SectionTitle>High-Value Opportunities</SectionTitle>
          {highValue.length === 0 ? <Empty text="No open tenders yet." /> : (
            <ul className="space-y-2">
              {highValue.map((t) => (
                <li key={n(t.id)}>
                  <button type="button" className="w-full text-left" onClick={() => openTender(n(t.id))}>
                    <span className="flex items-center justify-between gap-2">
                      <span className="text-sm font-medium text-[var(--text)]">{s(t.title).slice(0, 44)}</span>
                      <span className="font-display text-sm font-bold text-[var(--navy)]">{inr(n(t.estValue))}</span>
                    </span>
                    <span className="text-xs text-[var(--dim)]">{s(t.department)} · {s(t.status)}</span>
                  </button>
                </li>
              ))}
            </ul>
          )}
        </Card>
        <Card>
          <SectionTitle>Compliance & Activity</SectionTitle>
          <p className="mb-2 text-sm text-[var(--text)]"><strong>{pendingDocs.length}</strong> document(s) unverified or expired.</p>
          {pendingDocs.slice(0, 4).map((d) => (
            <p key={n(d.id)} className="text-xs text-[var(--dim)]">• {s(d.name)}{s(d.expiryDate) && s(d.expiryDate) < today ? ` — expired ${fmtDate(s(d.expiryDate))}` : " — pending verification"}</p>
          ))}
          <h3 className="font-display mt-4 mb-2 text-xs font-bold tracking-wide text-[var(--dim)] uppercase">Recent Activity</h3>
          {asRows(data.audit).length === 0 ? <p className="text-xs text-[var(--dim)]">No activity recorded yet.</p> : asRows(data.audit).slice(0, 6).map((a) => (
            <p key={n(a.id)} className="mb-1 text-xs text-[var(--dim)]"><span className="font-semibold text-[var(--text)]">{s(a.action)}</span> — {s(a.detail)} <span>({fmtDate(s(a.createdAt).slice(0, 10))})</span></p>
          ))}
        </Card>
      </div>
    </div>
  );
}

export function decisionColor(r: string): string {
  if (r.startsWith("HIGH") || r === "RECOMMENDED") return "var(--good)";
  if (r === "NEEDS MANAGEMENT REVIEW") return "var(--warn)";
  return "var(--bad)";
}

/* ---------- Simple home: upload → autofill → automatic rules verdict ---------- */
export function HomeView({ data, canEdit, go, openTender }: { data: State; canEdit: boolean; go: (v: string) => void; openTender: (id: number) => void }) {
  const tenders = asRows(data.tenders);
  const bids = asRows(data.bids);
  const orders = asRows(data.orders);
  const expenses = asRows(data.expenses);
  const rules = (data.rules as unknown as Row | null) ?? null;
  const bt = blockedTotals(data);
  const won = tenders.filter((t) => s(t.status) === "Won" || bids.some((x) => n(x.tenderId) === n(t.id) && s(x.result) === "Won")).length;
  const submitted = bids.filter((x) => s(x.approvalStage) === "Submitted").length;
  const actualProfit = orders.reduce((a, o) => a + (n(o.awardValue) - expenses.filter((e) => n(e.orderId) === n(o.id)).reduce((x, e) => x + n(e.amount), 0)), 0);
  const open = tenders.filter((t) => !["Won", "Lost", "Cancelled", "Completed"].includes(s(t.status)));
  const ranked = open
    .map((t) => ({ t, d: evaluateDecision(t, data, { advancePct: 50, collectionDays: 45 }) }))
    .sort((a, b2) => b2.d.score - a.d.score);
  const recommended = ranked.filter(({ d }) => d.recommendation === "RECOMMENDED" || d.recommendation.startsWith("HIGH")).length;
  const stats: { label: string; value: string; icon: LucideIcon; color: string }[] = [
    { label: "Total Tenders", value: String(tenders.length), icon: FileSearch, color: "var(--navy)" },
    { label: "Recommended", value: String(recommended), icon: ShieldCheck, color: "var(--good)" },
    { label: "Bids Submitted", value: String(submitted), icon: Gavel, color: "var(--accent)" },
    { label: "Won", value: String(won), icon: Trophy, color: "var(--good)" },
    { label: "EMD Blocked", value: inr(bt.emd), icon: Landmark, color: "var(--warn)" },
    { label: "Actual Profit", value: inr(actualProfit), icon: IndianRupee, color: actualProfit >= 0 ? "var(--good)" : "var(--bad)" },
  ];
  return (
    <div className="space-y-4">
      <UploadView data={data} canEdit={canEdit} go={go} openTender={openTender} embedded />
      <div className="grid grid-cols-2 gap-3 sm:grid-cols-3 xl:grid-cols-6">
        {stats.map(({ label, value, icon: Icon, color }) => (
          <div key={label} className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-3.5 shadow-[var(--shadow-card)] transition duration-200 hover:-translate-y-0.5 hover:border-[var(--border-strong)] hover:shadow-[var(--shadow-pop)]">
            <span className="mb-2 flex h-8 w-8 items-center justify-center rounded-lg" style={{ background: `color-mix(in srgb, ${color} 12%, white)`, color }}>
              <Icon size={17} strokeWidth={2.2} />
            </span>
            <p className="font-display text-xl leading-6 font-bold [font-variant-numeric:tabular-nums]" style={{ color }}>{value}</p>
            <p className="mt-0.5 text-[11px] font-semibold tracking-[0.08em] text-[var(--dim)] uppercase">{label}</p>
          </div>
        ))}
      </div>
      <p className="-mt-1 text-center text-xs text-[var(--dim)]">
        Your rules: min tender value <strong className="text-[var(--text)]">{inr(n(rules?.minTenderValue))}</strong> · min margin <strong className="text-[var(--text)]">{n(rules?.minProfitMargin)}%</strong> · min profit <strong className="text-[var(--text)]">{inr(n(rules?.minNetProfit))}</strong>
        {"  "}
        <button type="button" className="font-semibold text-[var(--accent)] underline underline-offset-2" onClick={() => go("settings")}>Change rules in Settings</button>
      </p>
      <Card>
        <SectionTitle right={<button type="button" className={btnGhost} onClick={() => go("tenders")}>All Tenders</button>}>
          Your Tenders — Automatic Verdict
        </SectionTitle>
        <p className="mb-3 text-xs text-[var(--dim)]">Every tender below is checked automatically against your business rules, eligibility and costing. Tap a tender to see its full decision, all details and next steps on one page — and every tender carries its summary with it: use the icons on a row to generate its AI summary or download its Summary PDF at any time.</p>
        {ranked.length === 0 ? (
          <Empty text={tenders.length === 0 ? "No tenders yet. Upload your first GeM tender PDF above — details autofill and the verdict appears here automatically." : "No open tenders right now."} />
        ) : (
          <ul className="divide-y divide-[var(--border)]">
            {ranked.map(({ t, d }) => {
              const days = daysUntil(s(t.deadline));
              const sc = decisionColor(d.recommendation);
              return (
                <li key={n(t.id)} className="-mx-2 flex items-center gap-1 rounded-xl px-2 py-1 transition hover:bg-[var(--surface2)]">
                  <button type="button" className="flex min-w-0 flex-1 items-center gap-3 py-2 text-left" onClick={() => openTender(n(t.id))}>
                    <span className="relative h-11 w-11 shrink-0" role="img" aria-label={`Priority score ${d.score} of 100`}>
                      <svg viewBox="0 0 44 44" className="h-11 w-11 -rotate-90">
                        <circle cx="22" cy="22" r="19" fill="none" stroke="var(--surface3)" strokeWidth="4" />
                        <circle cx="22" cy="22" r="19" fill="none" stroke={sc} strokeWidth="4" strokeLinecap="round" strokeDasharray={`${(Math.max(0, Math.min(100, d.score)) / 100) * 119.4} 119.4`} />
                      </svg>
                      <span className="font-display absolute inset-0 flex items-center justify-center text-[13px] font-bold text-[var(--navy)]">{d.score}</span>
                    </span>
                    <span className="min-w-0 flex-1">
                      <span className="block truncate text-sm font-semibold text-[var(--text)]">{s(t.title) || s(t.tenderNo)}</span>
                      <span className="block truncate text-xs text-[var(--dim)]">{s(t.tenderNo)} · {s(t.department)} · {n(t.estValue) > 0 ? inr(n(t.estValue)) : "Value not stated in document"}</span>
                    </span>
                    <span className="flex shrink-0 flex-col items-end justify-center gap-1.5 sm:flex-row sm:flex-wrap sm:items-center sm:justify-end sm:gap-2">
                      {days !== null && (
                        <Badge text={days < 0 ? `${Math.abs(days)}d overdue` : days === 0 ? "Closes today" : `${days}d left`} color={days <= 1 ? "var(--bad)" : days <= 3 ? "var(--warn)" : "var(--accent)"} />
                      )}
                      <Badge text={d.recommendation} color={sc} />
                    </span>
                  </button>
                  <TenderSummaryActions tender={t} canEdit={canEdit} compact />
                </li>
              );
            })}
          </ul>
        )}
      </Card>
    </div>
  );
}

async function extractFileText(file: File): Promise<string> {
  const name = file.name.toLowerCase();
  if (name.endsWith(".txt") || name.endsWith(".csv") || name.endsWith(".md")) return await file.text();
  if (name.endsWith(".pdf")) {
    // The PDF is parsed on the server with PDF.js (extractPdfText action),
    // which returns its text layer page by page under "[Page N]" markers.
    // GeM PDFs compress their content streams (FlateDecode), so the text
    // only exists after real decoding — scanning the raw bytes in the
    // browser finds nothing. A scanned-image PDF has no text layer and
    // comes back empty, so the caller shows the honest paste-text /
    // manual-entry fallback instead of inventing data.
    const conv = await fileToBase64(file);
    const res = await api.extractPdfText({ fileName: file.name, fileBase64: conv.dataBase64 });
    return res.text;
  }
  return "";
}

/* One-shot note shown at the top of a tender page after navigation (e.g.
   "this tender was already saved — the existing record was opened"). */
export function setOpenNote(msg: string) { try { sessionStorage.setItem("sac-tender-note", msg); } catch { /* storage unavailable */ } }
export function takeOpenNote(): string {
  try { const v = sessionStorage.getItem("sac-tender-note") ?? ""; sessionStorage.removeItem("sac-tender-note"); return v; } catch { return ""; }
}
export interface ExtractedBoq { description: string; qty: number; unit: string; specs: string }

export function UploadView({ data, canEdit, openTender, embedded }: { data: State; canEdit: boolean; go: (v: string) => void; openTender: (id: number) => void; embedded?: boolean }) {
  const invalidate = useInvalidate();
  const [fileName, setFileName] = useState("");
  const [pasteText, setPasteText] = useState("");
  const [extracting, setExtracting] = useState(false);
  const [note, setNote] = useState("");
  const [confidence, setConfidence] = useState(0);
  const [pages, setPages] = useState<Record<string, string>>({});
  const [form, setForm] = useState<TenderFormState | null>(null);
  const [boq, setBoq] = useState<ExtractedBoq[]>([]);
  const [err, setErr] = useState("");
  const fileRef = useRef<HTMLInputElement>(null);
  const sourceFileRef = useRef<File | null>(null);
  const [dragOver, setDragOver] = useState(false);

  // If the extracted Bid Number is already in the database, this upload is a
  // re-upload — never an error and never a duplicate. The user can open the
  // saved tender or update it with the freshly extracted details.
  const existingTender = form ? asRows(data.tenders).find((t) => s(t.tenderNo).trim().toLowerCase() === s(form.tenderNo).trim().toLowerCase() && s(form.tenderNo).trim() !== "") : undefined;
  const boqPayload = () => boq.map((x) => ({ description: x.description, productName: x.description, specs: x.specs, unit: x.unit || "Nos", qty: x.qty }));

  // Preserve the original uploaded document with the saved tender, so the
  // PDF can be opened / downloaded later from the tender page and the
  // Document Repository. Best-effort only: a storage hiccup must never fail
  // the tender save itself, and re-uploads never store a second copy.
  async function storeOriginal(tenderId: number) {
    const file = sourceFileRef.current;
    if (!file || !tenderId) return;
    const already = asRows(data.documents).some((d) => n(d.tenderId) === tenderId && s(d.fileName) === file.name && s(d.blobKey) !== "");
    if (already) return;
    try {
      const conv = await fileToBase64(file);
      if (conv.dataBase64.length > 13000000) return;
      await api.saveDocument({
        tenderId, docType: "Tender Document",
        name: `Original tender document — ${file.name}`,
        fileBase64: conv.dataBase64, fileName: file.name, mimeType: conv.mimeType || file.type || "application/pdf",
      });
    } catch { /* best-effort preservation only */ }
  }

  const createMut = useMutation({
    mutationFn: async (f: TenderFormState) => {
      const res = await api.createTender({ ...(formToPayload(f) as object), boqItems: boqPayload() } as never);
      await storeOriginal(res.id);
      return res;
    },
    onSuccess: (res) => {
      invalidate();
      if (res.alreadyExists) setOpenNote(`Bid Number ${s(form?.tenderNo)} is already saved — the existing tender was opened instead of creating a duplicate. To refresh it with newly extracted details, upload the document again and choose "Update saved tender".`);
      openTender(res.id);
    },
    onError: (e) => setErr(errText(e, "The tender could not be saved and the server returned no specific reason. Please try again.")),
  });
  const updateMut = useMutation({
    mutationFn: async (f: TenderFormState) => {
      const res = await api.updateTender({ id: n(existingTender?.id), ...(formToPayload(f) as object), boqItems: boqPayload() } as never);
      await storeOriginal(n(existingTender?.id));
      return res;
    },
    onSuccess: () => {
      const id = n(existingTender?.id);
      invalidate();
      setOpenNote(`The saved tender ${s(form?.tenderNo)} was updated with the details extracted from this upload${boq.length > 0 ? ", including its BOQ lines" : ""}.`);
      openTender(id);
    },
    onError: (e) => setErr(errText(e, "The saved tender could not be updated and the server returned no specific reason. Please try again.")),
  });

  async function runExtraction(text: string, name: string) {
    setExtracting(true); setErr(""); setNote("");
    try {
      const res = await api.extractTender({ fileName: name, text });
      const f = emptyTenderForm();
      const numFields = new Set(["estValue", "docFee", "emdAmount", "minTurnover", "reqExperienceYears", "pbgAmount"]);
      const boolFields = new Set(["oemRequired", "gstRequired", "panRequired"]);
      for (const [k, v] of Object.entries(res.fields)) {
        if (!(k in f)) continue;
        // Numeric and Yes/No fields keep a numeric form value even when the
        // document did not state them (0 = not stated) — putting the text
        // "Not Found" into them made REVIEW & SAVE fail validation.
        if (numFields.has(k)) { const num = Number(String(v).replace(/[^0-9.]/g, "")); f[k] = v !== "Not Found" && Number.isFinite(num) ? num : 0; continue; }
        if (boolFields.has(k)) { f[k] = v.toLowerCase().startsWith("y") ? 1 : 0; continue; }
        if (v === "Not Found") { f[k] = "Not Found"; continue; }
        f[k] = v;
      }
      f.status = "Under Review";
      f.extractionConfidence = res.confidence;
      if (res.summary && res.summary !== "Not Found") f.summary = res.summary;
      f.sourceFileName = name;
      f.fieldSources = JSON.stringify(res.fieldPages);
      if (res.boqSummary && res.boqSummary !== "Not Found") f.notes = `BOQ summary from document: ${res.boqSummary}`;
      setPages(res.fieldPages);
      setConfidence(res.confidence);
      setNote(res.note);
      const boqDrafts: { description: string; qty: number; unit: string; specs: string }[] = res.boqItems ?? [];
      setBoq(boqDrafts.filter((x) => x.description.trim() !== "").map((x) => ({ description: x.description, qty: Number(x.qty) || 0, unit: x.unit || "Nos", specs: x.specs || "" })));
      setForm(f);
    } catch (e) {
      setErr(e instanceof Error ? e.message : "AI extraction failed. You can still fill the form manually below.");
      const f = emptyTenderForm(); f.status = "Under Review"; f.sourceFileName = name; setForm(f); setBoq([]);
    } finally {
      setExtracting(false);
    }
  }

  async function onFile(file: File) {
    setFileName(file.name);
    sourceFileRef.current = file;
    setExtracting(true); setErr(""); setNote("");
    let text = "";
    try {
      text = await extractFileText(file);
    } catch {
      text = "";
    }
    if (text) { await runExtraction(text, file.name); return; }
    setExtracting(false);
    setNote(`"${file.name}" could not be read as text in the browser (scanned PDF, Excel, Word or ZIP package). No data was invented. Paste the document text below and run AI extraction, or fill the review form manually. The original file is saved with the tender when you save, so it stays downloadable later.`);
    const f = emptyTenderForm(); f.status = "Under Review"; f.sourceFileName = file.name; setForm(f); setBoq([]);
  }

  return (
    <div className="space-y-4">
      <Card>
        <SectionTitle>Upload Tender PDF — Details Autofill Automatically</SectionTitle>
        <p className="mb-3 text-sm text-[var(--dim)]">Upload the tender document downloaded from GeM. The AI fills in all the details below — anything not in the document shows as <strong>Not Found</strong>, never invented. Check the autofilled fields, save, and the tender opens with its automatic verdict: eligibility, your business-rules check, priority score and profit status, all on one page.</p>
        <div
          className={`rounded-[var(--radius)] border-2 border-dashed px-6 py-8 text-center transition ${dragOver ? "border-[var(--accent)] bg-[var(--accent-soft)]" : "border-[var(--border-strong)] bg-[var(--surface2)] hover:border-[var(--accent)]/60"}`}
          onDragOver={(e) => { e.preventDefault(); setDragOver(true); }}
          onDragLeave={() => setDragOver(false)}
          onDrop={(e) => { e.preventDefault(); setDragOver(false); const f = e.dataTransfer.files[0]; if (f) void onFile(f); }}
        >
          <span className={`mx-auto mb-3 flex h-14 w-14 items-center justify-center rounded-2xl shadow-[var(--shadow-card)] transition ${dragOver ? "bg-[var(--accent)] text-white" : "bg-[var(--surface)] text-[var(--accent)]"}`}>
            <UploadCloud size={28} strokeWidth={1.9} />
          </span>
          <p className="font-display text-lg font-bold text-[var(--navy)]">{extracting ? "AI is reading the document…" : "Drop the tender document here"}</p>
          <p className="mx-auto mt-1 max-w-md text-sm text-[var(--dim)]">PDF, Excel, Word or ZIP downloaded from GeM — details, dates, EMD, eligibility and BOQ autofill for your review.</p>
          <input ref={fileRef} type="file" aria-label="Upload tender document" className="hidden" accept=".pdf,.xls,.xlsx,.doc,.docx,.zip,.txt,.csv"
            onChange={(e) => { const f = e.target.files?.[0]; if (f) void onFile(f); }} />
          <button type="button" className={`${btnPrimary} mt-4 px-5 py-2.5`} disabled={!canEdit || extracting} onClick={() => fileRef.current?.click()}>
            <UploadCloud size={17} />
            {extracting ? "AI is reading the document…" : "Choose Tender Document"}
          </button>
          {fileName && <p className="mt-3 text-xs font-medium text-[var(--dim)]">Selected: <span className="text-[var(--text)]">{fileName}</span></p>}
          {!canEdit && <p className="mt-2 text-xs font-medium text-[var(--warn)]">Your current role is read-only. Switch to a role with edit access (top bar) to upload.</p>}
        </div>
        <div className="mt-4 grid grid-cols-1 gap-3 lg:grid-cols-[1fr_auto]">
          <Field label="…or paste tender document text">
            <textarea aria-label="Paste tender document text" {...FIELDS.extractTender.text} className={inputCls} rows={4} value={pasteText} onChange={(e) => setPasteText(e.target.value)} placeholder="Paste the full text of the GeM bid document here, then run AI extraction." />
          </Field>
          <div className="flex items-end gap-2">
            <button type="button" className={btnPrimary} disabled={!canEdit || extracting || pasteText.trim().length < 40} onClick={() => void runExtraction(pasteText, fileName || "Pasted text")}>
              {extracting ? "Extracting…" : "Run AI Extraction"}
            </button>
            <button type="button" className={btnGhost} disabled={!canEdit} onClick={() => { setForm(emptyTenderForm()); setBoq([]); setNote("Manual entry: fill the tender details below. Fields you leave blank stay empty — nothing is auto-filled."); setConfidence(0); setPages({}); }}>
              Add Tender Manually
            </button>
          </div>
        </div>
        {note && <p className="mt-3 rounded-lg bg-[var(--accent-soft)] px-3 py-2 text-sm text-[var(--navy)]">{note}</p>}
        {err && <p className="mt-3 rounded-lg bg-[var(--bad-soft)] px-3 py-2 text-sm text-[var(--bad)]">{err}</p>}
        <p className="mt-3 text-xs text-[var(--dim)]">{asRows(data.tenders).length} tender(s) already in the database. Re-uploading an already-saved Bid Number opens the existing tender — it never creates a duplicate and never errors.</p>
      </Card>

      {form && (
        <Card>
          <SectionTitle right={confidence > 0 ? <Badge text={`AI confidence: ${Math.round(confidence)}%`} color={confidence >= 70 ? "var(--good)" : "var(--warn)"} /> : undefined}>
            Review Extracted Tender — Verify Before Saving
          </SectionTitle>
          <p className="mb-4 text-sm text-[var(--dim)]">Fields highlighted amber show <strong>Not Found</strong> — the document did not contain them. Correct or complete every field, then save. Saving keeps the source file name and per-field page references with the record.</p>
          {existingTender && (
            <div className="mb-4 rounded-lg border border-[var(--accent)]/30 bg-[var(--accent-soft)] px-4 py-3">
              <p className="text-sm font-semibold text-[var(--navy)]">This tender is already saved.</p>
              <p className="mt-1 text-sm text-[var(--text)]">Bid Number <strong>{s(existingTender.tenderNo)}</strong> already exists in the database ({s(existingTender.title)}). No duplicate will be created and this is not an error. Open the saved tender as it is, or update it with the details extracted from this upload.</p>
              <div className="mt-3 flex flex-wrap gap-2">
                <button type="button" className={btnPrimary} onClick={() => openTender(n(existingTender.id))}>Open Saved Tender</button>
                <button type="button" className={btnGhost} disabled={!canEdit || updateMut.isPending} onClick={() => updateMut.mutate(form)}>
                  {updateMut.isPending ? "Updating…" : "Update Saved Tender With These Details"}
                </button>
              </div>
            </div>
          )}
          {s(form.summary).trim() && (
            <div className="mb-4 rounded-lg border border-[var(--border)] bg-[var(--surface2)] px-4 py-3">
              <p className="mb-1 flex items-center gap-2 text-sm font-semibold text-[var(--navy)]"><FileText size={16} /> AI Summary of this PDF</p>
              <p className="mb-2 text-xs text-[var(--dim)]">Generated from the document itself — what is being bought, the money, the key dates and the main conditions, in one minute's reading. Edit it if needed: it saves with the tender, and a PDF of this summary can be downloaded from the tender page at any time.</p>
              <textarea aria-label="AI tender summary" className={inputCls} rows={8} value={s(form.summary)} disabled={!canEdit}
                onChange={(e) => setForm({ ...form, summary: e.target.value })} />
            </div>
          )}
          <TenderForm form={form} setForm={setForm} pages={pages} readOnly={!canEdit} />
          {boq.length > 0 && (
            <div className="mt-4">
              <h3 className="font-display mb-2 text-sm font-bold text-[var(--navy)]">BOQ Lines Found In The Document — saved with the tender</h3>
              <div className="overflow-x-auto">
                <table className="w-full min-w-[480px] text-sm">
                  <thead><tr className="border-b border-[var(--border)] text-left text-xs tracking-wide text-[var(--dim)] uppercase"><th className="py-2 pr-3">Item</th><th className="py-2 pr-3">Specification</th><th className="py-2 pr-3">Qty</th><th className="py-2">Unit</th></tr></thead>
                  <tbody>
                    {boq.map((x, i) => (
                      <tr key={`${x.description}-${i}`} className="border-b border-[var(--border)]">
                        <td className="py-2 pr-3 font-medium">{x.description}</td>
                        <td className="py-2 pr-3 text-[var(--dim)]">{x.specs || "—"}</td>
                        <td className="py-2 pr-3">{x.qty}</td>
                        <td className="py-2">{x.unit}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
          {err && <p className="mt-3 rounded-lg bg-[var(--bad-soft)] px-3 py-2 text-sm text-[var(--bad)]">{err}</p>}
          <div className="mt-5 flex flex-wrap gap-2">
            {existingTender ? (
              <>
                <button type="button" className={btnPrimary} disabled={!canEdit || updateMut.isPending} onClick={() => updateMut.mutate(form)}>
                  {updateMut.isPending ? "Updating…" : "Update Saved Tender"}
                </button>
                <button type="button" className={btnGhost} onClick={() => openTender(n(existingTender.id))}>Open Saved Tender</button>
              </>
            ) : (
              <button type="button" className={btnPrimary} disabled={!canEdit || createMut.isPending || !s(form.tenderNo).trim() || !s(form.title).trim()}
                onClick={() => createMut.mutate(form)}>
                {createMut.isPending ? "Saving…" : "REVIEW & SAVE TENDER"}
              </button>
            )}
            <button type="button" className={btnGhost} onClick={() => { setForm(null); setBoq([]); }}>Discard</button>
            {!existingTender && (!s(form.tenderNo).trim() || !s(form.title).trim()) && <span className="self-center text-xs text-[var(--warn)]">Tender ID / Bid Number and Title are required.</span>}
          </div>
        </Card>
      )}
      {!embedded && <p className="text-xs text-[var(--dim)]">After saving, the tender opens with everything together: autofilled details, eligibility, your business-rules verdict, priority score, BOQ, costing and bid — one page. There is no direct GeM API integration — documents are downloaded from GeM manually, exactly as described above.</p>}
    </div>
  );
}

export function TendersView({ data, canEdit, openTender }: { data: State; canEdit: boolean; openTender: (id: number) => void }) {
  const tenders = asRows(data.tenders);
  const invalidate = useInvalidate();
  const [q, setQ] = useState("");
  const [status, setStatus] = useState("");
  const [category, setCategory] = useState("");
  const [closing, setClosing] = useState("");
  const [view, setView] = useState<"list" | "grid" | "kanban">("list");
  // "Complete in all": every tender should carry its AI summary. This
  // generates the missing ones in one pass so no tender is left without.
  const missingSummary = tenders.filter((t) => !s(t.summary).trim());
  const [bulk, setBulk] = useState<{ running: boolean; done: number; total: number }>({ running: false, done: 0, total: 0 });
  const [bulkMsg, setBulkMsg] = useState("");
  async function generateAllMissing() {
    const list = missingSummary;
    if (list.length === 0) return;
    setBulk({ running: true, done: 0, total: list.length });
    setBulkMsg("");
    let failed = 0;
    for (const t of list) {
      try { await api.generateTenderSummary({ tenderId: n(t.id) }); } catch { failed++; }
      setBulk((prev) => ({ ...prev, done: prev.done + 1 }));
    }
    setBulk((prev) => ({ ...prev, running: false }));
    setBulkMsg(failed === 0
      ? `Summaries generated for all ${list.length} tender(s) — every tender is now complete.`
      : `${list.length - failed} of ${list.length} summaries generated. ${failed} could not be generated — open those tenders and use Generate Summary there to see the reason.`);
    invalidate();
  }
  const filtered = tenders.filter((t) => {
    if (q && !`${s(t.tenderNo)} ${s(t.title)} ${s(t.department)} ${s(t.buyer)}`.toLowerCase().includes(q.toLowerCase())) return false;
    if (status && s(t.status) !== status) return false;
    if (category && s(t.category) !== category) return false;
    if (closing === "week") { const d = daysUntil(s(t.deadline)); if (d === null || d < 0 || d > 7) return false; }
    if (closing === "month") { const d = daysUntil(s(t.deadline)); if (d === null || d < 0 || d > 30) return false; }
    if (closing === "overdue") { const d = daysUntil(s(t.deadline)); if (d === null || d >= 0) return false; }
    return true;
  });
  const groups: [string, string[]][] = [
    ["Pipeline", ["New", "AI Processing", "Under Review", "Eligibility Pending", "Costing in Progress", "Ready for Approval"]],
    ["Decision", ["Eligible", "Not Eligible", "Approved for Bidding", "On Hold"]],
    ["Bidding", ["Bid Submitted", "Technical Evaluation", "Financial Evaluation", "Negotiation"]],
    ["Outcome", ["Won", "Lost", "Cancelled", "Order Received", "Work in Progress", "Completed"]],
  ];
  return (
    <div className="space-y-4">
      <Card>
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-5">
          <Field label="Search (ID, title, department, buyer)">
            <input aria-label="Search tenders" className={inputCls} value={q} onChange={(e) => setQ(e.target.value)} placeholder="e.g. GEM/2026/B/…" />
          </Field>
          <Field label="Status">
            <select aria-label="Filter by status" className={inputCls} value={status} onChange={(e) => setStatus(e.target.value)}>
              <option value="">All statuses</option>{STATUSES.map((st) => <option key={st} value={st}>{st}</option>)}
            </select>
          </Field>
          <Field label="Category">
            <select aria-label="Filter by category" className={inputCls} value={category} onChange={(e) => setCategory(e.target.value)}>
              <option value="">All categories</option>{CATEGORIES.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
          </Field>
          <Field label="Closing">
            <select aria-label="Filter by closing date" className={inputCls} value={closing} onChange={(e) => setClosing(e.target.value)}>
              <option value="">Any date</option><option value="week">Closing this week</option><option value="month">Closing this month</option><option value="overdue">Overdue</option>
            </select>
          </Field>
          <Field label="View">
            <div className="flex gap-1">
              {(["list", "grid", "kanban"] as const).map((v) => (
                <button key={v} type="button" aria-label={`${v} view`} className={view === v ? btnPrimary : btnGhost} onClick={() => setView(v)}>{v[0]?.toUpperCase()}{v.slice(1)}</button>
              ))}
            </div>
          </Field>
        </div>
        <p className="mt-2 text-xs text-[var(--dim)]">{filtered.length} of {tenders.length} tender(s). Sorted/filtered live from the tender database.</p>
        {canEdit && missingSummary.length > 0 && (
          <div className="mt-3 flex flex-wrap items-center gap-2 rounded-lg bg-[var(--accent-soft)] px-3 py-2.5">
            <FileText size={16} className="shrink-0 text-[var(--accent)]" />
            <p className="text-sm text-[var(--navy)]"><strong>{missingSummary.length}</strong> tender(s) have no summary yet — every tender should have one, with its Summary PDF downloadable at any time.</p>
            <button type="button" className={btnPrimary} disabled={bulk.running} onClick={() => void generateAllMissing()}>
              {bulk.running ? `Generating… ${bulk.done}/${bulk.total}` : "Generate Summaries for All"}
            </button>
          </div>
        )}
        {bulkMsg && !bulk.running && <p className="mt-2 text-sm font-medium text-[var(--navy)]">{bulkMsg}</p>}
      </Card>

      {filtered.length === 0 ? <Empty text="No tenders match. Upload a tender document or adjust the filters." /> : view === "list" ? (
        <Card className="overflow-x-auto p-0">
          <table className="w-full min-w-[900px] text-sm">
            <thead><tr className="border-b border-[var(--border)] bg-[var(--surface2)] text-left text-xs tracking-wide text-[var(--dim)] uppercase">
              <th className="px-4 py-3">Bid Number</th><th className="px-4 py-3">Title / Department</th><th className="px-4 py-3">Value</th><th className="px-4 py-3">EMD</th><th className="px-4 py-3">Deadline</th><th className="px-4 py-3">Status</th><th className="px-4 py-3">Summary &amp; PDF</th>
            </tr></thead>
            <tbody>
              {filtered.map((t) => (
                <tr key={n(t.id)} className="cursor-pointer border-b border-[var(--border)] hover:bg-[var(--surface2)]" onClick={() => openTender(n(t.id))}>
                  <td className="px-4 py-3 font-semibold text-[var(--accent)]">{s(t.tenderNo)}</td>
                  <td className="px-4 py-3"><span className="block font-medium text-[var(--text)]">{s(t.title)}</span><span className="text-xs text-[var(--dim)]">{s(t.department)}</span></td>
                  <td className="px-4 py-3">{n(t.estValue) > 0 ? inr(n(t.estValue)) : "Not stated"}</td>
                  <td className="px-4 py-3">{inr(n(t.emdAmount))}</td>
                  <td className="px-4 py-3">{fmtDate(s(t.deadline))}</td>
                  <td className="px-4 py-3"><Badge text={s(t.status)} color={statusColor(s(t.status))} /></td>
                  <td className="px-4 py-3"><TenderSummaryActions tender={t} canEdit={canEdit} /></td>
                </tr>
              ))}
            </tbody>
          </table>
        </Card>
      ) : view === "grid" ? (
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 xl:grid-cols-3">
          {filtered.map((t) => (
            <div key={n(t.id)} className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface)] p-4 shadow-[var(--shadow-card)] transition hover:border-[var(--border-strong)] hover:shadow-[var(--shadow-pop)]">
              <button type="button" className="block w-full text-left" onClick={() => openTender(n(t.id))}>
                <span className="flex items-start justify-between gap-2"><span className="font-display font-bold text-[var(--navy)]">{n(t.estValue) > 0 ? inr(n(t.estValue)) : "Not stated"}</span><Badge text={s(t.status)} color={statusColor(s(t.status))} /></span>
                <span className="mt-1 block font-medium text-[var(--text)]">{s(t.title)}</span>
                <span className="mt-1 block text-xs text-[var(--dim)]">{s(t.tenderNo)} · {s(t.department)}<br />Deadline {fmtDate(s(t.deadline))} · EMD {inr(n(t.emdAmount))}</span>
              </button>
              <div className="mt-3 border-t border-[var(--border)] pt-3">
                <TenderSummaryActions tender={t} canEdit={canEdit} />
              </div>
            </div>
          ))}
        </div>
      ) : (
        <div className="grid grid-cols-1 gap-3 md:grid-cols-2 xl:grid-cols-4">
          {groups.map(([gname, sts]) => (
            <div key={gname} className="rounded-[var(--radius)] border border-[var(--border)] bg-[var(--surface2)] p-3">
              <h3 className="font-display mb-2 text-sm font-bold text-[var(--navy)]">{gname} <span className="text-[var(--dim)]">({filtered.filter((t) => sts.includes(s(t.status))).length})</span></h3>
              <div className="space-y-2">
                {filtered.filter((t) => sts.includes(s(t.status))).map((t) => (
                  <div key={n(t.id)} className="rounded-lg border border-[var(--border)] bg-[var(--surface)] p-3">
                    <button type="button" className="block w-full text-left" onClick={() => openTender(n(t.id))}>
                      <span className="block text-sm font-semibold text-[var(--text)]">{s(t.title).slice(0, 60)}</span>
                      <span className="mt-1 block text-xs text-[var(--dim)]">{s(t.tenderNo)} · {n(t.estValue) > 0 ? inr(n(t.estValue)) : "Value not stated"} · {fmtDate(s(t.deadline))}</span>
                      <span className="mt-1 block"><Badge text={s(t.status)} color={statusColor(s(t.status))} /></span>
                    </button>
                    <div className="mt-2 border-t border-[var(--border)] pt-2">
                      <TenderSummaryActions tender={t} canEdit={canEdit} />
                    </div>
                  </div>
                ))}
                {filtered.filter((t) => sts.includes(s(t.status))).length === 0 && <p className="text-xs text-[var(--dim)]">No tenders in this stage.</p>}
              </div>
            </div>
          ))}
        </div>
      )}
      {!canEdit && <p className="text-xs text-[var(--dim)]">Read-only role: you can browse all tenders but cannot change them.</p>}
    </div>
  );
}

/* Documents checklist for one tender, derived only from what the tender
   document itself requires (documents-required list, OEM / certification /
   turnover clauses) and matched against the Document Repository. A required
   document is "In repository" only when a stored document actually matches
   it — otherwise it is honestly shown as Missing. */
export interface DocCheck { label: string; source: string; found: Row | null }
export function docChecklist(tender: Row, documents: Row[]): DocCheck[] {
  const out: DocCheck[] = [];
  const seen = new Set<string>();
  const hay = (d: Row) => `${s(d.name)} ${s(d.docType)}`.toLowerCase();
  const find = (keys: string[]) => documents.find((d) => (!d.tenderId || n(d.tenderId) === n(tender.id)) && keys.some((k) => hay(d).includes(k))) ?? null;
  const add = (label: string, source: string, keys: string[]) => {
    const key = label.toLowerCase();
    if (!label.trim() || seen.has(key)) return;
    seen.add(key);
    out.push({ label, source, found: find(keys) });
  };
  // The verbatim "Documents required from seller" list extracted from the bid
  // document (stored in submissionInstructions by the AI extraction).
  const listText = s(tender.submissionInstructions);
  if (listText.includes(",")) {
    for (const part of listText.split(",").map((x) => x.trim()).filter((x) => x.length > 2 && x.length < 90)) {
      const keys = part.toLowerCase().replace(/[^a-z0-9 ]/g, " ").split(/\s+/).filter((w) => w.length > 3 && !["from", "seller", "required", "document", "documents", "requested"].includes(w));
      add(part, "Documents required from seller (bid document)", keys.slice(0, 3));
    }
  }
  if (b(tender.oemRequired) || s(tender.manufacturerAuth)) add("OEM Authorization Certificate", s(tender.manufacturerAuth) || "OEM authorization required by the tender", ["oem", "authorization", "authorisation"]);
  if (s(tender.certificationsRequired)) {
    const certText = s(tender.certificationsRequired);
    if (certText.length <= 160) for (const part of certText.split(/[;,]/).map((x) => x.trim()).filter((x) => x.length > 2)) add(part, "Required certifications (bid document)", [part.toLowerCase().slice(0, 12), "certificate", "iso"]);
    else add("Required certifications — see tender record", certText.slice(0, 120), ["certificate", "iso", "bis"]);
  }
  if (s(tender.similarWork)) add("Experience / Past Performance proof", s(tender.similarWork).slice(0, 140), ["experience", "past performance", "work order", "completion"]);
  if (s(tender.workOrdersReq)) add("Previous Work Orders", s(tender.workOrdersReq).slice(0, 140), ["work order"]);
  if (s(tender.completionCertReq)) add("Completion Certificates", s(tender.completionCertReq).slice(0, 140), ["completion"]);
  if (s(tender.finQualification) || n(tender.minTurnover) > 0) add("Bidder Turnover Certificate (CA)", s(tender.finQualification).slice(0, 140) || `Minimum turnover ${inr(n(tender.minTurnover))}`, ["turnover"]);
  if (b(tender.gstRequired)) add("GST Certificate", "GST registration required by the tender", ["gst"]);
  if (b(tender.panRequired)) add("Company PAN", "PAN required by the tender", ["pan"]);
  return out;
}

/* Summary actions for ONE tender, reused everywhere a tender appears —
   Home list, All Tenders (list / grid / kanban) and the tender page — so
   every tender in the system has the complete treatment: an AI summary
   (generate when missing) and a Summary PDF that can be downloaded at any
   time, not just from the tender's own page. Clicks never trigger the
   surrounding row/card navigation. */
export function TenderSummaryActions({ tender, canEdit, compact = false }: { tender: Row; canEdit: boolean; compact?: boolean }) {
  const invalidate = useInvalidate();
  const [downloading, setDownloading] = useState(false);
  const [err, setErr] = useState("");
  const hasSummary = s(tender.summary).trim().length > 0;
  const genMut = useMutation({
    mutationFn: async () => api.generateTenderSummary({ tenderId: n(tender.id) }),
    onSuccess: () => { invalidate(); setErr(""); },
    onError: (e) => setErr(errText(e, "The summary could not be generated. Please try again.")),
  });
  async function downloadPdf() {
    setErr(""); setDownloading(true);
    try {
      const res = await api.getTenderSummaryPdf({ tenderId: n(tender.id) });
      window.open(res.url, "_blank");
    } catch (e) {
      setErr(e instanceof Error ? e.message : "The summary PDF could not be created. Please try again.");
    } finally { setDownloading(false); }
  }
  if (compact) {
    return (
      <span className="inline-flex shrink-0 items-center gap-1" onClick={(e) => e.stopPropagation()}>
        {!hasSummary && canEdit && (
          <button type="button" className="inline-flex h-9 w-9 items-center justify-center rounded-lg border border-[var(--border)] bg-[var(--surface)] text-[var(--accent)] transition hover:border-[var(--border-strong)] hover:bg-[var(--surface2)] disabled:opacity-50" disabled={genMut.isPending}
            aria-label={`Generate summary for tender ${s(tender.tenderNo)}`} title="Generate AI summary for this tender" onClick={() => genMut.mutate()}>
            <FileText size={16} />
          </button>
        )}
        <button type="button" className="inline-flex h-9 w-9 items-center justify-center rounded-lg border border-[var(--border)] bg-[var(--surface)] text-[var(--navy)] transition hover:border-[var(--border-strong)] hover:bg-[var(--surface2)] disabled:opacity-50" disabled={downloading}
          aria-label={`Download summary PDF for tender ${s(tender.tenderNo)}`} title={hasSummary ? "Download this tender's summary PDF" : "Download summary PDF (key facts; generate the summary for the full version)"} onClick={() => void downloadPdf()}>
          <Download size={16} />
        </button>
        {err && <span className="max-w-40 text-[11px] leading-4 text-[var(--bad)]">{err}</span>}
      </span>
    );
  }
  return (
    <span className="inline-flex flex-col gap-1" onClick={(e) => e.stopPropagation()}>
      <span className="inline-flex flex-wrap items-center gap-1.5">
        {hasSummary
          ? <Badge text="Summary ready" color="var(--good)" />
          : canEdit && (
            <button type="button" className={btnGhost} disabled={genMut.isPending} onClick={() => genMut.mutate()}>
              <FileText size={14} /> {genMut.isPending ? "Generating…" : "Generate Summary"}
            </button>
          )}
        <button type="button" className={btnGhost} disabled={downloading} aria-label={`Download summary PDF for tender ${s(tender.tenderNo)}`} onClick={() => void downloadPdf()}>
          <Download size={14} /> {downloading ? "Preparing…" : "Summary PDF"}
        </button>
      </span>
      {err && <span className="text-xs text-[var(--bad)]">{err}</span>}
    </span>
  );
}

export function TenderSummaryCard({ tender, canEdit }: { tender: Row; canEdit: boolean }) {
  const invalidate = useInvalidate();
  const [err, setErr] = useState("");
  const [downloading, setDownloading] = useState(false);
  const genMut = useMutation({
    mutationFn: async () => api.generateTenderSummary({ tenderId: n(tender.id) }),
    onSuccess: () => { invalidate(); setErr(""); },
    onError: (e) => setErr(errText(e, "The summary could not be generated. Please try again.")),
  });
  async function downloadPdf() {
    setErr(""); setDownloading(true);
    try {
      const res = await api.getTenderSummaryPdf({ tenderId: n(tender.id) });
      window.open(res.url, "_blank");
    } catch (e) {
      setErr(e instanceof Error ? e.message : "The summary PDF could not be created. Please try again.");
    } finally { setDownloading(false); }
  }
  const summary = s(tender.summary).trim();
  return (
    <Card>
      <SectionTitle right={
        <span className="flex flex-wrap gap-2">
          {canEdit && (
            <button type="button" className={btnGhost} disabled={genMut.isPending} onClick={() => genMut.mutate()}>
              {genMut.isPending ? "Generating…" : summary ? "Regenerate Summary" : "Generate Summary"}
            </button>
          )}
          <button type="button" className={btnPrimary} disabled={downloading} onClick={() => void downloadPdf()}>
            <Download size={16} /> {downloading ? "Preparing PDF…" : "Download Summary PDF"}
          </button>
        </span>
      }>
        <span className="inline-flex items-center gap-2"><FileText size={17} /> Tender Summary — From The PDF</span>
      </SectionTitle>
      {summary ? (
        <div className="space-y-3">
          {summary.split(/\n\s*\n/).filter((p) => p.trim()).map((p, i) => <p key={i} className="text-sm leading-6 text-[var(--text)]">{p.trim()}</p>)}
        </div>
      ) : (
        <p className="text-sm text-[var(--dim)]">No summary saved for this tender yet.{canEdit ? " Use Generate Summary — the AI writes a one-minute summary from this tender's saved record (everything extracted from its PDF)." : ""} The Download Summary PDF button works either way: it builds a PDF of this tender's key facts{summary ? " and summary" : ""} that you can save or share at any time.</p>
      )}
      {err && <p className="mt-3 rounded-lg bg-[var(--bad-soft)] px-3 py-2 text-sm text-[var(--bad)]">{err}</p>}
    </Card>
  );
}

export function TenderDetail({ data, id, canEdit, back, goModule }: { data: State; id: number; canEdit: boolean; back: () => void; goModule: (v: string, tenderId: number) => void }) {
  const invalidate = useInvalidate();
  const tender = asRows(data.tenders).find((t) => n(t.id) === id);
  const [form, setForm] = useState<TenderFormState | null>(null);
  const [err, setErr] = useState("");
  const [saved, setSaved] = useState(false);
  const [openNote] = useState(() => takeOpenNote());
  const updateMut = useMutation({
    mutationFn: async (f: TenderFormState) => api.updateTender({ id, ...(formToPayload(f) as object) } as never),
    onSuccess: () => { invalidate(); setSaved(true); setTimeout(() => setSaved(false), 2500); },
    onError: (e) => setErr(errText(e, "The changes could not be saved and the server returned no specific reason. Please try again.")),
  });
  const deleteMut = useMutation({
    mutationFn: async () => api.deleteTender({ id }),
    onSuccess: () => { invalidate(); back(); },
    onError: (e) => setErr(e instanceof Error ? e.message : "Delete failed."),
  });
  const [confirmDelete, setConfirmDelete] = useState(false);
  const [docErr, setDocErr] = useState("");
  if (!tender) return <Empty text="This tender no longer exists." />;
  const f = form ?? tenderToForm(tender);
  const setF = (nf: TenderFormState) => { setForm(nf); };
  const profile = (data.profile as unknown as Row | null) ?? null;
  const elig = eligibilityChecks(tender, profile);
  const costing = asRows(data.costings).find((c) => n(c.tenderId) === id);
  const calc = costing ? costingCalc(costing) : null;
  const bid = asRows(data.bids).find((x) => n(x.tenderId) === id);
  const order = asRows(data.orders).find((o) => n(o.tenderId) === id);
  const decision = evaluateDecision(tender, data, { advancePct: 50, collectionDays: 45 });
  let pages: Record<string, string> = {};
  try { pages = JSON.parse(s(tender.fieldSources) || "{}") as Record<string, string>; } catch { pages = {}; }
  const kv: [string, string][] = [
    ["Department", s(tender.department)], ["Buyer", s(tender.buyer)], ["Category", s(tender.category)],
    ["Estimated Value", n(tender.estValue) > 0 ? inr(n(tender.estValue)) : "Not stated in document"], ["EMD", n(tender.emdAmount) > 0 ? inr(n(tender.emdAmount)) : "—"], ["Deadline", fmtDate(s(tender.deadline))],
    ["Published", fmtDate(s(tender.publishedDate))], ["Pre-Bid Meeting", fmtDate(s(tender.preBidDate))],
    ["Technical Opening", fmtDate(s(tender.techOpening))], ["Financial Opening", fmtDate(s(tender.finOpening))],
    ["Quantity", s(tender.quantity)], ["Delivery Location", s(tender.deliveryLocation) || s(tender.location)],
    ["ePBG / Performance Security", s(tender.pbgTerms) || (n(tender.pbgAmount) > 0 ? inr(n(tender.pbgAmount)) : "")],
    ["Payment Terms", s(tender.paymentTerms)], ["Warranty", s(tender.warrantyPeriod)],
  ];
  const tenderBoq = asRows(data.boqItems).filter((i) => n(i.tenderId) === id);
  const checklist = docChecklist(tender, asRows(data.documents));
  // The original uploaded tender document, preserved with the tender at
  // upload time so the PDF itself stays downloadable later.
  const origDoc = asRows(data.documents).find((d) => n(d.tenderId) === id && s(d.blobKey) !== "" && (s(d.docType) === "Tender Document" || s(d.fileName) === s(tender.sourceFileName)));
  async function openOriginal() {
    if (!origDoc) return;
    setDocErr("");
    try {
      const res = await api.getDocumentUrl({ id: n(origDoc.id) });
      window.open(res.url, "_blank");
    } catch (e) { setDocErr(e instanceof Error ? e.message : "The original document could not be opened."); }
  }
  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center gap-2">
        <button type="button" className={btnGhost} onClick={back}><ArrowLeft size={16} /> All Tenders</button>
        <Badge text={s(tender.status)} color={statusColor(s(tender.status))} />
        {n(tender.extractionConfidence) > 0 && <Badge text={`AI extraction ${Math.round(n(tender.extractionConfidence))}% · ${s(tender.sourceFileName)}`} />}
      </div>
      {openNote && <p className="rounded-lg border border-[var(--accent)]/30 bg-[var(--accent-soft)] px-4 py-3 text-sm font-medium text-[var(--navy)]">{openNote}</p>}
      <Card>
        <h2 className="font-display text-xl font-bold text-[var(--navy)]">{s(tender.title)}</h2>
        <p className="text-sm text-[var(--dim)]">{s(tender.tenderNo)}{s(tender.refNo) ? ` · Ref: ${s(tender.refNo)}` : ""}</p>
        <div className="mt-3 grid grid-cols-2 gap-3 sm:grid-cols-3 lg:grid-cols-5">
          {kv.map(([k, v]) => <div key={k}><p className="text-[11px] font-semibold tracking-wide text-[var(--dim)] uppercase">{k}</p><p className="text-sm font-medium text-[var(--text)]">{v || "—"}</p></div>)}
        </div>
        <div className="mt-4 flex flex-wrap gap-2">
          <button type="button" className={btnGhost} onClick={() => goModule("eligibility", id)}>Eligibility: {elig.verdict} ({elig.pct}%)</button>
          <button type="button" className={btnGhost} onClick={() => goModule("boq", id)}>BOQ ({asRows(data.boqItems).filter((i) => n(i.tenderId) === id).length} items)</button>
          <button type="button" className={btnGhost} onClick={() => goModule("costing", id)}>Costing{calc ? `: net profit ${inr(calc.netProfit)} (${calc.margin.toFixed(1)}%)` : " — not done"}</button>
          <button type="button" className={btnGhost} onClick={() => goModule("bids", id)}>Bid{bid ? `: ${s(bid.approvalStage)} · ${s(bid.result)}` : " — none"}</button>
          <button type="button" className={btnGhost} onClick={() => goModule("documents", id)}>Documents</button>
          {origDoc && <button type="button" className={btnGhost} onClick={() => void openOriginal()}><Download size={15} /> Original Tender PDF</button>}
          <button type="button" className={btnGhost} onClick={() => goModule("decision", id)}>Decision Report</button>
          {order && <button type="button" className={btnGhost} onClick={() => goModule("orders", id)}>Order: {inr(n(order.awardValue))}</button>}
        </div>
        {docErr && <p className="mt-2 text-sm text-[var(--bad)]">{docErr}</p>}
      </Card>
      <TenderSummaryCard tender={tender} canEdit={canEdit} />
      <Card>
        <SectionTitle right={<span className="text-sm"><strong className="font-display text-lg text-[var(--navy)]">{decision.score}</strong><span className="text-[var(--dim)]"> / 100 priority</span></span>}>
          Automatic Decision — Your Rules & Criteria
        </SectionTitle>
        <div className="mb-3 flex flex-wrap items-center gap-2">
          <Badge text={decision.recommendation} color={decisionColor(decision.recommendation)} />
          <Badge text={`Eligibility: ${elig.verdict} (${elig.pct}%)`} color={elig.verdict === "Eligible" ? "var(--good)" : elig.verdict === "Not Eligible" ? "var(--bad)" : "var(--warn)"} />
          {decision.profitCompare
            ? <Badge text={`Expected profit ${inr(decision.profitCompare.netProfit)} · margin ${decision.profitCompare.margin.toFixed(1)}%`} color={decision.profitCompare.margin >= n((data.rules as unknown as Row | null)?.minProfitMargin) ? "var(--good)" : "var(--bad)"} />
            : <Badge text="Profit: add costing to complete the check" color="var(--warn)" />}
        </div>
        {decision.belowMinValue && (
          <p className="mb-3 rounded-lg bg-[var(--bad-soft)] px-3 py-2 text-sm font-semibold text-[var(--bad)]">BELOW SAC MINIMUM TENDER VALUE — This tender does not meet SAC India's minimum tender value criteria. It is marked Not Recommended; a Super Admin can override with a recorded reason in the full Decision Report.</p>
        )}
        {decision.capacity.gap > 0 && decision.capacity.available > 0 && (
          <p className="mb-3 rounded-lg bg-[var(--bad-soft)] px-3 py-2 text-sm text-[var(--bad)]">Working capital warning: peak cash requirement {inr(decision.capacity.peak)} exceeds available working capital {inr(decision.capacity.available)} — funding gap {inr(decision.capacity.gap)}.</p>
        )}
        {decision.capacity.available === 0 && decision.profitCompare && (
          <p className="mb-3 rounded-lg bg-[var(--warn-soft)] px-3 py-2 text-sm text-[var(--warn)]">Working capital is not configured in Settings, so the funding check cannot complete — peak cash need for this tender is estimated at {inr(decision.capacity.peak)}.</p>
        )}
        <ul className="mb-3 list-disc space-y-1 pl-5 text-sm text-[var(--text)]">
          {decision.reasons.map((r) => <li key={r}>{r}</li>)}
        </ul>
        <div className="mb-3 flex flex-wrap gap-1.5">
          {decision.results.filter((r) => r.status !== "Inactive").map((r) => {
            const c = r.status === "Pass" ? "var(--good)" : r.status === "Fail" ? "var(--bad)" : r.status === "Warning" ? "var(--warn)" : "var(--dim)";
            const ChipIcon = r.status === "Pass" ? Check : r.status === "Fail" ? X : r.status === "Warning" ? AlertTriangle : Minus;
            return (
              <span key={r.key} title={r.detail} className="inline-flex items-center gap-1 rounded-full border px-2 py-0.5 text-[11px] font-semibold"
                style={{ color: c, borderColor: `color-mix(in srgb, ${c} 40%, white)`, background: `color-mix(in srgb, ${c} 8%, white)` }}>
                <ChipIcon size={12} strokeWidth={2.6} />
                {r.label}
              </span>
            );
          })}
        </div>
        {decision.profitCompare ? (
          <p className="mb-3 text-sm text-[var(--dim)]">
            Revenue (excl. GST) <strong className="text-[var(--text)]">{inr(decision.profitCompare.revenue)}</strong> · Estimated cost <strong className="text-[var(--text)]">{inr(decision.profitCompare.direct + decision.profitCompare.indirect)}</strong> · Break-even bid <strong className="text-[var(--text)]">{inr(decision.profitCompare.breakEven)}</strong> · vs target profit <strong className="text-[var(--text)]">{decision.profitCompare.diffFromTarget >= 0 ? "+" : ""}{inr(decision.profitCompare.diffFromTarget)}</strong>
          </p>
        ) : (
          <p className="mb-3 text-sm text-[var(--dim)]">Profit, margin and working-capital checks complete automatically once costing is saved for this tender.</p>
        )}
        <div className="flex flex-wrap gap-2">
          <button type="button" className={btnPrimary} onClick={() => goModule("decision", id)}>Full Decision Report & Approval</button>
          {!decision.profitCompare && <button type="button" className={btnGhost} onClick={() => goModule("costing", id)}>Add Costing</button>}
        </div>
      </Card>
      <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
        <Card>
          <SectionTitle right={<button type="button" className={btnGhost} onClick={() => goModule("boq", id)}>Open BOQ & Costing</button>}>BOQ Lines From The Document</SectionTitle>
          {tenderBoq.length === 0 ? (
            <Empty text="No BOQ lines saved for this tender yet. Re-upload the document and choose 'Update Saved Tender With These Details', or add lines in the BOQ module — quantities are never invented." />
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full min-w-[420px] text-sm">
                <thead><tr className="border-b border-[var(--border)] text-left text-xs tracking-wide text-[var(--dim)] uppercase"><th className="py-2 pr-3">Item</th><th className="py-2 pr-3">Qty</th><th className="py-2 pr-3">Unit</th><th className="py-2">Landed Cost</th></tr></thead>
                <tbody>
                  {tenderBoq.map((i) => (
                    <tr key={n(i.id)} className="border-b border-[var(--border)]">
                      <td className="py-2 pr-3 font-medium">{s(i.description) || s(i.productName)}{s(i.specs) ? <span className="block text-xs font-normal text-[var(--dim)]">{s(i.specs)}</span> : null}</td>
                      <td className="py-2 pr-3">{n(i.qty)}</td>
                      <td className="py-2 pr-3">{s(i.unit)}</td>
                      <td className="py-2">{boqLandedUnit(i) > 0 ? inr(boqLandedUnit(i) * n(i.qty)) : <span className="text-[var(--dim)]">costing pending</span>}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </Card>
        <Card>
          <SectionTitle right={<button type="button" className={btnGhost} onClick={() => goModule("documents", id)}>Document Repository</button>}>Documents Required — Checklist</SectionTitle>
          {checklist.length === 0 ? (
            <Empty text="This tender record states no specific document requirements. Run AI extraction on the bid document or check its 'Documents required from seller' list." />
          ) : (
            <ul className="divide-y divide-[var(--border)]">
              {checklist.map((c) => (
                <li key={c.label} className="flex items-start justify-between gap-3 py-2">
                  <span className="min-w-0">
                    <span className="block text-sm font-medium text-[var(--text)]">{c.label}</span>
                    <span className="block truncate text-xs text-[var(--dim)]" title={c.source}>{c.source}</span>
                  </span>
                  {c.found
                    ? <Badge text={b(c.found.verified) ? "In repository · Verified" : "In repository"} color={b(c.found.verified) ? "var(--good)" : "var(--accent)"} />
                    : <Badge text="Missing" color="var(--bad)" />}
                </li>
              ))}
            </ul>
          )}
          <p className="mt-2 text-xs text-[var(--dim)]">Status is matched against the Document Repository — upload a missing document there and it will show here automatically.</p>
        </Card>
      </div>
      <Card>
        <SectionTitle right={saved ? <Badge text="Saved" color="var(--good)" /> : undefined}>Full Tender Record {canEdit ? "(editable)" : "(read-only role)"}</SectionTitle>
        <TenderForm form={f} setForm={setF} pages={pages} readOnly={!canEdit} />
        {err && <p className="mt-3 rounded-lg bg-[var(--bad-soft)] px-3 py-2 text-sm text-[var(--bad)]">{err}</p>}
        {canEdit && (
          <div className="mt-5 flex flex-wrap gap-2">
            <button type="button" className={btnPrimary} disabled={updateMut.isPending} onClick={() => updateMut.mutate(f)}>{updateMut.isPending ? "Saving…" : "Save Changes"}</button>
            {!confirmDelete ? (
              <button type="button" className={btnDanger} onClick={() => setConfirmDelete(true)}>Delete Tender</button>
            ) : (
              <>
                <span className="self-center text-sm text-[var(--bad)]">Delete this tender and all linked BOQ, costing, bid and order records?</span>
                <button type="button" className={btnDanger} disabled={deleteMut.isPending} onClick={() => deleteMut.mutate()}>Yes, delete</button>
                <button type="button" className={btnGhost} onClick={() => setConfirmDelete(false)}>Cancel</button>
              </>
            )}
          </div>
        )}
      </Card>
    </div>
  );
}

export function EligibilityView({ data, canEdit, initialTender }: { data: State; canEdit: boolean; initialTender: number }) {
  const tenders = asRows(data.tenders);
  // Open on a real tender straight away (the one the user came from, else
  // the first on record) so the tab shows its actual check immediately
  // instead of an empty picker that looks broken.
  const [tid, setTid] = useState(initialTender || n(tenders[0]?.id));
  const tender = tenders.find((t) => n(t.id) === tid);
  const profile = (data.profile as unknown as Row | null) ?? null;
  const invalidate = useInvalidate();
  const [msg, setMsg] = useState("");
  const statusMut = useMutation({
    mutationFn: async (status: string) => {
      if (!tender) throw new Error("No tender");
      const f = tenderToForm(tender);
      return api.updateTender({ id: n(tender.id), ...(formToPayload({ ...f, status }) as object) } as never);
    },
    onSuccess: () => { invalidate(); setMsg("Tender status updated from this eligibility result."); },
    onError: (e) => setMsg(e instanceof Error ? e.message : "Update failed."),
  });
  const docs = asRows(data.documents);
  return (
    <div className="space-y-4">
      <Card>
        <div className="max-w-xl"><TenderPicker tenders={tenders} value={tid} onChange={setTid} label="Select tender to check eligibility" /></div>
        {!tender && <p className="mt-3 text-sm text-[var(--dim)]">{tenders.length === 0 ? "Add a tender first — eligibility compares each tender's stated requirements against SAC India's saved company profile. Requirements that the tender does not state are never counted as satisfied." : "Select a tender above to run its eligibility check against SAC India's saved company profile."}</p>}
        {tender && (() => {
          const { checks, pct, verdict } = eligibilityChecks(tender, profile);
          const tenderDocs = docs.filter((d) => n(d.tenderId) === tid);
          const requiredTypes: string[] = [];
          if (b(tender.gstRequired)) requiredTypes.push("GST Certificate");
          if (b(tender.panRequired)) requiredTypes.push("Company PAN");
          if (s(tender.msmeRequired)) requiredTypes.push("MSME Certificate", "Udyam Registration");
          if (n(tender.minTurnover) > 0) requiredTypes.push("CA Turnover Certificate", "Audited Balance Sheet");
          if (b(tender.oemRequired)) requiredTypes.push("OEM Authorization Letter");
          if (s(tender.similarWork) || s(tender.completionCertReq)) requiredTypes.push("Work Order", "Completion Certificate");
          const missing = requiredTypes.filter((rt) => !tenderDocs.some((d) => s(d.docType) === rt) && !docs.some((d) => !d.tenderId && s(d.docType) === rt));
          return (
            <div className="mt-4 space-y-4">
              <div className="flex flex-wrap items-center gap-3">
                <Badge text={verdict} color={verdict === "Eligible" ? "var(--good)" : verdict === "Not Eligible" ? "var(--bad)" : "var(--warn)"} />
                <span className="font-display text-2xl font-bold text-[var(--navy)]">{pct}%</span>
                <span className="text-sm text-[var(--dim)]">of verifiable requirements passed (requirements marked "Verify" are excluded from the score until a human confirms them)</span>
              </div>
              <div className="h-3 w-full overflow-hidden rounded-full bg-[var(--surface2)]">
                <div className="h-full rounded-full" style={{ width: `${pct}%`, background: verdict === "Not Eligible" ? "var(--bad)" : "var(--accent)" }} />
              </div>
              {checks.length === 0 ? <Empty text="This tender record states no eligibility requirements. Nothing can be verified — treat as Needs Verification and review the tender document manually." /> : (
                <div className="overflow-x-auto">
                  <table className="w-full min-w-[640px] text-sm">
                    <thead><tr className="border-b border-[var(--border)] text-left text-xs tracking-wide text-[var(--dim)] uppercase"><th className="py-2 pr-3">Condition</th><th className="py-2 pr-3">Tender Requires</th><th className="py-2 pr-3">SAC India Profile</th><th className="py-2">Result</th></tr></thead>
                    <tbody>
                      {checks.map((c) => (
                        <tr key={c.label} className="border-b border-[var(--border)]">
                          <td className="py-2 pr-3 font-medium">{c.label}</td><td className="py-2 pr-3">{c.requirement}</td><td className="py-2 pr-3">{c.companyValue}</td>
                          <td className="py-2"><Badge text={c.verdict === "Pass" ? "Satisfied" : c.verdict === "Fail" ? "Not Satisfied" : "Needs Verification"} color={c.verdict === "Pass" ? "var(--good)" : c.verdict === "Fail" ? "var(--bad)" : "var(--warn)"} /></td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
              <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
                <div className="rounded-lg bg-[var(--surface2)] p-3">
                  <h3 className="font-display mb-1 text-sm font-bold text-[var(--navy)]">Eligibility Report — {s(tender.tenderNo)}</h3>
                  <p className="text-sm text-[var(--dim)]">
                    {checks.filter((c) => c.verdict === "Pass").length > 0 && <>Satisfied: {checks.filter((c) => c.verdict === "Pass").map((c) => c.label).join(", ")}. </>}
                    {checks.filter((c) => c.verdict === "Fail").length > 0 && <>Missing / not satisfied: {checks.filter((c) => c.verdict === "Fail").map((c) => c.label).join(", ")}. </>}
                    {checks.filter((c) => c.verdict === "Verify").length > 0 && <>Needs manual verification: {checks.filter((c) => c.verdict === "Verify").map((c) => c.label).join(", ")}. </>}
                    {checks.length === 0 && "No verifiable requirements are recorded for this tender."}
                  </p>
                </div>
                <div className="rounded-lg bg-[var(--surface2)] p-3">
                  <h3 className="font-display mb-1 text-sm font-bold text-[var(--navy)]">Document Checklist for this Tender</h3>
                  {requiredTypes.length === 0 ? <p className="text-sm text-[var(--dim)]">No document requirements derived from this tender's conditions.</p> : (
                    <ul className="text-sm">
                      {requiredTypes.map((rt) => (
                        <li key={rt} className="flex justify-between gap-2 py-0.5"><span>{rt}</span>{missing.includes(rt) ? <Badge text="Missing" color="var(--bad)" /> : <Badge text="On file" color="var(--good)" />}</li>
                      ))}
                    </ul>
                  )}
                </div>
              </div>
              {canEdit && (
                <div className="flex flex-wrap gap-2">
                  <button type="button" className={btnPrimary} disabled={statusMut.isPending} onClick={() => statusMut.mutate(verdict === "Eligible" ? "Eligible" : verdict === "Not Eligible" ? "Not Eligible" : "Eligibility Pending")}>
                    Apply Result to Tender Status
                  </button>
                  {msg && <span className="self-center text-sm text-[var(--dim)]">{msg}</span>}
                </div>
              )}
            </div>
          );
        })()}
      </Card>
    </div>
  );
}

export function DocumentsView({ data, canEdit, initialTender }: { data: State; canEdit: boolean; initialTender: number }) {
  const invalidate = useInvalidate();
  const docs = asRows(data.documents);
  const tenders = asRows(data.tenders);
  const [filter, setFilter] = useState<string>("all");
  const [form, setForm] = useState({ name: "", docType: "GST Certificate", tenderId: initialTender ? String(initialTender) : "", expiryDate: "", owner: "" });
  const [file, setFile] = useState<File | null>(null);
  const [err, setErr] = useState("");
  const today = new Date().toISOString().slice(0, 10);
  const saveMut = useMutation({
    mutationFn: async () => {
      let fileBase64: string | undefined; let mimeType = ""; let fileName = "";
      if (file) {
        const conv = await fileToBase64(file);
        fileBase64 = conv.dataBase64; mimeType = conv.mimeType; fileName = file.name;
      }
      return api.saveDocument({
        name: form.name, docType: form.docType, tenderId: form.tenderId ? Number(form.tenderId) : null,
        expiryDate: form.expiryDate, owner: form.owner, fileBase64, fileName, mimeType,
      });
    },
    onSuccess: () => { invalidate(); setForm({ name: "", docType: "GST Certificate", tenderId: "", expiryDate: "", owner: "" }); setFile(null); },
    onError: (e) => setErr(e instanceof Error ? e.message : "Save failed."),
  });
  const verifyMut = useMutation({
    mutationFn: async (d: Row) => api.saveDocument({ id: n(d.id), name: s(d.name), docType: s(d.docType), tenderId: d.tenderId ? n(d.tenderId) : null, expiryDate: s(d.expiryDate), owner: s(d.owner), verified: b(d.verified) ? 0 : 1 }),
    onSuccess: invalidate, onError: (e) => setErr(e instanceof Error ? e.message : "Update failed."),
  });
  const delMut = useMutation({ mutationFn: async (id: number) => api.deleteDocument({ id }), onSuccess: invalidate });
  const [previewErr, setPreviewErr] = useState("");
  async function preview(d: Row) {
    setPreviewErr("");
    try {
      const res = await api.getDocumentUrl({ id: n(d.id) });
      window.open(res.url, "_blank");
    } catch (e) { setPreviewErr(e instanceof Error ? e.message : "No stored file for this record."); }
  }
  const shown = docs.filter((d) => filter === "all" ? true : filter === "company" ? !d.tenderId : filter === "missing" ? !b(d.verified) : n(d.tenderId) === Number(filter));
  const expired = docs.filter((d) => s(d.expiryDate) && s(d.expiryDate) < today);
  return (
    <div className="space-y-4">
      {expired.length > 0 && <div className="rounded-[var(--radius)] border border-[var(--bad)]/25 bg-[var(--bad-soft)] px-4 py-3 text-sm text-[var(--bad)]"><strong>{expired.length} expired document(s):</strong> {expired.map((d) => s(d.name)).join(", ")}</div>}
      <Card>
        <SectionTitle>Add Document</SectionTitle>
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
          <Field label="Document Name *"><input aria-label="Document name" {...FIELDS.saveDocument.name} className={inputCls} value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} placeholder="e.g. GST Certificate 2026" /></Field>
          <Field label="Document Type">
            <select aria-label="Document type" className={inputCls} value={form.docType} onChange={(e) => setForm({ ...form, docType: e.target.value })}>{DOC_TYPES.map((t) => <option key={t} value={t}>{t}</option>)}</select>
          </Field>
          <Field label="Linked Tender (optional)">
            <select aria-label="Linked tender" className={inputCls} value={form.tenderId} onChange={(e) => setForm({ ...form, tenderId: e.target.value })}>
              <option value="">Company document (no tender)</option>
              {tenders.map((t) => <option key={n(t.id)} value={n(t.id)}>{s(t.tenderNo)} — {s(t.title)}</option>)}
            </select>
          </Field>
          <Field label="Expiry Date"><input aria-label="Expiry date" type="date" className={inputCls} value={form.expiryDate} onChange={(e) => setForm({ ...form, expiryDate: e.target.value })} /></Field>
          <Field label="Owner"><input aria-label="Document owner" {...FIELDS.saveDocument.owner} className={inputCls} value={form.owner} onChange={(e) => setForm({ ...form, owner: e.target.value })} /></Field>
          <Field label="File (PDF / image, max ~10 MB)">
            <input aria-label="Document file" type="file" className={inputCls} accept=".pdf,.png,.jpg,.jpeg,.doc,.docx,.xls,.xlsx" onChange={(e) => setFile(e.target.files?.[0] ?? null)} />
          </Field>
        </div>
        {err && <p className="mt-2 text-sm text-[var(--bad)]">{err}</p>}
        <button type="button" className={`${btnPrimary} mt-3`} disabled={!canEdit || !form.name.trim() || saveMut.isPending} onClick={() => saveMut.mutate()}>{saveMut.isPending ? "Saving…" : "Add Document"}</button>
      </Card>
      <Card>
        <SectionTitle right={
          <select aria-label="Filter documents" className={inputCls} value={filter} onChange={(e) => setFilter(e.target.value)}>
            <option value="all">All documents</option><option value="company">Company documents</option><option value="missing">Unverified only</option>
            {tenders.map((t) => <option key={n(t.id)} value={n(t.id)}>Tender: {s(t.tenderNo)}</option>)}
          </select>
        }>Document Repository ({shown.length})</SectionTitle>
        {previewErr && <p className="mb-2 text-sm text-[var(--warn)]">{previewErr}</p>}
        {shown.length === 0 ? <Empty text="No documents stored yet. Add SAC India's PAN, GST, MSME/Udyam, turnover certificates and OEM letters here so eligibility checks and tender checklists can use them." /> : (
          <div className="overflow-x-auto">
            <table className="w-full min-w-[720px] text-sm">
              <thead><tr className="border-b border-[var(--border)] text-left text-xs tracking-wide text-[var(--dim)] uppercase"><th className="py-2 pr-3">Document</th><th className="py-2 pr-3">Type</th><th className="py-2 pr-3">Scope</th><th className="py-2 pr-3">Expiry</th><th className="py-2 pr-3">Status</th><th className="py-2">Actions</th></tr></thead>
              <tbody>
                {shown.map((d) => {
                  const isExp = s(d.expiryDate) && s(d.expiryDate) < today;
                  const tender = tenders.find((t) => n(t.id) === n(d.tenderId));
                  return (
                    <tr key={n(d.id)} className="border-b border-[var(--border)]">
                      <td className="py-2 pr-3 font-medium">{s(d.name)}{s(d.fileName) ? <span className="block text-xs text-[var(--dim)]">{s(d.fileName)}</span> : null}</td>
                      <td className="py-2 pr-3">{s(d.docType)}</td>
                      <td className="py-2 pr-3">{tender ? s(tender.tenderNo) : "Company"}</td>
                      <td className="py-2 pr-3">{s(d.expiryDate) ? fmtDate(s(d.expiryDate)) : "—"}</td>
                      <td className="py-2 pr-3">{isExp ? <Badge text="Expired" color="var(--bad)" /> : b(d.verified) ? <Badge text="Verified" color="var(--good)" /> : <Badge text="Unverified" color="var(--warn)" />}</td>
                      <td className="py-2">
                        <span className="flex flex-wrap gap-1">
                          {s(d.blobKey) && <button type="button" className={btnGhost} onClick={() => void preview(d)}>Open / Download</button>}
                          {canEdit && <button type="button" className={btnGhost} onClick={() => verifyMut.mutate(d)}>{b(d.verified) ? "Unverify" : "Mark Verified"}</button>}
                          {canEdit && <button type="button" className={btnDanger} onClick={() => delMut.mutate(n(d.id))}>Delete</button>}
                        </span>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </Card>
    </div>
  );
}

const BOQ_COST_FIELDS: [string, string][] = [
  ["purchase", "Purchase Cost"], ["transport", "Transportation"], ["loading", "Loading / Unloading"], ["installation", "Installation"],
  ["labour", "Labour"], ["cabling", "Cabling / Accessories"], ["configuration", "Configuration"], ["testing", "Testing & Commissioning"],
  ["misc", "Miscellaneous"], ["warrantyProvision", "Warranty / AMC Provision"], ["otherCost", "Other Direct Costs"],
];
export function BoqView({ data, canEdit, initialTender }: { data: State; canEdit: boolean; initialTender: number }) {
  const invalidate = useInvalidate();
  const tenders = asRows(data.tenders);
  const [tid, setTid] = useState(initialTender || n(tenders[0]?.id));
  const items = asRows(data.boqItems).filter((i) => n(i.tenderId) === tid);
  const quotes = asRows(data.quotes);
  const blank = { itemNo: "", description: "", productName: "", specs: "", make: "", model: "", unit: "Nos", qty: 0, estRate: 0, purchase: 0, transport: 0, loading: 0, installation: 0, labour: 0, cabling: 0, configuration: 0, testing: 0, misc: 0, warrantyProvision: 0, otherCost: 0 };
  const [form, setForm] = useState<Record<string, string | number>>({ ...blank });
  const [editId, setEditId] = useState(0);
  const [err, setErr] = useState("");
  const [importText, setImportText] = useState("");
  const [importMsg, setImportMsg] = useState("");
  const saveMut = useMutation({
    mutationFn: async () => api.saveBoqItem({ ...(form as object), tenderId: tid, ...(editId ? { id: editId } : {}) } as never),
    onSuccess: () => { invalidate(); setForm({ ...blank }); setEditId(0); },
    onError: (e) => setErr(e instanceof Error ? e.message : "Save failed."),
  });
  const delMut = useMutation({ mutationFn: async (id: number) => api.deleteBoqItem({ id }), onSuccess: invalidate });
  const importMut = useMutation({
    mutationFn: async () => api.importBoqText({ tenderId: tid, text: importText }),
    onSuccess: (r) => { invalidate(); setImportMsg(`Imported ${r.count} BOQ item(s) from the pasted text.`); setImportText(""); },
    onError: (e) => setImportMsg(e instanceof Error ? e.message : "Import failed."),
  });
  const [quoteForm, setQuoteForm] = useState({ supplier: "", price: 0, remarks: "" });
  const [quoteFor, setQuoteFor] = useState(0);
  const quoteMut = useMutation({
    mutationFn: async () => api.saveQuote({ boqItemId: quoteFor, ...quoteForm }),
    onSuccess: () => { invalidate(); setQuoteForm({ supplier: "", price: 0, remarks: "" }); },
    onError: (e) => setErr(e instanceof Error ? e.message : "Quote save failed."),
  });
  const delQuoteMut = useMutation({ mutationFn: async (id: number) => api.deleteQuote({ id }), onSuccess: invalidate });
  const totalLanded = items.reduce((a, i) => a + boqLandedUnit(i) * n(i.qty), 0);
  const totalEst = items.reduce((a, i) => a + n(i.estRate) * n(i.qty), 0);
  const tender = tenders.find((t) => n(t.id) === tid);
  function exportCsv() {
    const rows = items.map((i) => ({ ...i, landedUnit: boqLandedUnit(i), landedTotal: boqLandedUnit(i) * n(i.qty), estTotal: n(i.estRate) * n(i.qty) }));
    downloadFile(`BOQ-${s(tender?.tenderNo) || tid}.csv`, toCsv(rows as Row[], [["itemNo", "Item No"], ["description", "Description"], ["productName", "Product"], ["specs", "Specifications"], ["make", "Make"], ["model", "Model"], ["unit", "Unit"], ["qty", "Qty"], ["estRate", "Est. Rate"], ["estTotal", "Est. Total"], ["landedUnit", "Landed Cost / Unit"], ["landedTotal", "Landed Total"]]), "text/csv");
  }
  return (
    <div className="space-y-4">
      <Card>
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-[1fr_auto_auto] sm:items-end">
          <TenderPicker tenders={tenders} value={tid} onChange={(id) => { setTid(id); setEditId(0); }} label="BOQ for tender" />
          <div className="text-sm"><p className="text-[var(--dim)]">Estimated BOQ Value</p><p className="font-display text-lg font-bold text-[var(--navy)]">{inr(totalEst)}</p></div>
          <div className="text-sm"><p className="text-[var(--dim)]">Total Landed Cost</p><p className="font-display text-lg font-bold text-[var(--navy)]">{inr(totalLanded)}</p></div>
        </div>
        {tid > 0 && <button type="button" className={`${btnGhost} mt-3`} onClick={exportCsv}>Export BOQ (CSV / Excel-compatible)</button>}
      </Card>
      {tid > 0 && (
        <>
          <Card>
            <SectionTitle>{editId ? "Edit BOQ Item" : "Add BOQ Item"}</SectionTitle>
            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
              {([["itemNo", "Item Number"], ["description", "Item Description"], ["productName", "Product Name"], ["make", "Make / Brand"], ["model", "Model"], ["unit", "Unit"]] as [string, string][]).map(([k, label]) => (
                <Field key={k} label={label}><input aria-label={label} className={inputCls} value={s(form[k])} onChange={(e) => setForm({ ...form, [k]: e.target.value })} /></Field>
              ))}
              <Field label="Technical Specifications"><input aria-label="Technical specifications" {...FIELDS.saveBoqItem.specs} className={inputCls} value={s(form.specs)} onChange={(e) => setForm({ ...form, specs: e.target.value })} /></Field>
              <NumField label="Required Quantity" value={n(form.qty)} onChange={(v) => setForm({ ...form, qty: v })} />
              <NumField label="Estimated Unit Rate (₹)" value={n(form.estRate)} onChange={(v) => setForm({ ...form, estRate: v })} />
              {BOQ_COST_FIELDS.map(([k, label]) => <NumField key={k} label={`${label} / unit (₹)`} value={n(form[k])} onChange={(v) => setForm({ ...form, [k]: v })} />)}
            </div>
            <p className="mt-2 text-sm text-[var(--dim)]">Landed cost per unit (auto): <strong className="text-[var(--navy)]">{inr(boqLandedUnit(form as Row))}</strong> · Line total: <strong className="text-[var(--navy)]">{inr(boqLandedUnit(form as Row) * n(form.qty))}</strong></p>
            {err && <p className="mt-2 text-sm text-[var(--bad)]">{err}</p>}
            <div className="mt-3 flex gap-2">
              <button type="button" className={btnPrimary} disabled={!canEdit || saveMut.isPending} onClick={() => saveMut.mutate()}>{editId ? "Save Item" : "Add Item"}</button>
              {editId > 0 && <button type="button" className={btnGhost} onClick={() => { setEditId(0); setForm({ ...blank }); }}>Cancel Edit</button>}
            </div>
          </Card>
          <Card>
            <SectionTitle>Import BOQ from Excel / PDF Text</SectionTitle>
            <p className="mb-2 text-sm text-[var(--dim)]">Copy the BOQ table text from the tender's Excel or PDF file and paste it here — AI will structure it into items. Costs per item can then be filled above.</p>
            <textarea aria-label="Paste BOQ text" {...FIELDS.importBoqText.text} className={inputCls} rows={4} value={importText} onChange={(e) => setImportText(e.target.value)} placeholder={"Item  Description  Qty  Unit  Rate\n1  IP Camera 4MP  120  Nos  8500"} />
            {importMsg && <p className="mt-2 text-sm text-[var(--navy)]">{importMsg}</p>}
            <button type="button" className={`${btnPrimary} mt-2`} disabled={!canEdit || importText.trim().length < 10 || importMut.isPending} onClick={() => importMut.mutate()}>{importMut.isPending ? "Parsing…" : "AI Import BOQ Items"}</button>
          </Card>
          <Card className="overflow-x-auto p-0">
            {items.length === 0 ? <div className="p-4"><Empty text="No BOQ items for this tender yet." /></div> : (
              <table className="w-full min-w-[820px] text-sm">
                <thead><tr className="border-b border-[var(--border)] bg-[var(--surface2)] text-left text-xs tracking-wide text-[var(--dim)] uppercase"><th className="px-4 py-3">Item</th><th className="px-4 py-3">Qty</th><th className="px-4 py-3">Est. Rate</th><th className="px-4 py-3">Landed / Unit</th><th className="px-4 py-3">Landed Total</th><th className="px-4 py-3">Best Supplier</th><th className="px-4 py-3">Actions</th></tr></thead>
                <tbody>
                  {items.map((i) => {
                    const iq = quotes.filter((q) => n(q.boqItemId) === n(i.id));
                    const best = iq.length ? iq.reduce((a, q) => (n(q.price) < n(a.price) ? q : a), iq[0] as Row) : null;
                    return (
                      <tr key={n(i.id)} className="border-b border-[var(--border)] align-top">
                        <td className="px-4 py-3"><span className="font-medium">{s(i.itemNo)} · {s(i.description) || s(i.productName)}</span><span className="block text-xs text-[var(--dim)]">{s(i.make)} {s(i.model)} · {s(i.specs).slice(0, 60)}</span>
                          {iq.map((q) => <span key={n(q.id)} className="mt-1 block text-xs">{s(q.supplier)}: {inr(n(q.price))}/unit {best && n(q.id) === n(best.id) ? <Badge text="Best" color="var(--good)" /> : null} {canEdit && <button type="button" aria-label={`Remove quote from ${s(q.supplier)}`} className="ml-1 text-[var(--bad)] underline" onClick={() => delQuoteMut.mutate(n(q.id))}>remove</button>}</span>)}
                        </td>
                        <td className="px-4 py-3">{n(i.qty)} {s(i.unit)}</td>
                        <td className="px-4 py-3">{inr(n(i.estRate))}</td>
                        <td className="px-4 py-3">{inr(boqLandedUnit(i))}</td>
                        <td className="px-4 py-3 font-semibold">{inr(boqLandedUnit(i) * n(i.qty))}</td>
                        <td className="px-4 py-3">{best ? `${s(best.supplier)} @ ${inr(n(best.price))}` : "—"}</td>
                        <td className="px-4 py-3">
                          <span className="flex flex-wrap gap-1">
                            {canEdit && <button type="button" className={btnGhost} onClick={() => { setEditId(n(i.id)); setForm(Object.fromEntries(Object.entries(blank).map(([k]) => [k, (i[k] as string | number) ?? blank[k as keyof typeof blank]]))); }}>Edit</button>}
                            {canEdit && <button type="button" className={btnGhost} onClick={() => { setQuoteFor(n(i.id)); }}>+ Quote</button>}
                            {canEdit && <button type="button" className={btnDanger} onClick={() => delMut.mutate(n(i.id))}>Delete</button>}
                          </span>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            )}
          </Card>
          {quoteFor > 0 && (
            <Card>
              <SectionTitle>Add Supplier Quotation — Item #{quoteFor}</SectionTitle>
              <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
                <Field label="Supplier *"><input aria-label="Supplier name" {...FIELDS.saveQuote.supplier} className={inputCls} value={quoteForm.supplier} onChange={(e) => setQuoteForm({ ...quoteForm, supplier: e.target.value })} /></Field>
                <NumField label="Purchase Price / Unit (₹)" value={quoteForm.price} onChange={(v) => setQuoteForm({ ...quoteForm, price: v })} />
                <Field label="Remarks"><input aria-label="Quote remarks" {...FIELDS.saveQuote.remarks} className={inputCls} value={quoteForm.remarks} onChange={(e) => setQuoteForm({ ...quoteForm, remarks: e.target.value })} /></Field>
              </div>
              <div className="mt-3 flex gap-2">
                <button type="button" className={btnPrimary} disabled={!canEdit || !quoteForm.supplier.trim() || quoteMut.isPending} onClick={() => quoteMut.mutate()}>Save Quotation</button>
                <button type="button" className={btnGhost} onClick={() => setQuoteFor(0)}>Close</button>
              </div>
            </Card>
          )}
        </>
      )}
    </div>
  );
}

const DIRECT_FIELDS: [string, string][] = [["material", "Material Purchase"], ["labour", "Labour"], ["installation", "Installation"], ["transport", "Transportation"], ["accessories", "Accessories"], ["subcontractor", "Subcontractor Charges"], ["otherDirect", "Other Direct Expenses"]];
const INDIRECT_FIELDS: [string, string][] = [["admin", "Administrative Expenses"], ["finance", "Finance / Interest Cost"], ["bank", "Bank Charges"], ["processing", "Tender Processing Expenses"], ["warrantyProv", "Warranty Provision"], ["amcProv", "AMC Provision"], ["contingency", "Contingency"], ["otherOverhead", "Other Overheads"]];

export function CostingView({ data, canEdit, initialTender }: { data: State; canEdit: boolean; initialTender: number }) {
  const invalidate = useInvalidate();
  const tenders = asRows(data.tenders);
  const [tid, setTid] = useState(initialTender || n(tenders[0]?.id));
  const existing = asRows(data.costings).find((c) => n(c.tenderId) === tid);
  const blankC = { material: 0, labour: 0, installation: 0, transport: 0, accessories: 0, subcontractor: 0, otherDirect: 0, admin: 0, finance: 0, bank: 0, processing: 0, warrantyProv: 0, amcProv: 0, contingency: 0, otherOverhead: 0, gstRate: n((data.profile as unknown as Row | null)?.defaultGstRate) || 18, inputGstRecoverable: 0, nonRecoverableGst: 0, tdsRate: 0, otherDeductions: 0, sellingExGst: 0, desiredMargin: 10 };
  const [form, setForm] = useState<Record<string, number> | null>(null);
  const [loadedFor, setLoadedFor] = useState(0);
  const [err, setErr] = useState("");
  const f: Record<string, number> = form ?? (existing ? Object.fromEntries(Object.keys(blankC).map((k) => [k, n(existing[k])])) : { ...blankC });
  const set = (k: string, v: number) => setForm({ ...f, [k]: v });
  const calc = costingCalc(f as Row);
  const saveMut = useMutation({
    mutationFn: async () => api.saveCosting({ ...(f as object), tenderId: tid } as never),
    onSuccess: () => { invalidate(); setLoadedFor(tid); },
    onError: (e) => setErr(e instanceof Error ? e.message : "Save failed."),
  });
  function loadFromBoq() {
    const items = asRows(data.boqItems).filter((i) => n(i.tenderId) === tid);
    const sum = (k: string) => items.reduce((a, i) => a + n(i[k]) * n(i.qty), 0);
    setForm({
      ...f,
      material: sum("purchase"), transport: sum("transport") + sum("loading"), installation: sum("installation") + sum("configuration") + sum("testing"),
      labour: sum("labour"), accessories: sum("cabling"), otherDirect: sum("misc") + sum("otherCost"), warrantyProv: sum("warrantyProvision"),
    });
  }
  const priceForMargin = (m: number) => (calc.totalCost > 0 && m < 100 ? calc.totalCost / (1 - m / 100) : 0);
  const scenarios = [
    { name: "Aggressive Bid", margin: 5 }, { name: "Competitive Bid", margin: 12 }, { name: "Safe Margin Bid", margin: 20 },
  ].map((sc) => {
    const price = priceForMargin(sc.margin);
    return { ...sc, price, profit: price - calc.totalCost };
  });
  return (
    <div className="space-y-4">
      <Card>
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-[1fr_auto] sm:items-end">
          <TenderPicker tenders={tenders} value={tid} onChange={(id) => { setTid(id); setForm(null); }} label="Costing for tender" />
          {tid > 0 && <button type="button" className={btnGhost} disabled={!canEdit} onClick={loadFromBoq}>Load Costs from BOQ</button>}
        </div>
        {tid === 0 && <p className="mt-3 text-sm text-[var(--dim)]">Select a tender to build its costing sheet. All totals, GST, profit, margin, markup and bid scenarios calculate automatically. Recoverable input GST is kept out of project cost so it is never double-counted.</p>}
      </Card>
      {tid > 0 && (
        <>
          <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
            <Card>
              <SectionTitle>A · Direct Costs (₹)</SectionTitle>
              <div className="grid grid-cols-2 gap-3">{DIRECT_FIELDS.map(([k, label]) => <NumField key={k} label={label} value={f[k] ?? 0} onChange={(v) => set(k, v)} disabled={!canEdit} />)}</div>
              <p className="mt-3 text-sm">Total Direct Cost: <strong className="font-display text-[var(--navy)]">{inr(calc.direct)}</strong></p>
            </Card>
            <Card>
              <SectionTitle>B · Indirect Costs (₹)</SectionTitle>
              <div className="grid grid-cols-2 gap-3">{INDIRECT_FIELDS.map(([k, label]) => <NumField key={k} label={label} value={f[k] ?? 0} onChange={(v) => set(k, v)} disabled={!canEdit} />)}</div>
              <p className="mt-3 text-sm">Total Indirect Cost: <strong className="font-display text-[var(--navy)]">{inr(calc.indirect)}</strong></p>
            </Card>
            <Card>
              <SectionTitle>C · Tax & Commercial</SectionTitle>
              <div className="grid grid-cols-2 gap-3">
                <NumField label="GST Rate (%)" value={f.gstRate ?? 18} onChange={(v) => set("gstRate", v)} disabled={!canEdit} />
                <NumField label="Recoverable Input GST (₹) — excluded from cost" value={f.inputGstRecoverable ?? 0} onChange={(v) => set("inputGstRecoverable", v)} disabled={!canEdit} />
                <NumField label="Non-Recoverable GST (₹) — added to cost" value={f.nonRecoverableGst ?? 0} onChange={(v) => set("nonRecoverableGst", v)} disabled={!canEdit} />
                <NumField label="TDS Rate (%)" value={f.tdsRate ?? 0} onChange={(v) => set("tdsRate", v)} disabled={!canEdit} />
                <NumField label="Other Deductions (₹)" value={f.otherDeductions ?? 0} onChange={(v) => set("otherDeductions", v)} disabled={!canEdit} />
                <NumField label="Selling Value excl. GST (₹)" value={f.sellingExGst ?? 0} onChange={(v) => set("sellingExGst", v)} disabled={!canEdit} />
              </div>
              <div className="mt-3 space-y-1 text-sm">
                <p>Taxable Value (excl. GST): <strong>{inr(f.sellingExGst ?? 0)}</strong></p>
                <p>GST Amount @ {f.gstRate ?? 18}%: <strong>{inr(calc.gstAmount)}</strong></p>
                <p>Total Quotation Value (incl. GST): <strong className="font-display text-[var(--navy)]">{inr(calc.totalQuote)}</strong></p>
                <p className="text-[var(--dim)]">TDS @ {f.tdsRate ?? 0}% on taxable value: {inr(((f.sellingExGst ?? 0) * (f.tdsRate ?? 0)) / 100)} (deducted by buyer at payment, not a cost)</p>
              </div>
            </Card>
            <Card>
              <SectionTitle>D · Profit Calculation (auto)</SectionTitle>
              <div className="space-y-1.5 text-sm">
                <p>Total Estimated Cost (Direct + Indirect + Non-recoverable GST): <strong className="font-display text-[var(--navy)]">{inr(calc.totalCost)}</strong></p>
                <p>Estimated Gross Profit (Selling − Direct): <strong style={{ color: calc.grossProfit >= 0 ? "var(--good)" : "var(--bad)" }}>{inr(calc.grossProfit)}</strong></p>
                <p>Estimated Net Profit (Selling − Total Cost): <strong style={{ color: calc.netProfit >= 0 ? "var(--good)" : "var(--bad)" }}>{inr(calc.netProfit)}</strong></p>
                <p>Profit Margin: <strong>{calc.margin.toFixed(2)}%</strong> · Markup on Cost: <strong>{calc.markup.toFixed(2)}%</strong></p>
                <p>Break-even Price (excl. GST): <strong>{inr(calc.totalCost)}</strong></p>
              </div>
              <div className="mt-3 border-t border-[var(--border)] pt-3">
                <div className="grid grid-cols-2 items-end gap-3">
                  <NumField label="Desired Profit Margin (%)" value={f.desiredMargin ?? 10} onChange={(v) => set("desiredMargin", v)} disabled={!canEdit} />
                  <p className="text-sm">Required bid price (excl. GST): <strong className="font-display text-[var(--navy)]">{inr(priceForMargin(f.desiredMargin ?? 10))}</strong><br /><span className="text-[var(--dim)]">incl. GST: {inr(priceForMargin(f.desiredMargin ?? 10) * (1 + (f.gstRate ?? 18) / 100))}</span></p>
                </div>
              </div>
            </Card>
          </div>
          <Card>
            <SectionTitle>E · Automatic Bid Price Suggestions</SectionTitle>
            <p className="mb-3 text-xs text-[var(--dim)]">Scenarios are calculated from your own estimated cost only. This system does not know competitors' bids or the actual L1 price.</p>
            <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
              {scenarios.map((sc) => (
                <div key={sc.name} className="rounded-lg border border-[var(--border)] bg-[var(--surface2)] p-3">
                  <h3 className="font-display text-sm font-bold text-[var(--navy)]">{sc.name}</h3>
                  <p className="mt-1 text-sm">Suggested Bid (excl. GST): <strong>{inr(sc.price)}</strong></p>
                  <p className="text-sm">Incl. GST: {inr(sc.price * (1 + (f.gstRate ?? 18) / 100))}</p>
                  <p className="text-sm">Estimated Cost: {inr(calc.totalCost)}</p>
                  <p className="text-sm">Expected Profit: <strong style={{ color: sc.profit >= 0 ? "var(--good)" : "var(--bad)" }}>{inr(sc.profit)}</strong> ({sc.margin}% margin)</p>
                  <p className="text-sm">Break-even: {inr(calc.totalCost)}</p>
                  {canEdit && <button type="button" className={`${btnGhost} mt-2`} onClick={() => set("sellingExGst", Math.round(sc.price))}>Use as Selling Value</button>}
                </div>
              ))}
            </div>
            {err && <p className="mt-3 text-sm text-[var(--bad)]">{err}</p>}
            <button type="button" className={`${btnPrimary} mt-4`} disabled={!canEdit || saveMut.isPending} onClick={() => saveMut.mutate()}>{saveMut.isPending ? "Saving…" : loadedFor === tid || existing ? "Save Costing" : "Save Costing"}</button>
          </Card>
        </>
      )}
    </div>
  );
}

export function BidsView({ data, canEdit, initialTender }: { data: State; canEdit: boolean; initialTender: number }) {
  const invalidate = useInvalidate();
  const tenders = asRows(data.tenders);
  const bids = asRows(data.bids);
  const costings = asRows(data.costings);
  const blank = { tenderId: initialTender || 0, submissionDate: "", quotedExGst: 0, gstRate: 18, estimatedCost: 0, approvalStage: "Prepared", emdSubmitted: 0, emdMode: "", securityDetails: "", techStatus: "Pending", finStatus: "Pending", position: "", result: "Pending", competitorL1: 0, awardValue: 0, lossReason: "", techRejection: "", finRejection: "", remarks: "" };
  const [form, setForm] = useState<Record<string, string | number>>({ ...blank });
  const [editId, setEditId] = useState(0);
  const [err, setErr] = useState("");
  const saveMut = useMutation({
    mutationFn: async () => api.saveBid({ ...(form as object), ...(editId ? { id: editId } : {}) } as never),
    onSuccess: () => { invalidate(); setForm({ ...blank }); setEditId(0); },
    onError: (e) => setErr(e instanceof Error ? e.message : "Save failed."),
  });
  const delMut = useMutation({ mutationFn: async (id: number) => api.deleteBid({ id }), onSuccess: invalidate });
  const stageIdx = BID_STAGES.indexOf(s(form.approvalStage));
  const gstAmt = (n(form.quotedExGst) * n(form.gstRate)) / 100;
  const profit = n(form.quotedExGst) - n(form.estimatedCost);
  return (
    <div className="space-y-4">
      <Card>
        <SectionTitle>{editId ? "Edit Bid" : "Record a Bid"}</SectionTitle>
        <p className="mb-3 text-xs text-[var(--dim)]">Bid submission on GeM is recorded manually here — this ERP never submits bids to GeM automatically and never stores GeM credentials.</p>
        <div className="mb-4 flex flex-wrap items-center gap-1">
          {BID_STAGES.map((st, i) => (
            <span key={st} className="flex items-center gap-1">
              <button type="button" disabled={!canEdit} onClick={() => setForm({ ...form, approvalStage: st })}
                className="rounded-full px-3 py-1.5 text-xs font-semibold" style={{ background: i <= stageIdx ? "var(--accent)" : "var(--surface2)", color: i <= stageIdx ? "#fff" : "var(--dim)", border: "1px solid var(--border)" }}>{st}</button>
              {i < BID_STAGES.length - 1 && <span className="text-[var(--dim)]">→</span>}
            </span>
          ))}
        </div>
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
          <TenderPicker tenders={tenders} value={n(form.tenderId)} onChange={(id) => {
            const c = costings.find((x) => n(x.tenderId) === id);
            const calc = c ? costingCalc(c) : null;
            setForm({ ...form, tenderId: id, estimatedCost: calc ? Math.round(calc.totalCost) : n(form.estimatedCost), quotedExGst: c ? n(c.sellingExGst) : n(form.quotedExGst), gstRate: c ? n(c.gstRate) : n(form.gstRate) });
          }} />
          <Field label="Bid Submission Date"><input aria-label="Bid submission date" type="date" className={inputCls} value={s(form.submissionDate)} onChange={(e) => setForm({ ...form, submissionDate: e.target.value })} /></Field>
          <NumField label="Quoted Amount excl. GST (₹)" value={n(form.quotedExGst)} onChange={(v) => setForm({ ...form, quotedExGst: v })} />
          <NumField label="GST Rate (%)" value={n(form.gstRate)} onChange={(v) => setForm({ ...form, gstRate: v })} />
          <NumField label="Estimated Cost (₹)" value={n(form.estimatedCost)} onChange={(v) => setForm({ ...form, estimatedCost: v })} />
          <Field label="EMD Submitted">
            <select aria-label="EMD submitted" className={inputCls} value={n(form.emdSubmitted)} onChange={(e) => setForm({ ...form, emdSubmitted: Number(e.target.value) })}><option value={0}>No</option><option value={1}>Yes</option></select>
          </Field>
          <Field label="EMD Payment Mode"><input aria-label="EMD payment mode" {...FIELDS.saveBid.emdMode} className={inputCls} value={s(form.emdMode)} onChange={(e) => setForm({ ...form, emdMode: e.target.value })} placeholder="BG / DD / Online / Exempt" /></Field>
          <Field label="Bid Security Details"><input aria-label="Bid security details" {...FIELDS.saveBid.securityDetails} className={inputCls} value={s(form.securityDetails)} onChange={(e) => setForm({ ...form, securityDetails: e.target.value })} /></Field>
          <Field label="Technical Bid Status">
            <select aria-label="Technical bid status" className={inputCls} value={s(form.techStatus)} onChange={(e) => setForm({ ...form, techStatus: e.target.value })}>{["Pending", "Submitted", "Qualified", "Rejected"].map((x) => <option key={x} value={x}>{x}</option>)}</select>
          </Field>
          <Field label="Financial Bid Status">
            <select aria-label="Financial bid status" className={inputCls} value={s(form.finStatus)} onChange={(e) => setForm({ ...form, finStatus: e.target.value })}>{["Pending", "Submitted", "Opened", "Qualified", "Rejected"].map((x) => <option key={x} value={x}>{x}</option>)}</select>
          </Field>
          <Field label="Our Position (only if verified)">
            <select aria-label="Bid position" className={inputCls} value={s(form.position)} onChange={(e) => setForm({ ...form, position: e.target.value })}><option value="">Not known</option>{["L1", "L2", "L3", "Other"].map((x) => <option key={x} value={x}>{x}</option>)}</select>
          </Field>
          <Field label="Final Result">
            <select aria-label="Final result" className={inputCls} value={s(form.result)} onChange={(e) => setForm({ ...form, result: e.target.value })}>{["Pending", "Won", "Lost"].map((x) => <option key={x} value={x}>{x}</option>)}</select>
          </Field>
          <NumField label="Competitor L1 Price (₹, only if known)" value={n(form.competitorL1)} onChange={(v) => setForm({ ...form, competitorL1: v })} />
          <NumField label="Final Award Value (₹)" value={n(form.awardValue)} onChange={(v) => setForm({ ...form, awardValue: v })} />
          <Field label="Loss Reason"><input aria-label="Loss reason" {...FIELDS.saveBid.lossReason} className={inputCls} value={s(form.lossReason)} onChange={(e) => setForm({ ...form, lossReason: e.target.value })} /></Field>
          <Field label="Technical Rejection Reason"><input aria-label="Technical rejection reason" {...FIELDS.saveBid.techRejection} className={inputCls} value={s(form.techRejection)} onChange={(e) => setForm({ ...form, techRejection: e.target.value })} /></Field>
          <Field label="Financial Rejection Reason"><input aria-label="Financial rejection reason" {...FIELDS.saveBid.finRejection} className={inputCls} value={s(form.finRejection)} onChange={(e) => setForm({ ...form, finRejection: e.target.value })} /></Field>
          <Field label="Remarks"><input aria-label="Bid remarks" {...FIELDS.saveBid.remarks} className={inputCls} value={s(form.remarks)} onChange={(e) => setForm({ ...form, remarks: e.target.value })} /></Field>
        </div>
        <p className="mt-3 text-sm">GST Amount: <strong>{inr(gstAmt)}</strong> · Total Bid Value: <strong className="font-display text-[var(--navy)]">{inr(n(form.quotedExGst) + gstAmt)}</strong> · Expected Profit: <strong style={{ color: profit >= 0 ? "var(--good)" : "var(--bad)" }}>{inr(profit)}</strong> ({n(form.quotedExGst) > 0 ? ((profit / n(form.quotedExGst)) * 100).toFixed(1) : "0"}% margin)</p>
        {err && <p className="mt-2 text-sm text-[var(--bad)]">{err}</p>}
        <div className="mt-3 flex gap-2">
          <button type="button" className={btnPrimary} disabled={!canEdit || n(form.tenderId) === 0 || saveMut.isPending} onClick={() => saveMut.mutate()}>{editId ? "Save Bid" : "Record Bid"}</button>
          {editId > 0 && <button type="button" className={btnGhost} onClick={() => { setEditId(0); setForm({ ...blank }); }}>Cancel Edit</button>}
        </div>
      </Card>
      <Card className="overflow-x-auto p-0">
        {bids.length === 0 ? <div className="p-4"><Empty text="No bids recorded yet." /></div> : (
          <table className="w-full min-w-[820px] text-sm">
            <thead><tr className="border-b border-[var(--border)] bg-[var(--surface2)] text-left text-xs tracking-wide text-[var(--dim)] uppercase"><th className="px-4 py-3">Tender</th><th className="px-4 py-3">Submitted</th><th className="px-4 py-3">Total Bid Value</th><th className="px-4 py-3">Exp. Profit</th><th className="px-4 py-3">Stage</th><th className="px-4 py-3">Result</th><th className="px-4 py-3">Actions</th></tr></thead>
            <tbody>
              {bids.map((x) => {
                const t = tenders.find((tt) => n(tt.id) === n(x.tenderId));
                const tot = n(x.quotedExGst) * (1 + n(x.gstRate) / 100);
                const pr = n(x.quotedExGst) - n(x.estimatedCost);
                return (
                  <tr key={n(x.id)} className="border-b border-[var(--border)]">
                    <td className="px-4 py-3 font-medium">{t ? `${s(t.tenderNo)} — ${s(t.title).slice(0, 34)}` : `Tender #${n(x.tenderId)}`}</td>
                    <td className="px-4 py-3">{fmtDate(s(x.submissionDate))}</td>
                    <td className="px-4 py-3">{inr(tot)}</td>
                    <td className="px-4 py-3" style={{ color: pr >= 0 ? "var(--good)" : "var(--bad)" }}>{inr(pr)}</td>
                    <td className="px-4 py-3"><Badge text={s(x.approvalStage)} /></td>
                    <td className="px-4 py-3"><Badge text={s(x.result)} color={s(x.result) === "Won" ? "var(--good)" : s(x.result) === "Lost" ? "var(--bad)" : "var(--warn)"} /></td>
                    <td className="px-4 py-3"><span className="flex gap-1">
                      {canEdit && <button type="button" className={btnGhost} onClick={() => { setEditId(n(x.id)); setForm(Object.fromEntries(Object.keys(blank).map((k) => [k, (x[k] as string | number) ?? blank[k as keyof typeof blank]]))); }}>Edit</button>}
                      {canEdit && <button type="button" className={btnDanger} onClick={() => delMut.mutate(n(x.id))}>Delete</button>}
                    </span></td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </Card>
    </div>
  );
}

export function SecuritiesView({ data, canEdit }: { data: State; canEdit: boolean }) {
  const invalidate = useInvalidate();
  const tenders = asRows(data.tenders);
  const secs = asRows(data.securities);
  const [form, setForm] = useState({ tenderId: 0, kind: "EMD", amount: 0, mode: "", reference: "", issueDate: "", expiryDate: "", status: "Blocked" });
  const [editId, setEditId] = useState(0);
  const [err, setErr] = useState("");
  const saveMut = useMutation({
    mutationFn: async () => api.saveSecurity({ ...form, ...(editId ? { id: editId } : {}) }),
    onSuccess: () => { invalidate(); setForm({ tenderId: 0, kind: "EMD", amount: 0, mode: "", reference: "", issueDate: "", expiryDate: "", status: "Blocked" }); setEditId(0); },
    onError: (e) => setErr(e instanceof Error ? e.message : "Save failed."),
  });
  const delMut = useMutation({ mutationFn: async (id: number) => api.deleteSecurity({ id }), onSuccess: invalidate });
  const blocked = (k: string) => secs.filter((x) => s(x.kind) === k && s(x.status) === "Blocked").reduce((a, x) => a + n(x.amount), 0);
  return (
    <div className="space-y-4">
      <div className="grid grid-cols-2 gap-3">
        <Kpi label="Total EMD Blocked" value={inr(blocked("EMD"))} accent="var(--warn)" />
        <Kpi label="Total PBG / Performance Security Blocked" value={inr(blocked("PBG"))} accent="var(--warn)" />
      </div>
      <Card>
        <SectionTitle>{editId ? "Edit Security Record" : "Add EMD / PBG Record"}</SectionTitle>
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
          <TenderPicker tenders={tenders} value={form.tenderId} onChange={(id) => setForm({ ...form, tenderId: id })} />
          <Field label="Type"><select aria-label="Security type" className={inputCls} value={form.kind} onChange={(e) => setForm({ ...form, kind: e.target.value })}><option value="EMD">EMD</option><option value="PBG">PBG / Performance Security</option></select></Field>
          <NumField label="Amount (₹)" value={form.amount} onChange={(v) => setForm({ ...form, amount: v })} />
          <Field label="Mode"><input aria-label="Security mode" {...FIELDS.saveSecurity.mode} className={inputCls} value={form.mode} onChange={(e) => setForm({ ...form, mode: e.target.value })} placeholder="Bank Guarantee / DD / Online" /></Field>
          <Field label="Reference No."><input aria-label="Security reference" {...FIELDS.saveSecurity.reference} className={inputCls} value={form.reference} onChange={(e) => setForm({ ...form, reference: e.target.value })} /></Field>
          <Field label="Issue Date"><input aria-label="Issue date" type="date" className={inputCls} value={form.issueDate} onChange={(e) => setForm({ ...form, issueDate: e.target.value })} /></Field>
          <Field label="Expiry Date"><input aria-label="Security expiry date" type="date" className={inputCls} value={form.expiryDate} onChange={(e) => setForm({ ...form, expiryDate: e.target.value })} /></Field>
          <Field label="Status"><select aria-label="Security status" className={inputCls} value={form.status} onChange={(e) => setForm({ ...form, status: e.target.value })}>{["Blocked", "Released", "Refunded", "Forfeited"].map((x) => <option key={x} value={x}>{x}</option>)}</select></Field>
        </div>
        {err && <p className="mt-2 text-sm text-[var(--bad)]">{err}</p>}
        <div className="mt-3 flex gap-2">
          <button type="button" className={btnPrimary} disabled={!canEdit || form.tenderId === 0 || saveMut.isPending} onClick={() => saveMut.mutate()}>{editId ? "Save Record" : "Add Record"}</button>
          {editId > 0 && <button type="button" className={btnGhost} onClick={() => setEditId(0)}>Cancel Edit</button>}
        </div>
      </Card>
      <Card className="overflow-x-auto p-0">
        {secs.length === 0 ? <div className="p-4"><Empty text="No EMD or PBG records yet." /></div> : (
          <table className="w-full min-w-[720px] text-sm">
            <thead><tr className="border-b border-[var(--border)] bg-[var(--surface2)] text-left text-xs tracking-wide text-[var(--dim)] uppercase"><th className="px-4 py-3">Tender</th><th className="px-4 py-3">Type</th><th className="px-4 py-3">Amount</th><th className="px-4 py-3">Reference</th><th className="px-4 py-3">Expiry</th><th className="px-4 py-3">Status</th><th className="px-4 py-3">Actions</th></tr></thead>
            <tbody>
              {secs.map((x) => {
                const t = tenders.find((tt) => n(tt.id) === n(x.tenderId));
                const d = daysUntil(s(x.expiryDate));
                return (
                  <tr key={n(x.id)} className="border-b border-[var(--border)]">
                    <td className="px-4 py-3 font-medium">{t ? s(t.tenderNo) : `#${n(x.tenderId)}`}</td>
                    <td className="px-4 py-3">{s(x.kind)}</td><td className="px-4 py-3">{inr(n(x.amount))}</td>
                    <td className="px-4 py-3">{s(x.reference) || "—"} <span className="text-xs text-[var(--dim)]">{s(x.mode)}</span></td>
                    <td className="px-4 py-3">{fmtDate(s(x.expiryDate))}{d !== null && d <= 7 && s(x.status) === "Blocked" ? <span className="block text-xs text-[var(--bad)]">{d < 0 ? "Expired" : `${d} day(s) left`}</span> : null}</td>
                    <td className="px-4 py-3"><Badge text={s(x.status)} color={s(x.status) === "Blocked" ? "var(--warn)" : "var(--good)"} /></td>
                    <td className="px-4 py-3"><span className="flex gap-1">
                      {canEdit && <button type="button" className={btnGhost} onClick={() => { setEditId(n(x.id)); setForm({ tenderId: n(x.tenderId), kind: s(x.kind), amount: n(x.amount), mode: s(x.mode), reference: s(x.reference), issueDate: s(x.issueDate), expiryDate: s(x.expiryDate), status: s(x.status) }); }}>Edit</button>}
                      {canEdit && <button type="button" className={btnDanger} onClick={() => delMut.mutate(n(x.id))}>Delete</button>}
                    </span></td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </Card>
    </div>
  );
}

export function CalendarView({ data, openTender }: { data: State; openTender: (id: number) => void }) {
  const tenders = asRows(data.tenders);
  const docs = asRows(data.documents);
  const secs = asRows(data.securities);
  interface Ev { date: string; label: string; tenderId: number; kind: string }
  const events: Ev[] = [];
  for (const t of tenders) {
    const push = (date: string, label: string, kind: string) => { if (date) events.push({ date, label: `${label} — ${s(t.tenderNo)} ${s(t.title).slice(0, 40)}`, tenderId: n(t.id), kind }); };
    push(s(t.deadline), "Bid Submission Deadline", "deadline");
    push(s(t.preBidDate), "Pre-Bid Meeting", "meeting");
    push(s(t.clarificationEnd), "Clarification Deadline", "clarification");
    push(s(t.techOpening), "Technical Bid Opening", "opening");
    push(s(t.finOpening), "Financial Bid Opening", "opening");
    push(s(t.resultDate), "Expected Result", "result");
  }
  for (const d of docs) if (s(d.expiryDate)) events.push({ date: s(d.expiryDate), label: `Document Expiry — ${s(d.name)}`, tenderId: n(d.tenderId), kind: "doc" });
  for (const x of secs) if (s(x.expiryDate)) events.push({ date: s(x.expiryDate), label: `${s(x.kind)} Expiry — ${inr(n(x.amount))}`, tenderId: n(x.tenderId), kind: "security" });
  const sorted = events.map((e) => ({ ...e, d: daysUntil(e.date) })).filter((e) => e.d !== null).sort((a, b2) => (a.d ?? 0) - (b2.d ?? 0));
  const band = (d: number | null) => d === null ? "" : d < 0 ? "Overdue" : d === 0 ? "Today — deadline day" : d === 1 ? "1 day before" : d <= 3 ? "Within 3 days" : d <= 7 ? "Within 7 days" : "Later";
  const bandColor = (d: number | null) => d !== null && d <= 1 ? "var(--bad)" : d !== null && d <= 3 ? "var(--warn)" : d !== null && d <= 7 ? "var(--accent)" : "var(--dim)";
  return (
    <div className="space-y-4">
      <Card>
        <SectionTitle>Tender Calendar & Reminders</SectionTitle>
        <p className="mb-3 text-sm text-[var(--dim)]">Every dated obligation from your tenders, documents and EMD/PBG records, with reminder bands at 7 days, 3 days, 1 day and on the deadline day. Email reminders can be configured in Settings.</p>
        {sorted.length === 0 ? <Empty text="No dated events yet. Add tender deadlines, document expiries or EMD/PBG records and they will appear here." /> : (
          <ul className="divide-y divide-[var(--border)]">
            {sorted.map((e, i) => (
              <li key={i} className="flex flex-wrap items-center justify-between gap-2 py-2.5">
                <button type="button" className="text-left" onClick={() => e.tenderId > 0 && openTender(e.tenderId)}>
                  <span className="block text-sm font-medium text-[var(--text)]">{e.label}</span>
                  <span className="text-xs text-[var(--dim)]">{fmtDate(e.date)} · {e.kind}</span>
                </button>
                <Badge text={band(e.d)} color={bandColor(e.d)} />
              </li>
            ))}
          </ul>
        )}
      </Card>
    </div>
  );
}

export function ResultsView({ data }: { data: State }) {
  const tenders = asRows(data.tenders);
  const bids = asRows(data.bids);
  const decided = bids.filter((x) => s(x.result) === "Won" || s(x.result) === "Lost");
  const wonB = decided.filter((x) => s(x.result) === "Won");
  const lostB = decided.filter((x) => s(x.result) === "Lost");
  const winRate = decided.length ? Math.round((wonB.length / decided.length) * 100) : 0;
  const wonValue = wonB.reduce((a, x) => a + (n(x.awardValue) || n(x.quotedExGst)), 0);
  const lostValue = lostB.reduce((a, x) => a + n(x.quotedExGst), 0);
  const avgBid = bids.length ? bids.reduce((a, x) => a + n(x.quotedExGst), 0) / bids.length : 0;
  const margins = bids.filter((x) => n(x.quotedExGst) > 0).map((x) => ((n(x.quotedExGst) - n(x.estimatedCost)) / n(x.quotedExGst)) * 100);
  const avgMargin = margins.length ? margins.reduce((a, m) => a + m, 0) / margins.length : 0;
  const groupRate = (key: (t: Row) => string) => {
    const map = new Map<string, { w: number; l: number }>();
    for (const x of decided) {
      const t = tenders.find((tt) => n(tt.id) === n(x.tenderId));
      const k = t ? key(t) || "—" : "—";
      const cur = map.get(k) ?? { w: 0, l: 0 };
      if (s(x.result) === "Won") cur.w++; else cur.l++;
      map.set(k, cur);
    }
    return [...map.entries()].map(([name, v]) => ({ name, ...v, rate: v.w + v.l > 0 ? Math.round((v.w / (v.w + v.l)) * 100) : 0 }));
  };
  return (
    <div className="space-y-4">
      <div className="grid grid-cols-2 gap-3 lg:grid-cols-4">
        <Kpi label="Win Rate" value={`${winRate}%`} sub={`${wonB.length} won of ${decided.length} decided`} accent="var(--good)" />
        <Kpi label="Loss Rate" value={`${decided.length ? 100 - winRate : 0}%`} accent="var(--bad)" />
        <Kpi label="Total Participation" value={String(bids.length)} sub="bids recorded" />
        <Kpi label="Total Won Value" value={inr(wonValue)} accent="var(--good)" />
        <Kpi label="Total Lost Value" value={inr(lostValue)} accent="var(--bad)" />
        <Kpi label="Average Bid Value" value={inr(avgBid)} sub="excl. GST" />
        <Kpi label="Average Profit Margin" value={`${avgMargin.toFixed(1)}%`} sub="on recorded bids" />
        <Kpi label="Tenders Decided" value={String(decided.length)} />
      </div>
      <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
        <Card>
          <SectionTitle>Category-wise Win Rate</SectionTitle>
          {groupRate((t) => s(t.category)).length === 0 ? <Empty text="No decided bids yet." /> : groupRate((t) => s(t.category)).map((g) => (
            <p key={g.name} className="flex justify-between py-1 text-sm"><span>{g.name}</span><span><strong>{g.rate}%</strong> <span className="text-[var(--dim)]">({g.w}W / {g.l}L)</span></span></p>
          ))}
        </Card>
        <Card>
          <SectionTitle>Department-wise Win Rate</SectionTitle>
          {groupRate((t) => s(t.department)).length === 0 ? <Empty text="No decided bids yet." /> : groupRate((t) => s(t.department)).map((g) => (
            <p key={g.name} className="flex justify-between py-1 text-sm"><span>{g.name}</span><span><strong>{g.rate}%</strong> <span className="text-[var(--dim)]">({g.w}W / {g.l}L)</span></span></p>
          ))}
        </Card>
      </div>
      <Card className="overflow-x-auto p-0">
        <div className="p-4 pb-0"><SectionTitle>Win / Loss Register</SectionTitle></div>
        {decided.length === 0 ? <div className="p-4"><Empty text="No tender results recorded yet. Record Won/Lost on a bid in Bid Management." /></div> : (
          <table className="w-full min-w-[760px] text-sm">
            <thead><tr className="border-b border-[var(--border)] bg-[var(--surface2)] text-left text-xs tracking-wide text-[var(--dim)] uppercase"><th className="px-4 py-3">Tender</th><th className="px-4 py-3">Tender Value</th><th className="px-4 py-3">Our Bid</th><th className="px-4 py-3">Competitor L1</th><th className="px-4 py-3">Position</th><th className="px-4 py-3">Award Value</th><th className="px-4 py-3">Result</th><th className="px-4 py-3">Reason</th></tr></thead>
            <tbody>
              {decided.map((x) => {
                const t = tenders.find((tt) => n(tt.id) === n(x.tenderId));
                return (
                  <tr key={n(x.id)} className="border-b border-[var(--border)]">
                    <td className="px-4 py-3 font-medium">{t ? `${s(t.tenderNo)} — ${s(t.title).slice(0, 30)}` : `#${n(x.tenderId)}`}</td>
                    <td className="px-4 py-3">{t ? inr(n(t.estValue)) : "—"}</td>
                    <td className="px-4 py-3">{inr(n(x.quotedExGst))}</td>
                    <td className="px-4 py-3">{n(x.competitorL1) > 0 ? inr(n(x.competitorL1)) : "Not recorded"}</td>
                    <td className="px-4 py-3">{s(x.position) || "—"}</td>
                    <td className="px-4 py-3">{n(x.awardValue) > 0 ? inr(n(x.awardValue)) : "—"}</td>
                    <td className="px-4 py-3"><Badge text={s(x.result)} color={s(x.result) === "Won" ? "var(--good)" : "var(--bad)"} /></td>
                    <td className="px-4 py-3 text-[var(--dim)]">{s(x.lossReason) || s(x.techRejection) || s(x.finRejection) || "—"}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </Card>
    </div>
  );
}

export function OrdersView({ data, canEdit, initialTender }: { data: State; canEdit: boolean; initialTender: number }) {
  const invalidate = useInvalidate();
  const tenders = asRows(data.tenders);
  const orders = asRows(data.orders);
  const expenses = asRows(data.expenses);
  const payments = asRows(data.payments);
  const bids = asRows(data.bids);
  const costings = asRows(data.costings);
  const [sel, setSel] = useState(0);
  const [conv, setConv] = useState({ tenderId: initialTender || 0, orderNo: "", awardValue: 0, estimatedCost: 0, pbgAmount: 0, retention: 0, warrantyObligations: "" });
  const [err, setErr] = useState("");
  const convMut = useMutation({
    mutationFn: async () => api.convertToOrder(conv),
    onSuccess: (r) => { invalidate(); setSel(r.id); },
    onError: (e) => setErr(e instanceof Error ? e.message : "Conversion failed."),
  });
  const orderMut = useMutation({
    mutationFn: async (o: Row) => api.saveOrder({ id: n(o.id), orderNo: s(o.orderNo), awardValue: n(o.awardValue), status: s(o.status), estimatedCost: n(o.estimatedCost), pbgAmount: n(o.pbgAmount), retention: n(o.retention), warrantyObligations: s(o.warrantyObligations), tdsDeducted: n(o.tdsDeducted), outputGst: n(o.outputGst), recoverableItc: n(o.recoverableItc), nonRecoverableGst: n(o.nonRecoverableGst) }),
    onSuccess: invalidate,
  });
  const wonTenders = tenders.filter((t) => (s(t.status) === "Won" || bids.some((x) => n(x.tenderId) === n(t.id) && s(x.result) === "Won")) && !orders.some((o) => n(o.tenderId) === n(t.id)));
  const order = orders.find((o) => n(o.id) === sel) ?? orders[0];
  return (
    <div className="space-y-4">
      <Card>
        <SectionTitle>Convert a Won Tender into an Order</SectionTitle>
        {wonTenders.length === 0 ? <p className="text-sm text-[var(--dim)]">No won tenders are waiting for conversion. Mark a bid as Won in Bid Management (or set a tender's status to Won) and it will appear here.</p> : (
          <>
            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
              <TenderPicker tenders={wonTenders} value={conv.tenderId} onChange={(id) => {
                const bid = bids.find((x) => n(x.tenderId) === id && s(x.result) === "Won");
                const c = costings.find((x) => n(x.tenderId) === id);
                const t = tenders.find((x) => n(x.id) === id);
                setConv({ ...conv, tenderId: id, awardValue: bid ? (n(bid.awardValue) || n(bid.quotedExGst)) : 0, estimatedCost: c ? Math.round(costingCalc(c).totalCost) : 0, pbgAmount: t ? n(t.pbgAmount) : 0, warrantyObligations: t ? s(t.warrantyPeriod) : "" });
              }} label="Won tender" />
              <Field label="Order / PO Number"><input aria-label="Order number" {...FIELDS.convertToOrder.orderNo} className={inputCls} value={conv.orderNo} onChange={(e) => setConv({ ...conv, orderNo: e.target.value })} /></Field>
              <NumField label="Awarded Contract Value (₹)" value={conv.awardValue} onChange={(v) => setConv({ ...conv, awardValue: v })} />
              <NumField label="Estimated Cost (₹)" value={conv.estimatedCost} onChange={(v) => setConv({ ...conv, estimatedCost: v })} />
              <NumField label="PBG Amount (₹)" value={conv.pbgAmount} onChange={(v) => setConv({ ...conv, pbgAmount: v })} />
              <NumField label="Retention Money (₹)" value={conv.retention} onChange={(v) => setConv({ ...conv, retention: v })} />
              <Field label="Warranty Obligations"><input aria-label="Warranty obligations" {...FIELDS.convertToOrder.warrantyObligations} className={inputCls} value={conv.warrantyObligations} onChange={(e) => setConv({ ...conv, warrantyObligations: e.target.value })} /></Field>
            </div>
            {err && <p className="mt-2 text-sm text-[var(--bad)]">{err}</p>}
            <button type="button" className={`${btnPrimary} mt-3`} disabled={!canEdit || conv.tenderId === 0 || convMut.isPending} onClick={() => convMut.mutate()}>Create Order Record</button>
          </>
        )}
      </Card>
      {orders.length === 0 ? <Empty text="No orders yet." /> : (
        <>
          <div className="flex flex-wrap gap-2">
            {orders.map((o) => {
              const t = tenders.find((x) => n(x.id) === n(o.tenderId));
              return <button key={n(o.id)} type="button" className={order && n(order.id) === n(o.id) ? btnPrimary : btnGhost} onClick={() => setSel(n(o.id))}>{s(o.orderNo) || s(t?.tenderNo) || `Order ${n(o.id)}`} · {inr(n(o.awardValue))}</button>;
            })}
          </div>
          {order && (() => {
            const t = tenders.find((x) => n(x.id) === n(order.tenderId));
            const oExp = expenses.filter((e) => n(e.orderId) === n(order.id));
            const oPay = payments.filter((p) => n(p.orderId) === n(order.id));
            const actualCost = oExp.reduce((a, e) => a + n(e.amount), 0);
            const invoiced = oPay.filter((p) => s(p.kind) === "Invoice").reduce((a, p) => a + n(p.amount), 0);
            const received = oPay.filter((p) => s(p.kind) === "Payment").reduce((a, p) => a + n(p.amount), 0);
            const actualProfit = n(order.awardValue) - actualCost;
            return (
              <div className="space-y-4">
                <div className="grid grid-cols-2 gap-3 lg:grid-cols-4">
                  <Kpi label="Awarded Contract Value" value={inr(n(order.awardValue))} />
                  <Kpi label="Estimated Profit" value={inr(n(order.estimatedProfit))} sub={`est. cost ${inr(n(order.estimatedCost))}`} />
                  <Kpi label="Actual Project Cost" value={inr(actualCost)} />
                  <Kpi label="Actual Net Profit" value={inr(actualProfit)} accent={actualProfit >= 0 ? "var(--good)" : "var(--bad)"} sub={`variance vs estimate: ${inr(actualProfit - n(order.estimatedProfit))}`} />
                  <Kpi label="Actual Margin" value={`${n(order.awardValue) > 0 ? ((actualProfit / n(order.awardValue)) * 100).toFixed(1) : "0"}%`} />
                  <Kpi label="Invoiced" value={inr(invoiced)} />
                  <Kpi label="Payments Received" value={inr(received)} accent="var(--good)" />
                  <Kpi label="Outstanding Receivables" value={inr(invoiced - received)} accent="var(--warn)" sub={`retention held: ${inr(n(order.retention))}`} />
                </div>
                <Card>
                  <SectionTitle>Order Settings</SectionTitle>
                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
                    <Field label="Status">
                      <select aria-label="Order status" className={inputCls} value={s(order.status)} disabled={!canEdit} onChange={(e) => orderMut.mutate({ ...order, status: e.target.value })}>
                        {["Active", "Work in Progress", "Completed", "On Hold"].map((x) => <option key={x} value={x}>{x}</option>)}
                      </select>
                    </Field>
                    <div><p className="text-xs font-semibold tracking-wide text-[var(--dim)] uppercase">Tender</p><p className="mt-1 text-sm">{t ? `${s(t.tenderNo)} — ${s(t.title)}` : "—"}</p></div>
                    <div><p className="text-xs font-semibold tracking-wide text-[var(--dim)] uppercase">PBG / Warranty</p><p className="mt-1 text-sm">PBG {inr(n(order.pbgAmount))} · {s(order.warrantyObligations) || "No warranty note"}</p></div>
                  </div>
                </Card>
                <OrderPnL data={data} order={order} canEdit={canEdit} />
                <OrderMoneyTables data={data} canEdit={canEdit} orderId={n(order.id)} />
              </div>
            );
          })()}
        </>
      )}
    </div>
  );
}

export function OrderMoneyTables({ data, canEdit, orderId }: { data: State; canEdit: boolean; orderId: number }) {
  const invalidate = useInvalidate();
  const expenses = asRows(data.expenses).filter((e) => n(e.orderId) === orderId);
  const payments = asRows(data.payments).filter((p) => n(p.orderId) === orderId);
  const [exp, setExp] = useState({ category: "Material Purchase", description: "", amount: 0, expenseDate: "" });
  const [pay, setPay] = useState({ kind: "Invoice", refNo: "", amount: 0, payDate: "", remarks: "" });
  const [err, setErr] = useState("");
  const expMut = useMutation({ mutationFn: async () => api.saveExpense({ orderId, ...exp }), onSuccess: () => { invalidate(); setExp({ category: "Material Purchase", description: "", amount: 0, expenseDate: "" }); }, onError: (e) => setErr(e instanceof Error ? e.message : "Failed.") });
  const delExpMut = useMutation({ mutationFn: async (id: number) => api.deleteExpense({ id }), onSuccess: invalidate });
  const payMut = useMutation({ mutationFn: async () => api.savePayment({ orderId, ...pay }), onSuccess: () => { invalidate(); setPay({ kind: "Invoice", refNo: "", amount: 0, payDate: "", remarks: "" }); }, onError: (e) => setErr(e instanceof Error ? e.message : "Failed.") });
  const delPayMut = useMutation({ mutationFn: async (id: number) => api.deletePayment({ id }), onSuccess: invalidate });
  const EXP_CATS = ["Material Purchase", "Labour", "Installation", "Transportation", "Subcontractor", "Bank Charges", "Finance / Interest", "Warranty", "AMC", "Admin", "Other Expense"];
  return (
    <div className="grid grid-cols-1 gap-4 xl:grid-cols-2">
      <Card>
        <SectionTitle>Actual Expenses ({inr(expenses.reduce((a, e) => a + n(e.amount), 0))})</SectionTitle>
        <div className="mb-3 grid grid-cols-2 gap-2">
          <Field label="Category"><select aria-label="Expense category" className={inputCls} value={exp.category} onChange={(e) => setExp({ ...exp, category: e.target.value })}>{EXP_CATS.map((c) => <option key={c} value={c}>{c}</option>)}</select></Field>
          <NumField label="Amount (₹)" value={exp.amount} onChange={(v) => setExp({ ...exp, amount: v })} />
          <Field label="Description"><input aria-label="Expense description" {...FIELDS.saveExpense.description} className={inputCls} value={exp.description} onChange={(e) => setExp({ ...exp, description: e.target.value })} placeholder="Vendor / invoice ref" /></Field>
          <Field label="Date"><input aria-label="Expense date" type="date" className={inputCls} value={exp.expenseDate} onChange={(e) => setExp({ ...exp, expenseDate: e.target.value })} /></Field>
        </div>
        <button type="button" className={btnPrimary} disabled={!canEdit || exp.amount <= 0 || expMut.isPending} onClick={() => expMut.mutate()}>Add Expense</button>
        {err && <p className="mt-2 text-sm text-[var(--bad)]">{err}</p>}
        <ul className="mt-3 divide-y divide-[var(--border)]">
          {expenses.map((e) => (
            <li key={n(e.id)} className="flex items-center justify-between gap-2 py-2 text-sm">
              <span>{s(e.category)} — {s(e.description) || "—"} <span className="text-xs text-[var(--dim)]">{fmtDate(s(e.expenseDate))}</span></span>
              <span className="flex items-center gap-2"><strong>{inr(n(e.amount))}</strong>{canEdit && <button type="button" aria-label="Delete expense" className="text-[var(--bad)] underline" onClick={() => delExpMut.mutate(n(e.id))}>Delete</button>}</span>
            </li>
          ))}
          {expenses.length === 0 && <li className="py-2 text-sm text-[var(--dim)]">No expenses recorded for this order.</li>}
        </ul>
      </Card>
      <Card>
        <SectionTitle>Invoices & Payments Received</SectionTitle>
        <div className="mb-3 grid grid-cols-2 gap-2">
          <Field label="Type"><select aria-label="Entry type" className={inputCls} value={pay.kind} onChange={(e) => setPay({ ...pay, kind: e.target.value })}><option value="Invoice">Invoice Raised</option><option value="Payment">Payment Received</option></select></Field>
          <NumField label="Amount (₹)" value={pay.amount} onChange={(v) => setPay({ ...pay, amount: v })} />
          <Field label="Invoice / Ref No."><input aria-label="Invoice reference" {...FIELDS.savePayment.refNo} className={inputCls} value={pay.refNo} onChange={(e) => setPay({ ...pay, refNo: e.target.value })} /></Field>
          <Field label="Date"><input aria-label="Payment date" type="date" className={inputCls} value={pay.payDate} onChange={(e) => setPay({ ...pay, payDate: e.target.value })} /></Field>
        </div>
        <button type="button" className={btnPrimary} disabled={!canEdit || pay.amount <= 0 || payMut.isPending} onClick={() => payMut.mutate()}>Add Entry</button>
        <ul className="mt-3 divide-y divide-[var(--border)]">
          {payments.map((p) => (
            <li key={n(p.id)} className="flex items-center justify-between gap-2 py-2 text-sm">
              <span><Badge text={s(p.kind)} color={s(p.kind) === "Payment" ? "var(--good)" : "var(--accent)"} /> {s(p.refNo) || "—"} <span className="text-xs text-[var(--dim)]">{fmtDate(s(p.payDate))}</span></span>
              <span className="flex items-center gap-2"><strong>{inr(n(p.amount))}</strong>{canEdit && <button type="button" aria-label="Delete payment entry" className="text-[var(--bad)] underline" onClick={() => delPayMut.mutate(n(p.id))}>Delete</button>}</span>
            </li>
          ))}
          {payments.length === 0 && <li className="py-2 text-sm text-[var(--dim)]">No invoices or payments recorded for this order.</li>}
        </ul>
      </Card>
    </div>
  );
}

export function ExpensesView({ data, canEdit }: { data: State; canEdit: boolean }) {
  const orders = asRows(data.orders);
  const tenders = asRows(data.tenders);
  const [oid, setOid] = useState(0);
  const order = orders.find((o) => n(o.id) === oid) ?? orders[0];
  if (orders.length === 0) return <Empty text="No orders yet. Convert a won tender into an order first — expenses and payments are tracked per order." />;
  return (
    <div className="space-y-4">
      <Card>
        <Field label="Select order">
          <select aria-label="Select order" className={inputCls} value={order ? n(order.id) : ""} onChange={(e) => setOid(Number(e.target.value))}>
            {orders.map((o) => { const t = tenders.find((x) => n(x.id) === n(o.tenderId)); return <option key={n(o.id)} value={n(o.id)}>{s(o.orderNo) || s(t?.tenderNo)} — award {inr(n(o.awardValue))}</option>; })}
          </select>
        </Field>
      </Card>
      {order && <OrderMoneyTables data={data} canEdit={canEdit} orderId={n(order.id)} />}
    </div>
  );
}

export function ReportsView({ data }: { data: State }) {
  const tenders = asRows(data.tenders);
  const bids = asRows(data.bids);
  const costings = asRows(data.costings);
  const securities = asRows(data.securities);
  const orders = asRows(data.orders);
  const expenses = asRows(data.expenses);
  const payments = asRows(data.payments);
  const boq = asRows(data.boqItems);
  const profile = (data.profile as unknown as Row | null) ?? null;
  const [report, setReport] = useState("register");
  const tenderName = (id: number) => { const t = tenders.find((x) => n(x.id) === id); return t ? `${s(t.tenderNo)} — ${s(t.title)}` : `#${id}`; };
  const costingBy = new Map(costings.map((c) => [n(c.tenderId), costingCalc(c)]));
  let cols: [string, string][] = [];
  let rows: Row[] = [];
  if (report === "register") {
    cols = [["tenderNo", "Bid Number"], ["title", "Title"], ["department", "Department"], ["category", "Category"], ["estValue", "Est. Value (₹)"], ["emdAmount", "EMD (₹)"], ["deadlineFmt", "Deadline"], ["status", "Status"]];
    rows = tenders.map((t) => ({ ...t, deadlineFmt: fmtDate(s(t.deadline)) }));
  } else if (report === "eligibility") {
    cols = [["tender", "Tender"], ["verdict", "Verdict"], ["pct", "Verifiable % Passed"], ["failed", "Failed Conditions"], ["verify", "Needs Verification"]];
    rows = tenders.map((t) => { const e = eligibilityChecks(t, profile); return { tender: tenderName(n(t.id)), verdict: e.verdict, pct: e.pct, failed: e.checks.filter((c) => c.verdict === "Fail").map((c) => c.label).join("; "), verify: e.checks.filter((c) => c.verdict === "Verify").map((c) => c.label).join("; ") }; });
  } else if (report === "bids") {
    cols = [["tender", "Tender"], ["submissionDateFmt", "Submitted"], ["quotedExGst", "Quoted ex-GST (₹)"], ["totalBid", "Total incl. GST (₹)"], ["approvalStage", "Stage"], ["result", "Result"]];
    rows = bids.map((x) => ({ tender: tenderName(n(x.tenderId)), submissionDateFmt: fmtDate(s(x.submissionDate)), quotedExGst: n(x.quotedExGst), totalBid: Math.round(n(x.quotedExGst) * (1 + n(x.gstRate) / 100)), approvalStage: s(x.approvalStage), result: s(x.result) }));
  } else if (report === "boq") {
    cols = [["tender", "Tender"], ["itemNo", "Item"], ["description", "Description"], ["qty", "Qty"], ["unit", "Unit"], ["landedUnit", "Landed/Unit (₹)"], ["landedTotal", "Landed Total (₹)"]];
    rows = boq.map((i) => ({ tender: tenderName(n(i.tenderId)), itemNo: s(i.itemNo), description: s(i.description), qty: n(i.qty), unit: s(i.unit), landedUnit: boqLandedUnit(i), landedTotal: boqLandedUnit(i) * n(i.qty) }));
  } else if (report === "profit") {
    cols = [["tender", "Tender"], ["quote", "Quote ex-GST (₹)"], ["cost", "Est. Cost (₹)"], ["netProfit", "Est. Net Profit (₹)"], ["margin", "Margin %"], ["actualProfit", "Actual Profit (₹)"]];
    rows = tenders.filter((t) => costingBy.has(n(t.id))).map((t) => {
      const c = costingBy.get(n(t.id)); const o = orders.find((x) => n(x.tenderId) === n(t.id));
      const actual = o ? n(o.awardValue) - expenses.filter((e) => n(e.orderId) === n(o.id)).reduce((a, e) => a + n(e.amount), 0) : 0;
      const cc = costings.find((x) => n(x.tenderId) === n(t.id));
      return { tender: tenderName(n(t.id)), quote: cc ? n(cc.sellingExGst) : 0, cost: Math.round(c?.totalCost ?? 0), netProfit: Math.round(c?.netProfit ?? 0), margin: (c?.margin ?? 0).toFixed(1), actualProfit: o ? actual : "No order" };
    });
  } else if (report === "emd" || report === "pbg") {
    const kind = report === "emd" ? "EMD" : "PBG";
    cols = [["tender", "Tender"], ["amount", "Amount (₹)"], ["mode", "Mode"], ["reference", "Reference"], ["expiryFmt", "Expiry"], ["status", "Status"]];
    rows = securities.filter((x) => s(x.kind) === kind).map((x) => ({ tender: tenderName(n(x.tenderId)), amount: n(x.amount), mode: s(x.mode), reference: s(x.reference), expiryFmt: fmtDate(s(x.expiryDate)), status: s(x.status) }));
  } else if (report === "winloss") {
    cols = [["tender", "Tender"], ["quotedExGst", "Our Bid (₹)"], ["competitorL1", "Competitor L1 (₹)"], ["position", "Position"], ["awardValue", "Award (₹)"], ["result", "Result"], ["lossReason", "Loss / Rejection Reason"]];
    rows = bids.filter((x) => s(x.result) !== "Pending").map((x) => ({ tender: tenderName(n(x.tenderId)), quotedExGst: n(x.quotedExGst), competitorL1: n(x.competitorL1) || "Not recorded", position: s(x.position), awardValue: n(x.awardValue), result: s(x.result), lossReason: s(x.lossReason) || s(x.techRejection) || s(x.finRejection) }));
  } else if (report === "dept" || report === "category") {
    cols = [["group", report === "dept" ? "Department" : "Category"], ["count", "Tenders"], ["value", "Total Value (₹)"], ["won", "Won"], ["lost", "Lost"]];
    const map = new Map<string, Row>();
    for (const t of tenders) {
      const k = (report === "dept" ? s(t.department) : s(t.category)) || "—";
      const cur = map.get(k) ?? { group: k, count: 0, value: 0, won: 0, lost: 0 };
      cur.count = n(cur.count) + 1; cur.value = n(cur.value) + n(t.estValue);
      if (s(t.status) === "Won") cur.won = n(cur.won) + 1;
      if (s(t.status) === "Lost") cur.lost = n(cur.lost) + 1;
      map.set(k, cur);
    }
    rows = [...map.values()];
  } else if (report === "outstanding") {
    cols = [["order", "Order / Tender"], ["award", "Award Value (₹)"], ["invoiced", "Invoiced (₹)"], ["received", "Received (₹)"], ["outstanding", "Outstanding (₹)"], ["retention", "Retention (₹)"]];
    rows = orders.map((o) => {
      const inv = payments.filter((p) => n(p.orderId) === n(o.id) && s(p.kind) === "Invoice").reduce((a, p) => a + n(p.amount), 0);
      const rec = payments.filter((p) => n(p.orderId) === n(o.id) && s(p.kind) === "Payment").reduce((a, p) => a + n(p.amount), 0);
      return { order: `${s(o.orderNo) || "Order"} · ${tenderName(n(o.tenderId))}`, award: n(o.awardValue), invoiced: inv, received: rec, outstanding: inv - rec, retention: n(o.retention) };
    });
  } else if (report === "monthly") {
    cols = [["month", "Month"], ["tenders", "Tenders Added"], ["bidValue", "Bid Value ex-GST (₹)"], ["won", "Won"], ["lost", "Lost"]];
    const now = new Date();
    rows = [];
    for (let i = 11; i >= 0; i--) {
      const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
      const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
      rows.push({
        month: d.toLocaleDateString("en-IN", { month: "long", year: "numeric" }),
        tenders: tenders.filter((t) => s(t.createdAt).slice(0, 7) === key).length,
        bidValue: bids.filter((x) => s(x.createdAt).slice(0, 7) === key).reduce((a, x) => a + n(x.quotedExGst), 0),
        won: tenders.filter((t) => s(t.createdAt).slice(0, 7) === key && s(t.status) === "Won").length,
        lost: tenders.filter((t) => s(t.createdAt).slice(0, 7) === key && s(t.status) === "Lost").length,
      });
    }
  }
  const REPORTS: [string, string][] = [
    ["register", "Complete Tender Register"], ["eligibility", "Tender Eligibility Report"], ["bids", "Bid Submission Report"],
    ["boq", "BOQ Costing Report"], ["profit", "Tender-wise Profit Report (Est. vs Actual)"], ["monthly", "Monthly Performance Report"],
    ["emd", "EMD Tracking Report"], ["pbg", "PBG Tracking Report"], ["winloss", "Win / Loss Report"],
    ["dept", "Department-wise Performance"], ["category", "Category-wise Performance"], ["outstanding", "Outstanding Payment Report"],
  ];
  const title = REPORTS.find((r) => r[0] === report)?.[1] ?? "Report";
  return (
    <div className="space-y-4">
      <Card>
        <div className="flex flex-wrap items-end gap-3">
          <div className="min-w-56 flex-1">
            <Field label="Report">
              <select aria-label="Choose report" className={inputCls} value={report} onChange={(e) => setReport(e.target.value)}>{REPORTS.map(([k, label]) => <option key={k} value={k}>{label}</option>)}</select>
            </Field>
          </div>
          <button type="button" className={btnPrimary} onClick={() => downloadFile(`${title.replace(/\s+/g, "-")}.csv`, toCsv(rows, cols), "text/csv")}>Download CSV</button>
          <button type="button" className={btnGhost} onClick={() => downloadFile(`${title.replace(/\s+/g, "-")}.xls`, toExcelHtml(rows, cols, `SAC INDIA — ${title}`), "application/vnd.ms-excel")}>Download Excel</button>
        </div>
        <p className="mt-2 text-xs text-[var(--dim)]">Generated live from stored records on {fmtDate(new Date().toISOString().slice(0, 10))}. For a PDF copy, download the Excel/CSV file or print this page from your browser.</p>
      </Card>
      <Card className="overflow-x-auto p-0">
        <div className="p-4 pb-2">
          <h2 className="font-display text-lg font-bold text-[var(--navy)]">SAC INDIA — {title}</h2>
          <p className="text-xs text-[var(--dim)]">Secure Automation Consultants · Jaipur, Rajasthan · {rows.length} row(s)</p>
        </div>
        {rows.length === 0 ? <div className="p-4"><Empty text="No records for this report yet." /></div> : (
          <table className="w-full min-w-[680px] text-sm">
            <thead><tr className="border-y border-[var(--border)] bg-[var(--surface2)] text-left text-xs tracking-wide text-[var(--dim)] uppercase">{cols.map((c) => <th key={c[0]} className="px-4 py-2.5">{c[1]}</th>)}</tr></thead>
            <tbody>{rows.map((r, i) => <tr key={i} className="border-b border-[var(--border)]">{cols.map((c) => <td key={c[0]} className="px-4 py-2">{typeof r[c[0]] === "number" && c[1].includes("(₹)") ? inr(n(r[c[0]])) : s(r[c[0]]) || "—"}</td>)}</tr>)}</tbody>
          </table>
        )}
      </Card>
    </div>
  );
}

export function AssistantView() {
  const [q, setQ] = useState("");
  const [history, setHistory] = useState<{ who: "user" | "ai"; text: string }[]>([]);
  const [busy, setBusy] = useState(false);
  const [askErr, setAskErr] = useState("");
  const suggestions = [
    "Show all tenders closing this week", "Which tenders are eligible for SAC?", "Show tenders with the highest estimated profit",
    "Which tenders have pending EMD?", "Show all tenders we have won", "Compare estimated and actual profit",
    "Which BOQ items have the highest cost?", "Show tenders with low profit margins", "What is our total EMD and PBG blocked?",
  ];
  async function ask(question: string) {
    if (busy) return;
    if (question.trim().length < 2) { setAskErr("Please type a question first — for example, one of the suggestions above."); return; }
    setAskErr("");
    setHistory((h) => [...h, { who: "user", text: question }]);
    setQ(""); setBusy(true);
    try {
      const res = await api.assistantQuery({ question });
      setHistory((h) => [...h, { who: "ai", text: res.answer }]);
    } catch (e) {
      setHistory((h) => [...h, { who: "ai", text: e instanceof Error ? `Could not answer: ${e.message}` : "Could not answer that question." }]);
    } finally { setBusy(false); }
  }
  return (
    <div className="space-y-4">
      <Card>
        <SectionTitle>AI Tender Assistant</SectionTitle>
        <p className="mb-3 text-sm text-[var(--dim)]">Answers come only from your stored tender, bid, costing, document and order records. If something is not in the records, the assistant says so instead of inventing it.</p>
        <div className="mb-3 flex flex-wrap gap-2">
          {suggestions.map((sg) => <button key={sg} type="button" className={btnGhost} onClick={() => void ask(sg)}>{sg}</button>)}
        </div>
        <div className="space-y-3">
          {history.length === 0 && <Empty text="Ask a question about your tenders, bids, profit, documents or deadlines." />}
          {history.map((m, i) => (
            <div key={i} className={`max-w-[92%] rounded-[var(--radius)] px-4 py-3 text-sm whitespace-pre-wrap ${m.who === "user" ? "ml-auto bg-[var(--accent)] text-white" : "border border-[var(--border)] bg-[var(--surface2)] text-[var(--text)]"}`}>{m.text}</div>
          ))}
          {busy && <p className="text-sm text-[var(--dim)]">Reading your stored records…</p>}
        </div>
        <form className="mt-4 flex gap-2" onSubmit={(e: FormEvent) => { e.preventDefault(); void ask(q); }}>
          <input aria-label="Ask the AI Tender Assistant" {...FIELDS.assistantQuery.question} className={inputCls} value={q} onChange={(e) => setQ(e.target.value)} placeholder="e.g. Calculate profit if we bid at ₹50 lakh for the CCTV tender" />
          <button type="submit" className={btnPrimary} disabled={busy}>Ask</button>
        </form>
        {askErr && <p className="mt-2 text-sm text-[var(--warn)]">{askErr}</p>}
      </Card>
    </div>
  );
}

const ROLE_PERMS: [string, string][] = [
  ["Super Admin", "Full access to every module, users, settings and financial data."],
  ["Management", "Full dashboard, bid approvals, reports and complete financial visibility."],
  ["Tender Manager", "Tender creation, review, eligibility, costing and bid management."],
  ["Tender Executive", "Upload documents, update tender records and prepare bids."],
  ["Accounts / Finance", "Financial entries, expenses, payments, EMD/PBG and profit reporting."],
  ["Viewer", "Read-only access across the ERP."],
];
export function UsersView({ data, currentRole }: { data: State; currentRole: string }) {
  const invalidate = useInvalidate();
  const users = asRows(data.users);
  const [form, setForm] = useState({ name: "", email: "", role: "Tender Executive" });
  const [err, setErr] = useState("");
  const saveMut = useMutation({
    mutationFn: async () => api.saveUser({ ...form, active: 1 }),
    onSuccess: () => { invalidate(); setForm({ name: "", email: "", role: "Tender Executive" }); },
    onError: (e) => setErr(e instanceof Error ? e.message : "Save failed."),
  });
  const delMut = useMutation({ mutationFn: async (id: number) => api.deleteUser({ id }), onSuccess: invalidate });
  const toggleMut = useMutation({ mutationFn: async (u: Row) => api.saveUser({ id: n(u.id), name: s(u.name), email: s(u.email), role: s(u.role), active: b(u.active) ? 0 : 1 }), onSuccess: invalidate });
  const isAdmin = currentRole === "Super Admin" || currentRole === "Management";
  return (
    <div className="space-y-4">
      <Card>
        <SectionTitle>Roles & Permissions</SectionTitle>
        <div className="grid grid-cols-1 gap-2 sm:grid-cols-2 lg:grid-cols-3">
          {ROLE_PERMS.map(([r, d]) => <div key={r} className="rounded-lg bg-[var(--surface2)] p-3"><p className="font-display text-sm font-bold text-[var(--navy)]">{r}</p><p className="mt-0.5 text-xs text-[var(--dim)]">{d}</p></div>)}
        </div>
        <p className="mt-3 text-xs text-[var(--dim)]">Use the role switcher in the top bar to preview the ERP as any role. Viewer is enforced read-only in this interface. The active role for this session: <strong>{currentRole}</strong>. Individual sign-in accounts are managed by the Muse workspace; user records below control who is authorised to work in each role.</p>
      </Card>
      <Card>
        <SectionTitle>Add User</SectionTitle>
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
          <Field label="Full Name *"><input aria-label="User name" {...FIELDS.saveUser.name} className={inputCls} value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} /></Field>
          <Field label="Email"><input aria-label="User email" {...FIELDS.saveUser.email} className={inputCls} value={form.email} onChange={(e) => setForm({ ...form, email: e.target.value })} /></Field>
          <Field label="Role"><select aria-label="User role" className={inputCls} value={form.role} onChange={(e) => setForm({ ...form, role: e.target.value })}>{ROLES.map((r) => <option key={r} value={r}>{r}</option>)}</select></Field>
        </div>
        {err && <p className="mt-2 text-sm text-[var(--bad)]">{err}</p>}
        <button type="button" className={`${btnPrimary} mt-3`} disabled={!isAdmin || !form.name.trim() || saveMut.isPending} onClick={() => saveMut.mutate()}>Add User</button>
        {!isAdmin && <p className="mt-2 text-xs text-[var(--warn)]">Only Super Admin / Management roles can manage users. Switch role in the top bar to preview.</p>}
      </Card>
      <Card>
        <SectionTitle>Users ({users.length})</SectionTitle>
        {users.length === 0 ? <Empty text="No user records yet." /> : users.map((u) => (
          <div key={n(u.id)} className="flex flex-wrap items-center justify-between gap-2 border-b border-[var(--border)] py-2.5">
            <span className="text-sm"><strong>{s(u.name)}</strong> <span className="text-[var(--dim)]">{s(u.email)}</span></span>
            <span className="flex items-center gap-2">
              <Badge text={s(u.role)} /><Badge text={b(u.active) ? "Active" : "Inactive"} color={b(u.active) ? "var(--good)" : "var(--bad)"} />
              {isAdmin && <button type="button" className={btnGhost} onClick={() => toggleMut.mutate(u)}>{b(u.active) ? "Deactivate" : "Activate"}</button>}
              {isAdmin && <button type="button" className={btnDanger} onClick={() => delMut.mutate(n(u.id))}>Remove</button>}
            </span>
          </div>
        ))}
      </Card>
      <Card>
        <SectionTitle>Audit Trail — Activity History</SectionTitle>
        {asRows(data.audit).length === 0 ? <Empty text="No activity recorded yet. Tender, bid, costing, document and financial changes are logged here automatically." /> : (
          <ul className="divide-y divide-[var(--border)]">
            {asRows(data.audit).slice(0, 40).map((a) => (
              <li key={n(a.id)} className="flex flex-wrap justify-between gap-2 py-2 text-sm">
                <span><strong>{s(a.action)}</strong> <span className="text-[var(--dim)]">· {s(a.entity)} · {s(a.detail)}</span></span>
                <span className="text-xs text-[var(--dim)]">{fmtDate(s(a.createdAt).slice(0, 10))} {s(a.createdAt).slice(11, 16)}</span>
              </li>
            ))}
          </ul>
        )}
      </Card>
    </div>
  );
}

export function SettingsView({ data, canEdit, currentRole }: { data: State; canEdit: boolean; currentRole: string }) {
  const invalidate = useInvalidate();
  const p = (data.profile as unknown as Row | null) ?? {};
  const [form, setForm] = useState<Record<string, string | number> | null>(null);
  const f: Record<string, string | number> = form ?? {
    name: s(p.name), address: s(p.address), phone: s(p.phone), email: s(p.email), website: s(p.website),
    gstin: s(p.gstin), pan: s(p.pan), msmeStatus: s(p.msmeStatus), udyam: s(p.udyam),
    annualTurnover: n(p.annualTurnover), yearsExperience: n(p.yearsExperience), similarProjects: n(p.similarProjects),
    certifications: s(p.certifications), oemAuthorizations: s(p.oemAuthorizations),
    defaultGstRate: n(p.defaultGstRate) || 18, notifyEmail: s(p.notifyEmail), emailReminders: n(p.emailReminders),
  };
  const set = (k: string, v: string | number) => setForm({ ...f, [k]: v });
  const [msg, setMsg] = useState("");
  const saveMut = useMutation({
    mutationFn: async () => api.saveProfile({
      name: s(f.name), address: s(f.address), phone: s(f.phone), email: s(f.email), website: s(f.website),
      gstin: s(f.gstin), pan: s(f.pan), msmeStatus: s(f.msmeStatus), udyam: s(f.udyam),
      annualTurnover: n(f.annualTurnover), yearsExperience: n(f.yearsExperience), similarProjects: Math.round(n(f.similarProjects)),
      certifications: s(f.certifications), oemAuthorizations: s(f.oemAuthorizations),
      defaultGstRate: n(f.defaultGstRate), notifyEmail: s(f.notifyEmail), emailReminders: n(f.emailReminders),
    }),
    onSuccess: () => { invalidate(); setMsg("Company profile saved. Eligibility checks now use these values."); },
    onError: (e) => setMsg(e instanceof Error ? e.message : "Save failed."),
  });
  return (
    <div className="space-y-4">
      <Card>
        <SectionTitle>Company Profile — Secure Automation Consultants (SAC India)</SectionTitle>
        <p className="mb-3 text-sm text-[var(--dim)]">These values power the eligibility checker. Contact details are prefilled from SAC India's public website; statutory and financial values (GSTIN, PAN, turnover, certifications) must be entered by you — they are never guessed. Since 2010 · Building Security, Management & Automation · Jaipur.</p>
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
          <Field label="Company Name *"><input aria-label="Company name" {...FIELDS.saveProfile.name} className={inputCls} value={s(f.name)} onChange={(e) => set("name", e.target.value)} /></Field>
          <Field label="Phone"><input aria-label="Company phone" {...FIELDS.saveProfile.phone} className={inputCls} value={s(f.phone)} onChange={(e) => set("phone", e.target.value)} /></Field>
          <Field label="Email"><input aria-label="Company email" {...FIELDS.saveProfile.email} className={inputCls} value={s(f.email)} onChange={(e) => set("email", e.target.value)} /></Field>
          <Field label="Website"><input aria-label="Company website" {...FIELDS.saveProfile.website} className={inputCls} value={s(f.website)} onChange={(e) => set("website", e.target.value)} /></Field>
          <Field label="GSTIN"><input aria-label="GSTIN" {...FIELDS.saveProfile.gstin} className={inputCls} value={s(f.gstin)} onChange={(e) => set("gstin", e.target.value)} placeholder="Enter SAC India's GSTIN" /></Field>
          <Field label="PAN"><input aria-label="PAN" {...FIELDS.saveProfile.pan} className={inputCls} value={s(f.pan)} onChange={(e) => set("pan", e.target.value)} placeholder="Enter company PAN" /></Field>
          <Field label="MSME Status"><input aria-label="MSME status" {...FIELDS.saveProfile.msmeStatus} className={inputCls} value={s(f.msmeStatus)} onChange={(e) => set("msmeStatus", e.target.value)} placeholder="e.g. Micro / Small / Medium / Not registered" /></Field>
          <Field label="Udyam Registration No."><input aria-label="Udyam number" {...FIELDS.saveProfile.udyam} className={inputCls} value={s(f.udyam)} onChange={(e) => set("udyam", e.target.value)} /></Field>
          <NumField label="Annual Turnover (₹)" value={n(f.annualTurnover)} onChange={(v) => set("annualTurnover", v)} />
          <NumField label="Years of Experience" value={n(f.yearsExperience)} onChange={(v) => set("yearsExperience", v)} />
          <NumField label="Similar Projects Completed" value={n(f.similarProjects)} onChange={(v) => set("similarProjects", v)} />
          <NumField label="Default GST Rate (%)" value={n(f.defaultGstRate)} onChange={(v) => set("defaultGstRate", v)} />
          <Field label="Certifications Held (comma-separated)"><input aria-label="Certifications held" {...FIELDS.saveProfile.certifications} className={inputCls} value={s(f.certifications)} onChange={(e) => set("certifications", e.target.value)} placeholder="e.g. ISO 9001, ISO 27001" /></Field>
          <Field label="OEM Authorizations (comma-separated)"><input aria-label="OEM authorizations" {...FIELDS.saveProfile.oemAuthorizations} className={inputCls} value={s(f.oemAuthorizations)} onChange={(e) => set("oemAuthorizations", e.target.value)} placeholder="e.g. Hikvision, Honeywell" /></Field>
          <Field label="Address"><input aria-label="Company address" {...FIELDS.saveProfile.address} className={inputCls} value={s(f.address)} onChange={(e) => set("address", e.target.value)} /></Field>
        </div>
        {msg && <p className="mt-3 rounded-lg bg-[var(--accent-soft)] px-3 py-2 text-sm text-[var(--navy)]">{msg}</p>}
        <button type="button" className={`${btnPrimary} mt-4`} disabled={!canEdit || !s(f.name).trim() || saveMut.isPending} onClick={() => saveMut.mutate()}>Save Company Profile</button>
      </Card>
      <BusinessRulesForm data={data} isSuperAdmin={currentRole === "Super Admin"} />
      <Card>
        <SectionTitle>Notifications & Integrations</SectionTitle>
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <Field label="Reminder Email Address"><input aria-label="Reminder email" {...FIELDS.saveProfile.notifyEmail} className={inputCls} value={s(f.notifyEmail)} onChange={(e) => set("notifyEmail", e.target.value)} placeholder="Where deadline reminders should go" /></Field>
          <Field label="Email Reminders">
            <select aria-label="Email reminders on or off" className={inputCls} value={n(f.emailReminders)} onChange={(e) => set("emailReminders", Number(e.target.value))}>
              <option value={0}>Off — in-app calendar only</option><option value={1}>On — preference saved</option>
            </select>
          </Field>
        </div>
        <button type="button" className={`${btnGhost} mt-3`} disabled={!canEdit || saveMut.isPending} onClick={() => saveMut.mutate()}>Save Notification Settings</button>
        <div className="mt-4 space-y-2 text-sm text-[var(--dim)]">
          <p><strong className="text-[var(--text)]">In-app reminders:</strong> Active — the Tender Calendar and Dashboard surface deadlines at 7 / 3 / 1 / 0 days from your stored records.</p>
          <p><strong className="text-[var(--text)]">Email delivery:</strong> No email sending service is connected to this ERP, so email reminders are a saved preference only — emails are not sent until an email service is connected. This is stated plainly rather than simulated.</p>
          <p><strong className="text-[var(--text)]">GeM Portal:</strong> No direct GeM API or login integration exists. Tender documents are downloaded from GeM manually and uploaded here; bids are recorded manually after submission on GeM. GeM passwords are never stored. The data model keeps tender source fields separate so an authorised GeM integration can be added later without rebuilding.</p>
          <p><strong className="text-[var(--text)]">AI extraction:</strong> Runs on this platform's built-in AI over the text of documents you upload — no external API key is required or stored.</p>
          <p><strong className="text-[var(--text)]">Data & backups:</strong> All records live in this ERP's own database; use Reports to export CSV/Excel snapshots at any time.</p>
        </div>
      </Card>
    </div>
  );
}

/* ================= APP SHELL — LEFT-SIDE TAB NAVIGATION =================
   Every module is its own tab in a vertical tab rail on the LEFT side of
   the screen, all visible together: Dashboard (upload + KPIs + automatic
   verdicts), All Tenders, Decision, Eligibility, Documents, BOQ, Costing,
   Bids, EMD & PBG, Calendar, Results, Orders, Expenses, Finance, Reports,
   AI Assistant, Users and Settings & Rules. On desktop the rail is a
   sticky sidebar; on phone it opens as a drawer from the header menu
   button. Only the active tab's module is shown. In-app "navigation"
   (go / goModule) switches to the matching tab. Opening a tender shows
   its full profile in place of the tabs, with a Back button. */
const ROLE_EDIT: Record<string, boolean> = {
  "Super Admin": true, "Management": true, "Tender Manager": true, "Tender Executive": true, "Accounts / Finance": true, "Viewer": false,
};

interface TabDef { id: string; icon: LucideIcon; label: string; sub: string; group: string }
const TABS: TabDef[] = [
  { id: "home", icon: LayoutDashboard, label: "Dashboard", sub: "PDF upload, auto-fill, KPIs and the automatic rules verdict", group: "Overview" },
  { id: "tenders", icon: FileSearch, label: "All Tenders", sub: "List, grid & kanban — every tender with its summary and PDF download", group: "Overview" },
  { id: "decision", icon: Scale, label: "Decision & Rules", sub: "Automatic verdict, priority ranking and management approval for every tender", group: "Overview" },
  { id: "eligibility", icon: ShieldCheck, label: "Eligibility", sub: "Tender requirements checked against the SAC company profile", group: "Overview" },
  { id: "documents", icon: FolderArchive, label: "Documents", sub: "Company documents, tender documents and per-tender checklists", group: "Execution" },
  { id: "boq", icon: ListOrdered, label: "BOQ", sub: "Item-wise BOQ with landed cost and supplier comparison", group: "Execution" },
  { id: "costing", icon: Calculator, label: "Costing", sub: "Full costing, GST treatment and Aggressive / Competitive / Safe bid scenarios", group: "Execution" },
  { id: "bids", icon: Gavel, label: "Bids", sub: "Bid records, approval stages and results — GeM submission is recorded manually", group: "Execution" },
  { id: "securities", icon: Landmark, label: "EMD & PBG", sub: "Blocked and released earnest money and performance security", group: "Execution" },
  { id: "calendar", icon: CalendarDays, label: "Calendar", sub: "Deadlines, openings and document expiries from your stored records", group: "Execution" },
  { id: "results", icon: Trophy, label: "Results", sub: "Win / loss record and performance analysis", group: "Outcomes & Finance" },
  { id: "orders", icon: PackageCheck, label: "Orders", sub: "Won tenders converted to orders, with actual profit tracking", group: "Outcomes & Finance" },
  { id: "expenses", icon: Wallet, label: "Expenses", sub: "Actual project expenses and payments received, order by order", group: "Outcomes & Finance" },
  { id: "finance", icon: IndianRupee, label: "Finance & Profit", sub: "Estimated vs actual profit, working capital and financial capacity", group: "Outcomes & Finance" },
  { id: "reports", icon: BarChart3, label: "Reports", sub: "Registers and profit reports with CSV / Excel download and print", group: "System" },
  { id: "assistant", icon: Bot, label: "AI Assistant", sub: "Answers only from your stored tender data", group: "System" },
  { id: "users", icon: Users, label: "Users", sub: "ERP users and their roles", group: "System" },
  { id: "settings", icon: Settings, label: "Settings & Rules", sub: "Company profile, SAC business rules, categories and notifications", group: "System" },
];
const TAB_GROUPS = ["Overview", "Execution", "Outcomes & Finance", "System"];

function TabHeading({ tab }: { tab: TabDef }) {
  const Icon = tab.icon;
  return (
    <div className="mb-5 flex items-center gap-3.5 border-b border-[var(--border)] pb-4">
      <span className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-[var(--accent)] text-white shadow-[0_2px_8px_-2px_rgb(37_150_74/0.5)]">
        <Icon size={20} strokeWidth={2.2} />
      </span>
      <div className="min-w-0">
        <p className="text-[10.5px] font-bold tracking-[0.14em] text-[var(--accent-strong)] uppercase">SAC India · {tab.group}</p>
        <h2 className="font-display text-xl leading-6 font-bold text-[var(--navy)]">{tab.label}</h2>
        <p className="mt-0.5 text-[13px] text-[var(--dim)]">{tab.sub}</p>
      </div>
    </div>
  );
}

export function App() {
  const [tab, setTab] = useState("home");
  const [navOpen, setNavOpen] = useState(false);
  const [tenderId, setTenderId] = useState(0);
  const [moduleTender, setModuleTender] = useState(0);
  const [role, setRole] = useState(() => localStorage.getItem("sac-role") || "Super Admin");
  const [search, setSearch] = useState("");
  const state = useQuery({ queryKey: ["state"], queryFn: () => api.getState({}) });
  const canEdit = ROLE_EDIT[role] ?? false;

  const data = state.data;
  const searchResults = useMemo(() => {
    if (!data || search.trim().length < 2) return [];
    const q = search.toLowerCase();
    return asRows(data.tenders).filter((t) => `${s(t.tenderNo)} ${s(t.title)} ${s(t.department)} ${s(t.buyer)}`.toLowerCase().includes(q)).slice(0, 6);
  }, [data, search]);

  function go(v: string) {
    setTenderId(0);
    setNavOpen(false);
    setTab(v === "upload" ? "home" : v);
    window.scrollTo({ top: 0 });
  }
  function openTender(id: number) { setTenderId(id); window.scrollTo({ top: 0 }); }
  function goModule(v: string, id: number) { setModuleTender(id); setTenderId(0); setTab(v); window.scrollTo({ top: 0 }); }
  const activeTab = TABS.find((t) => t.id === tab) ?? TABS[0]!;

  /* All module tabs together in one vertical rail on the left side. The
     same element renders in the desktop sidebar and in the phone drawer. */
  const sideNav = (
    <nav aria-label="Modules" role="tablist" aria-orientation="vertical" className="flex min-h-full flex-col p-3">
      <div className="mb-3 flex items-center gap-2.5 px-1.5 pt-1 pb-3">
        <span aria-hidden="true" className="font-display flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-[var(--accent)] text-[13px] font-extrabold tracking-tight text-white shadow-[0_2px_8px_-2px_rgb(37_150_74/0.55)]">SAC</span>
        <span className="min-w-0">
          <span className="font-display block truncate text-[15px] leading-5 font-bold text-[var(--navy)]">SAC INDIA</span>
          <span className="block truncate text-[11px] leading-4 font-medium text-[var(--dim)]">Tender Management ERP · Jaipur</span>
        </span>
      </div>
      {TAB_GROUPS.map((g) => (
        <div key={g} className="mb-1.5">
          <p className="px-2.5 pt-2 pb-1.5 text-[10.5px] font-bold tracking-[0.14em] text-[var(--dim)] uppercase">{g}</p>
          <div className="flex flex-col gap-0.5">
            {TABS.filter((t) => t.group === g).map((t) => {
              const Icon = t.icon;
              const active = tenderId === 0 && tab === t.id;
              return (
                <button
                  key={t.id}
                  type="button"
                  role="tab"
                  aria-selected={active}
                  onClick={() => go(t.id)}
                  className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left text-[13.5px] font-semibold transition ${
                    active
                      ? "bg-[var(--accent)] text-white shadow-[0_2px_8px_-2px_rgb(37_150_74/0.5)]"
                      : "text-[var(--navy)] hover:bg-[var(--surface)] hover:text-[var(--accent-strong)]"
                  }`}
                >
                  <Icon size={16} strokeWidth={2.2} className="shrink-0" />
                  <span className="min-w-0 truncate">{t.label}</span>
                  {active && <span aria-hidden="true" className="ml-auto h-1.5 w-1.5 shrink-0 rounded-full bg-white/90" />}
                </button>
              );
            })}
          </div>
        </div>
      ))}
      <p className="mt-auto px-2.5 pt-4 pb-1 text-[11px] leading-4 text-[var(--dim)]">Secure Automation Consultants<br />Government tenders · GeM bidding · Profitability</p>
    </nav>
  );

  return (
    <div className="min-h-screen bg-[linear-gradient(180deg,#f7fdf7_0%,var(--bg)_340px)] text-[var(--text)] lg:flex">
      <aside className="no-print sticky top-0 hidden h-screen w-60 shrink-0 overflow-y-auto border-r border-[var(--border)] bg-[linear-gradient(180deg,var(--surface2),var(--surface3))] lg:block">
        {sideNav}
      </aside>
      {navOpen && (
        <div className="no-print fixed inset-0 z-40 lg:hidden">
          <button type="button" aria-label="Close menu" className="absolute inset-0 bg-black/30" onClick={() => setNavOpen(false)} />
          <aside className="absolute inset-y-0 left-0 w-64 max-w-[80vw] overflow-y-auto border-r border-[var(--border)] bg-[linear-gradient(180deg,var(--surface2),var(--surface3))] shadow-[var(--shadow-pop)]">
            <div className="flex items-center justify-end px-2 pt-2">
              <button type="button" aria-label="Close menu" className="inline-flex h-9 w-9 items-center justify-center rounded-lg text-[var(--navy)] transition hover:bg-[var(--surface)]" onClick={() => setNavOpen(false)}>
                <X size={18} />
              </button>
            </div>
            {sideNav}
          </aside>
        </div>
      )}
      <div className="min-w-0 flex-1">
      <header className="no-print sticky top-0 z-20 border-b border-[var(--border)] bg-[var(--surface)]/95 shadow-[0_1px_0_rgb(18_61_33/0.04)] backdrop-blur pt-safe">
        <div className="flex flex-wrap items-center gap-2 px-4 py-3">
          <button type="button" aria-label="Open menu" className="inline-flex h-9 w-9 shrink-0 items-center justify-center rounded-lg border border-[var(--border)] bg-[var(--surface)] text-[var(--navy)] transition hover:border-[var(--border-strong)] hover:bg-[var(--surface2)] lg:hidden" onClick={() => setNavOpen(true)}>
            <Menu size={20} />
          </button>
          <div className="relative min-w-48 flex-1">
            <Search size={16} className="pointer-events-none absolute top-1/2 left-3 -translate-y-1/2 text-[var(--dim)]" />
            <input aria-label="Global search tenders" className={`${inputCls} pl-9`} value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search tenders by ID, title, department, buyer…" />
            {searchResults.length > 0 && (
              <div className="absolute right-0 left-0 z-30 mt-1.5 overflow-hidden rounded-xl border border-[var(--border)] bg-[var(--surface)] shadow-[var(--shadow-pop)]">
                {searchResults.map((t) => (
                  <button key={n(t.id)} type="button" className="block w-full px-3.5 py-2.5 text-left text-sm transition hover:bg-[var(--surface2)]" onClick={() => { openTender(n(t.id)); setSearch(""); }}>
                    <strong className="text-[var(--navy)]">{s(t.tenderNo)}</strong> — {s(t.title)} <span className="text-xs text-[var(--dim)]">({s(t.status)})</span>
                  </button>
                ))}
              </div>
            )}
          </div>
          <label className="flex items-center gap-2 text-[11px] font-bold tracking-[0.1em] text-[var(--dim)] uppercase">
            Role
            <select aria-label="Active role" className="rounded-lg border border-[var(--border)] bg-[var(--surface)] px-2 py-2 text-sm font-medium normal-case tracking-normal text-[var(--text)] transition hover:border-[var(--border-strong)]" value={role}
              onChange={(e) => { setRole(e.target.value); localStorage.setItem("sac-role", e.target.value); }}>
              {ROLES.map((r) => <option key={r} value={r}>{r}</option>)}
            </select>
          </label>
          {!canEdit && <Badge text="Read-only" color="var(--warn)" />}
        </div>
        <div className="border-t border-[var(--border)] bg-[var(--surface2)]/60">
          <div className="flex flex-wrap items-baseline gap-x-3 px-4 py-2.5">
            <h1 className="font-display text-[17px] font-bold text-[var(--navy)]">
              {tenderId > 0 ? "Tender Profile" : activeTab.label}
            </h1>
            <span className="text-xs font-medium text-[var(--dim)]">
              {tenderId > 0
                ? "Full tender record — use Back to return to the tabs"
                : activeTab.sub}
              {" · "}{fmtDate(new Date().toISOString().slice(0, 10))} · ₹ INR · Asia/Kolkata
            </span>
          </div>
        </div>
      </header>
      <main className="px-4 py-5 pb-12">
        {state.isPending && (
          <div className="flex flex-col items-center gap-3 py-16 text-center">
            <span className="h-9 w-9 animate-spin rounded-full border-[3px] border-[var(--border)] border-t-[var(--accent)]" role="status" aria-label="Loading" />
            <p className="text-sm text-[var(--dim)]">Loading SAC India Tender ERP…</p>
          </div>
        )}
        {state.error && <div className="rounded-[var(--radius)] border border-[var(--bad)]/25 bg-[var(--bad-soft)] px-4 py-3 text-sm text-[var(--bad)]">Could not load ERP data. Please reload. {state.error instanceof Error ? state.error.message : ""}</div>}
        {data && (
          tenderId > 0 ? (
            <TenderDetail data={data} id={tenderId} canEdit={canEdit} back={() => setTenderId(0)} goModule={goModule} />
          ) : (
            <div role="tabpanel" aria-label={activeTab.label}>
              {tab !== "home" && <TabHeading tab={activeTab} />}
              {tab === "home" && <HomeView data={data} canEdit={canEdit} go={go} openTender={openTender} />}
              {tab === "tenders" && <TendersView data={data} canEdit={canEdit} openTender={openTender} />}
              {tab === "decision" && <DecisionView key={`decision-${moduleTender}`} data={data} currentRole={role} initialTender={moduleTender} openTender={openTender} />}
              {tab === "eligibility" && <EligibilityView key={`eligibility-${moduleTender}`} data={data} canEdit={canEdit} initialTender={moduleTender} />}
              {tab === "documents" && <DocumentsView key={`documents-${moduleTender}`} data={data} canEdit={canEdit} initialTender={moduleTender} />}
              {tab === "boq" && <BoqView key={`boq-${moduleTender}`} data={data} canEdit={canEdit} initialTender={moduleTender} />}
              {tab === "costing" && <CostingView key={`costing-${moduleTender}`} data={data} canEdit={canEdit} initialTender={moduleTender} />}
              {tab === "bids" && <BidsView key={`bids-${moduleTender}`} data={data} canEdit={canEdit} initialTender={moduleTender} />}
              {tab === "securities" && <SecuritiesView data={data} canEdit={canEdit} />}
              {tab === "calendar" && <CalendarView data={data} openTender={openTender} />}
              {tab === "results" && <ResultsView data={data} />}
              {tab === "orders" && <OrdersView key={`orders-${moduleTender}`} data={data} canEdit={canEdit} initialTender={moduleTender} />}
              {tab === "expenses" && <ExpensesView data={data} canEdit={canEdit} />}
              {tab === "finance" && <FinanceView data={data} />}
              {tab === "reports" && <ReportsView data={data} />}
              {tab === "assistant" && <AssistantView />}
              {tab === "users" && <UsersView data={data} currentRole={role} />}
              {tab === "settings" && <SettingsView data={data} canEdit={canEdit} currentRole={role} />}
            </div>
          )
        )}
      </main>
      </div>
    </div>
  );
}

/* ================= BUSINESS RULES & DECISION ENGINE ================= */
export interface RuleDef { key: string; label: string; importance: string; active: boolean; overrideAllowed: boolean }
export const RULE_DEFS: [string, string][] = [
  ["minValue", "Minimum Tender Value"], ["minMargin", "Minimum Profit Margin"], ["minNetProfit", "Minimum Net Profit"],
  ["turnover", "Minimum Turnover Eligibility"], ["experience", "Minimum Work Experience"], ["similar", "Similar Project Experience"],
  ["certifications", "Required Certifications"], ["emd", "EMD Affordability"], ["pbg", "PBG Affordability"],
  ["workingCapital", "Working Capital Availability"], ["paymentTerms", "Payment Terms"], ["duration", "Project Duration"],
  ["location", "Delivery Location"], ["technical", "Technical Capability"], ["manpower", "Manpower Availability"],
  ["warranty", "Warranty Obligations"], ["penalty", "Penalty / LD"], ["risk", "Risk Assessment"],
];
export function ruleConfig(rules: Row | null): RuleDef[] {
  let saved: Row[] = [];
  try { saved = JSON.parse(s(rules?.rulesConfig) || "[]") as Row[]; } catch { saved = []; }
  return RULE_DEFS.map(([key, label]) => {
    const sv = saved.find((x) => s(x.key) === key);
    return { key, label, importance: sv ? s(sv.importance) || "High" : "High", active: sv ? sv.active !== 0 && sv.active !== false : true, overrideAllowed: sv ? sv.overrideAllowed !== 0 && sv.overrideAllowed !== false : true };
  });
}
export interface CatRule { category: string; minValue: number; minMargin: number }
export function categoryRules(rules: Row | null): CatRule[] {
  try { return (JSON.parse(s(rules?.categoryRules) || "[]") as Row[]).map((c) => ({ category: s(c.category), minValue: n(c.minValue), minMargin: n(c.minMargin) })); } catch { return []; }
}
export function matchCategoryRule(tender: Row, rules: Row | null): CatRule | null {
  const text = `${s(tender.category)} ${s(tender.productCategory)} ${s(tender.title)}`.toLowerCase();
  for (const cr of categoryRules(rules)) {
    const key = cr.category.toLowerCase();
    if (key.includes("cctv") && (text.includes("surveillance") || text.includes("cctv") || text.includes("camera"))) return cr;
    if (key.includes("access") && text.includes("access")) return cr;
    if (key.includes("fire") && text.includes("fire")) return cr;
    if (key.includes("network") && (text.includes("network") || text.includes("wi-fi") || text.includes("wifi") || text.includes("it "))) return cr;
    if (key.includes("automation") && (text.includes("automation") || text.includes("building management") || text.includes("bms"))) return cr;
  }
  return null;
}
export function effectiveMinValue(tender: Row, rules: Row | null): { value: number; source: string } {
  const cr = matchCategoryRule(tender, rules);
  let best = n(rules?.minTenderValue);
  let source = "SAC global minimum";
  if (cr && cr.minValue > 0) { best = cr.minValue; source = `category rule: ${cr.category}`; }
  const deptLines = s(rules?.departmentMinimums).split("\n");
  for (const line of deptLines) {
    const [dept, val] = line.split("|").map((x) => x.trim());
    if (dept && val && s(tender.department).toLowerCase().includes(dept.toLowerCase())) {
      const v = Number(val.replace(/[^0-9.]/g, ""));
      if (Number.isFinite(v) && v > 0) { best = v; source = `department rule: ${dept}`; }
    }
  }
  return { value: best, source };
}

export interface RuleResult { key: string; label: string; status: "Pass" | "Fail" | "Warning" | "Not Evaluated" | "Inactive"; detail: string; importance: string }
export interface DecisionResult {
  results: RuleResult[]; recommendation: string; reasons: string[];
  score: number; scoreParts: { label: string; got: number; max: number; why: string }[];
  capacity: { emd: number; advancePurchase: number; operatingOutlay: number; peak: number; available: number; gap: number; feasible: boolean; pbgNeeded: number; bgAvailable: number };
  profitCompare: { revenue: number; direct: number; indirect: number; netProfit: number; margin: number; minRequired: number; targetProfit: number; diffFromTarget: number; breakEven: number } | null;
  belowMinValue: boolean;
}
export function evaluateDecision(tender: Row, data: State, opts: { advancePct: number; collectionDays: number }): DecisionResult {
  const rules = (data.rules as unknown as Row | null) ?? null;
  const profile = (data.profile as unknown as Row | null) ?? null;
  const cfg = new Map(ruleConfig(rules).map((r) => [r.key, r]));
  const costings = asRows(data.costings);
  const costing = costings.find((c) => n(c.tenderId) === n(tender.id));
  const calc = costing ? costingCalc(costing) : null;
  const btD = blockedTotals(data);
  const blockedEmd = btD.emd;
  const blockedPbg = btD.pbg;
  const emdAvailable = Math.max(0, n(rules?.emdBudget) - blockedEmd);
  const bgAvailable = Math.max(0, n(rules?.bgLimit) - blockedPbg);
  const elig = eligibilityChecks(tender, profile);
  const minVal = effectiveMinValue(tender, rules);
  const cr = matchCategoryRule(tender, rules);
  const minMargin = cr && cr.minMargin > 0 ? cr.minMargin : n(rules?.minProfitMargin);
  const R: RuleResult[] = [];
  const push = (key: string, status: RuleResult["status"], detail: string) => {
    const c = cfg.get(key);
    R.push({ key, label: c?.label ?? key, status: c && !c.active ? "Inactive" : status, detail, importance: c?.importance ?? "High" });
  };
  const belowMinValue = minVal.value > 0 && n(tender.estValue) > 0 && n(tender.estValue) < minVal.value;
  push("minValue", minVal.value === 0 ? "Not Evaluated" : n(tender.estValue) === 0 ? "Not Evaluated" : belowMinValue ? "Fail" : "Pass",
    minVal.value === 0 ? "No minimum tender value configured." : n(tender.estValue) === 0 ? `Estimated tender value is not stated in this document (Not Found) — GeM bid documents normally do not print one. SAC's minimum is ${inr(minVal.value)}, so this rule cannot be checked until the value is known. It is NOT treated as below-minimum and NOT invented.` :
    belowMinValue ? `Tender value ${inr(n(tender.estValue))} is below the SAC minimum ${inr(minVal.value)} (${minVal.source}) by ${inr(minVal.value - n(tender.estValue))}. This tender does not meet SAC India's minimum tender value criteria.` :
    `Tender value ${inr(n(tender.estValue))} meets the SAC minimum ${inr(minVal.value)} (${minVal.source}).`);
  if (n(rules?.maxTenderValue) > 0 && n(tender.estValue) > n(rules?.maxTenderValue)) R[R.length - 1] = { ...R[R.length - 1] as RuleResult, status: "Warning", detail: `${(R[R.length - 1] as RuleResult).detail} Note: it also exceeds the configured maximum tender value ${inr(n(rules?.maxTenderValue))}.` };
  push("minMargin", !calc ? "Not Evaluated" : calc.margin >= minMargin ? "Pass" : "Fail",
    !calc ? "No costing saved for this tender yet — margin cannot be verified." : `Expected margin ${calc.margin.toFixed(1)}% vs minimum required ${minMargin}%${cr ? ` (category rule: ${cr.category})` : ""}.`);
  push("minNetProfit", !calc ? "Not Evaluated" : calc.netProfit >= n(rules?.minNetProfit) ? "Pass" : "Fail",
    !calc ? "No costing saved yet." : `Expected net profit ${inr(calc.netProfit)} vs minimum required ${inr(n(rules?.minNetProfit))}.`);
  const turnoverCheck = elig.checks.find((c) => c.label === "Annual Turnover");
  push("turnover", !turnoverCheck ? "Not Evaluated" : turnoverCheck.verdict === "Pass" ? "Pass" : turnoverCheck.verdict === "Fail" ? "Fail" : "Warning",
    !turnoverCheck ? "Tender states no minimum turnover requirement." : `Tender requires ${turnoverCheck.requirement}; SAC profile turnover: ${turnoverCheck.companyValue}.`);
  const expCheck = elig.checks.find((c) => c.label === "Years of Experience");
  push("experience", !expCheck ? "Not Evaluated" : expCheck.verdict === "Pass" ? "Pass" : expCheck.verdict === "Fail" ? "Fail" : "Warning",
    !expCheck ? "Tender states no experience requirement." : `Tender requires ${expCheck.requirement}; SAC profile: ${expCheck.companyValue}.`);
  const simCheck = elig.checks.find((c) => c.label === "Similar Work Experience");
  push("similar", !simCheck ? "Not Evaluated" : n(profile?.similarProjects) > 0 ? "Warning" : "Warning",
    !simCheck ? "Tender states no similar-work requirement." : `Tender requires: ${simCheck.requirement}. SAC profile records ${n(profile?.similarProjects)} similar project(s) — documentary proof needs manual verification.`);
  const certCheck = elig.checks.find((c) => c.label === "Required Certifications");
  push("certifications", !certCheck ? "Not Evaluated" : certCheck.verdict === "Pass" ? "Pass" : "Warning",
    !certCheck ? "Tender states no specific certifications." : `Tender requires: ${certCheck.requirement}. SAC profile certifications: ${certCheck.companyValue}.`);
  push("emd", n(tender.emdAmount) === 0 ? "Not Evaluated" : n(rules?.emdBudget) === 0 ? "Not Evaluated" : n(tender.emdAmount) <= emdAvailable ? "Pass" : "Fail",
    n(tender.emdAmount) === 0 ? "No EMD amount recorded on the tender." : n(rules?.emdBudget) === 0 ? `EMD required ${inr(n(tender.emdAmount))}, but no EMD budget is configured in Settings.` : `EMD required ${inr(n(tender.emdAmount))}; available EMD budget ${inr(emdAvailable)} (budget ${inr(n(rules?.emdBudget))} − blocked ${inr(blockedEmd)}).`);
  push("pbg", n(tender.pbgAmount) === 0 ? "Not Evaluated" : n(rules?.bgLimit) === 0 ? "Not Evaluated" : n(tender.pbgAmount) <= bgAvailable ? "Pass" : "Fail",
    n(tender.pbgAmount) === 0 ? "No PBG amount recorded on the tender." : n(rules?.bgLimit) === 0 ? `PBG required ${inr(n(tender.pbgAmount))}, but no bank guarantee limit is configured in Settings.` : `PBG required ${inr(n(tender.pbgAmount))}; available BG limit ${inr(bgAvailable)} (limit ${inr(n(rules?.bgLimit))} − blocked ${inr(blockedPbg)}).`);
  const material = costing ? n(costing.material) : 0;
  const advancePurchase = material * (opts.advancePct / 100);
  const operatingOutlay = calc ? Math.max(0, calc.totalCost - material) * Math.min(opts.collectionDays, 90) / 90 : 0;
  const peak = n(tender.emdAmount) + advancePurchase + operatingOutlay;
  const available = n(rules?.workingCapital);
  const gap = Math.max(0, peak - available);
  push("workingCapital", !calc ? "Not Evaluated" : available === 0 ? "Not Evaluated" : gap === 0 ? "Pass" : "Fail",
    !calc ? "No costing saved yet — capital requirement cannot be computed." : available === 0 ? `Peak cash requirement estimated at ${inr(peak)}, but available working capital is not configured in Settings.` : gap === 0 ? `Peak cash requirement ${inr(peak)} is within available working capital ${inr(available)}.` : `Peak cash requirement ${inr(peak)} exceeds available working capital ${inr(available)} — funding gap ${inr(gap)}.`);
  const delayMatch = s(tender.paymentTerms).match(/(\d{2,3})\s*days/i);
  push("paymentTerms", !s(tender.paymentTerms) ? "Not Evaluated" : delayMatch && n(rules?.maxPaymentDelayDays) > 0 ? (Number(delayMatch[1]) <= n(rules?.maxPaymentDelayDays) ? "Pass" : "Fail") : "Warning",
    !s(tender.paymentTerms) ? "Payment terms are not recorded on the tender." : `Tender payment terms: "${s(tender.paymentTerms).slice(0, 120)}"${n(rules?.maxPaymentDelayDays) > 0 ? ` Configured maximum acceptable payment delay: ${n(rules?.maxPaymentDelayDays)} days.` : ""}`);
  push("duration", "Not Evaluated", n(rules?.maxProjectDurationMonths) > 0 ? `Configured maximum project duration is ${n(rules?.maxProjectDurationMonths)} months, but this tender's duration is not recorded — verify from the tender document.` : "No maximum duration configured and tender duration not recorded.");
  const locText = `${s(tender.deliveryLocation)} ${s(tender.location)}`.toLowerCase();
  const ops = s(rules?.operatingLocations).toLowerCase();
  push("location", !locText.trim() ? "Not Evaluated" : ops && (ops.includes("pan-india") || ops.split(",").some((o) => o.trim() && locText.includes(o.trim()))) ? "Pass" : "Warning",
    !locText.trim() ? "Delivery location not recorded." : `Delivery location: ${s(tender.deliveryLocation) || s(tender.location)}. SAC operating locations: ${s(rules?.operatingLocations) || "not configured"}.`);
  const catText = `${s(tender.category)} ${s(rules?.businessCategories)}`.toLowerCase();
  push("technical", !s(tender.category) ? "Not Evaluated" : s(rules?.businessCategories).toLowerCase().includes(s(tender.category).toLowerCase()) || catText.includes("other") ? "Pass" : "Warning",
    !s(tender.category) ? "Tender category not recorded." : `Tender category "${s(tender.category)}" ${s(rules?.businessCategories).toLowerCase().includes(s(tender.category).toLowerCase()) ? "is one of SAC's configured business categories." : "is not listed in SAC's configured business categories — verify technical capability manually."}`);
  push("manpower", s(rules?.manpowerCapacity) ? "Warning" : "Not Evaluated",
    s(rules?.manpowerCapacity) ? `SAC manpower capacity on record: ${s(rules?.manpowerCapacity)}. Project-specific manpower need is not quantified in the tender record — verify before bidding.` : "Manpower capacity is not configured in Settings.");
  push("warranty", s(tender.warrantyPeriod) ? "Warning" : "Not Evaluated",
    s(tender.warrantyPeriod) ? `Warranty obligation stated: ${s(tender.warrantyPeriod)}${s(tender.amcRequirements) ? `; AMC: ${s(tender.amcRequirements)}` : ""}. Warranty/AMC provision is included in costing: ${costing ? inr(n(costing.warrantyProv) + n(costing.amcProv)) : "no costing yet"}.` : "No warranty period recorded on the tender.");
  push("penalty", s(tender.liquidatedDamages) || s(tender.deliveryPenalty) ? "Warning" : "Not Evaluated",
    s(tender.liquidatedDamages) || s(tender.deliveryPenalty) ? `LD: ${s(tender.liquidatedDamages) || "—"}; Delivery penalty: ${s(tender.deliveryPenalty) || "—"}. Maximum acceptable risk level configured: ${s(rules?.maxRiskLevel) || "Medium"}.` : "No LD / penalty clause recorded on the tender.");
  push("risk", s(tender.risks) ? "Warning" : "Not Evaluated",
    s(tender.risks) ? `Risks identified in the tender document: ${s(tender.risks).slice(0, 200)}` : "No risks recorded from the tender document — run AI extraction or review the document manually.");

  const active = R.filter((r) => r.status !== "Inactive");
  const fails = active.filter((r) => r.status === "Fail");
  const hardFails = fails.filter((r) => ["minValue", "minMargin", "minNetProfit", "emd", "pbg", "workingCapital", "turnover", "experience"].includes(r.key));
  const eligHardFail = elig.checks.some((c) => c.verdict === "Fail");
  const profitCompare = calc ? {
    revenue: n(costing?.sellingExGst), direct: calc.direct, indirect: calc.indirect, netProfit: calc.netProfit, margin: calc.margin,
    minRequired: n(rules?.minNetProfit), targetProfit: n(costing?.sellingExGst) * (n(rules?.targetProfitMargin) / 100),
    diffFromTarget: calc.netProfit - n(costing?.sellingExGst) * (n(rules?.targetProfitMargin) / 100), breakEven: calc.totalCost,
  } : null;
  let recommendation: string;
  if (eligHardFail) recommendation = "NOT ELIGIBLE";
  else if (hardFails.length > 0) recommendation = "NOT RECOMMENDED";
  else if (!calc || fails.length > 0 || active.some((r) => r.status === "Warning") || (calc && calc.margin < n(rules?.targetProfitMargin))) recommendation = "NEEDS MANAGEMENT REVIEW";
  else if (calc && calc.margin >= n(rules?.preferredProfitMargin) && calc.netProfit >= 2 * n(rules?.minNetProfit)) recommendation = "HIGH PRIORITY – STRONGLY RECOMMENDED";
  else recommendation = "RECOMMENDED";
  const reasons: string[] = [];
  if (n(tender.estValue) === 0) reasons.push(`Estimated tender value is not stated in this document (Not Found), so the minimum-value rule (SAC minimum ${inr(minVal.value)}) cannot be checked — verify the value before approving participation. The value has not been invented.`);
  if (belowMinValue) reasons.push(`Tender value ${inr(n(tender.estValue))} is ${inr(minVal.value - n(tender.estValue))} below SAC's minimum ${inr(minVal.value)} — marked Not Recommended (Super Admin may override with a recorded reason).`);
  if (calc) reasons.push(`Expected revenue ${inr(n(costing?.sellingExGst))} (excl. GST), estimated cost ${inr(calc.totalCost)}, expected net profit ${inr(calc.netProfit)} at ${calc.margin.toFixed(1)}% margin vs minimum ${minMargin}% / target ${n(rules?.targetProfitMargin)}% / preferred ${n(rules?.preferredProfitMargin)}%.`);
  if (!calc) reasons.push("No costing has been saved for this tender, so profitability cannot be verified — complete costing before any approval.");
  if (gap > 0) reasons.push(`Working capital warning: peak cash requirement ${inr(peak)} exceeds available working capital ${inr(available)} by ${inr(gap)}.`);
  if (eligHardFail) reasons.push(`Eligibility: ${elig.checks.filter((c) => c.verdict === "Fail").map((c) => c.label).join(", ")} not satisfied against SAC's saved profile.`);
  else reasons.push(`Eligibility: ${elig.pct}% of verifiable requirements passed (${elig.verdict}).`);
  const days = daysUntil(s(tender.deadline));
  const scoreParts: DecisionResult["scoreParts"] = [
    { label: "Tender Value", max: 15, got: minVal.value > 0 && n(tender.estValue) > 0 ? Math.round(Math.min(n(tender.estValue) / (minVal.value * 3), 1) * 15) : 0, why: n(tender.estValue) === 0 ? `Estimated value not stated in the document — the value component cannot be scored (minimum ${inr(minVal.value)})` : `Value ${inr(n(tender.estValue))} vs minimum ${inr(minVal.value)} (full marks at 3× minimum — value alone never dominates)` },
    { label: "Expected Net Profit", max: 20, got: calc ? Math.round(Math.min(Math.max(calc.netProfit, 0) / Math.max(n(rules?.minNetProfit) * 3, 1), 1) * 20) : 0, why: calc ? `Net profit ${inr(calc.netProfit)} vs minimum ${inr(n(rules?.minNetProfit))}` : "No costing yet" },
    { label: "Profit Margin", max: 20, got: calc ? Math.round(Math.min(Math.max(calc.margin, 0) / Math.max(n(rules?.preferredProfitMargin), 1), 1) * 20) : 0, why: calc ? `Margin ${calc.margin.toFixed(1)}% vs preferred ${n(rules?.preferredProfitMargin)}%` : "No costing yet" },
    { label: "Eligibility Strength", max: 15, got: Math.round((elig.pct / 100) * 15), why: `${elig.pct}% of verifiable eligibility requirements passed` },
    { label: "Technical Capability", max: 10, got: R.find((r) => r.key === "technical")?.status === "Pass" ? 10 : R.find((r) => r.key === "technical")?.status === "Warning" ? 5 : 0, why: R.find((r) => r.key === "technical")?.detail ?? "" },
    { label: "Financial Feasibility", max: 10, got: !calc || available === 0 ? 0 : gap === 0 ? 10 : 0, why: available === 0 ? "Working capital not configured" : gap === 0 ? `Peak need ${inr(peak)} within available ${inr(available)}` : `Funding gap ${inr(gap)}` },
    { label: "Payment Terms", max: 5, got: R.find((r) => r.key === "paymentTerms")?.status === "Pass" ? 5 : R.find((r) => r.key === "paymentTerms")?.status === "Warning" ? 2 : 0, why: R.find((r) => r.key === "paymentTerms")?.detail ?? "" },
    { label: "Execution Risk", max: 5, got: s(tender.risks) ? 2 : 4, why: s(tender.risks) ? "Risks recorded in the tender document — provision required" : "No specific risks recorded" },
    { label: "Deadline Availability", max: 5, got: days === null ? 0 : days >= 14 ? 5 : days >= 7 ? 3 : days >= 0 ? 1 : 0, why: days === null ? "No deadline recorded" : `${days} day(s) to bid deadline` },
  ];
  const score = scoreParts.reduce((a, p) => a + p.got, 0);
  return {
    results: R, recommendation, reasons, score, scoreParts,
    capacity: { emd: n(tender.emdAmount), advancePurchase, operatingOutlay, peak, available, gap, feasible: gap === 0 && available > 0, pbgNeeded: n(tender.pbgAmount), bgAvailable },
    profitCompare, belowMinValue,
  };
}

export function DecisionView({ data, currentRole, initialTender, openTender }: { data: State; currentRole: string; initialTender: number; openTender: (id: number) => void }) {
  const invalidate = useInvalidate();
  const tenders = asRows(data.tenders);
  const [tid, setTid] = useState(initialTender || n(tenders[0]?.id));
  const [advancePct, setAdvancePct] = useState(50);
  const [collectionDays, setCollectionDays] = useState(45);
  const [decForm, setDecForm] = useState({ userName: "", finalDecision: "Approved for Bidding", reason: "" });
  const [msg, setMsg] = useState("");
  const tender = tenders.find((t) => n(t.id) === tid);
  const overrides = asRows(data.overrides);
  const canDecide = currentRole === "Super Admin" || currentRole === "Management";
  const decision = tender ? evaluateDecision(tender, data, { advancePct, collectionDays }) : null;
  const decMut = useMutation({
    mutationFn: async () => {
      if (!tender || !decision) throw new Error("Select a tender first.");
      return api.saveDecision({ tenderId: n(tender.id), userName: decForm.userName, userRole: currentRole, originalRecommendation: decision.recommendation, finalDecision: decForm.finalDecision, reason: decForm.reason });
    },
    onSuccess: () => { invalidate(); setMsg("Decision recorded with full audit history."); setDecForm({ ...decForm, reason: "" }); },
    onError: (e) => setMsg(e instanceof Error ? e.message : "Could not record decision."),
  });
  const recColor = (r: string) => r.startsWith("HIGH") ? "var(--good)" : r === "RECOMMENDED" ? "var(--good)" : r === "NEEDS MANAGEMENT REVIEW" ? "var(--warn)" : "var(--bad)";
  const open = tenders.filter((t) => !["Won", "Lost", "Cancelled", "Completed"].includes(s(t.status)));
  const ranked = open.map((t) => ({ t, d: evaluateDecision(t, data, { advancePct: 50, collectionDays: 45 }) })).sort((a, b2) => b2.d.score - a.d.score);
  const costing = tender ? asRows(data.costings).find((c) => n(c.tenderId) === n(tender.id)) : undefined;
  const tenderOverrides = overrides.filter((o) => n(o.tenderId) === tid);
  const stages: [string, boolean, string][] = decision && tender ? [
    ["AI Analysis", !!s(tender.sourceFileName) || n(tender.extractionConfidence) > 0, s(tender.sourceFileName) ? `Extracted from ${s(tender.sourceFileName)} (${Math.round(n(tender.extractionConfidence))}% confidence)` : "Manual entry — no AI extraction on record"],
    ["Business Rule Check", !decision.results.some((r) => r.status === "Fail"), `${decision.results.filter((r) => r.status === "Pass").length} passed, ${decision.results.filter((r) => r.status === "Fail").length} failed, ${decision.results.filter((r) => r.status === "Not Evaluated").length} not evaluated`],
    ["Costing", !!costing, costing ? "Costing sheet saved" : "No costing yet"],
    ["Profitability Check", !!decision.profitCompare && decision.profitCompare.margin >= n((data.rules as unknown as Row | null)?.minProfitMargin) && decision.profitCompare.netProfit >= n((data.rules as unknown as Row | null)?.minNetProfit), decision.profitCompare ? `Margin ${decision.profitCompare.margin.toFixed(1)}%, net profit ${inr(decision.profitCompare.netProfit)}` : "Awaiting costing"],
    ["Financial Capacity Check", decision.capacity.feasible, decision.capacity.available === 0 ? "Working capital not configured" : decision.capacity.gap > 0 ? `Funding gap ${inr(decision.capacity.gap)}` : `Peak need ${inr(decision.capacity.peak)} within capital`],
    ["Management Review", tenderOverrides.length > 0, tenderOverrides.length > 0 ? `Latest: ${s(tenderOverrides[0]?.finalDecision)} by ${s(tenderOverrides[0]?.userName) || s(tenderOverrides[0]?.userRole)}` : "Pending"],
    ["Approved / Rejected for Bidding", s(tender.status) === "Approved for Bidding", `Current tender status: ${s(tender.status)}`],
  ] : [];
  return (
    <div className="space-y-4">
      <Card>
        <SectionTitle>Tender Priority Ranking — All Open Tenders</SectionTitle>
        <p className="mb-3 text-xs text-[var(--dim)]">Score (0–100) combines tender value (max 15), expected net profit (20), profit margin (20), eligibility strength (15), technical capability (10), financial feasibility (10), payment terms (5), execution risk (5) and deadline availability (5). A large tender value alone can never produce a high score.</p>
        {ranked.length === 0 ? <Empty text="No open tenders to rank." /> : (
          <div className="overflow-x-auto">
            <table className="w-full min-w-[700px] text-sm">
              <thead><tr className="border-b border-[var(--border)] text-left text-xs tracking-wide text-[var(--dim)] uppercase"><th className="py-2 pr-3">Rank</th><th className="py-2 pr-3">Tender</th><th className="py-2 pr-3">Value</th><th className="py-2 pr-3">Priority Score</th><th className="py-2 pr-3">AI Recommendation</th><th className="py-2 pr-3">Summary</th><th className="py-2">Action</th></tr></thead>
              <tbody>
                {ranked.map(({ t, d }, i) => (
                  <tr key={n(t.id)} className="border-b border-[var(--border)]">
                    <td className="py-2 pr-3 font-bold">{i + 1}</td>
                    <td className="py-2 pr-3"><span className="font-medium">{s(t.tenderNo)}</span><span className="block text-xs text-[var(--dim)]">{s(t.title).slice(0, 50)}</span></td>
                    <td className="py-2 pr-3">{inr(n(t.estValue))}</td>
                    <td className="py-2 pr-3"><strong className="font-display text-[var(--navy)]">{d.score}</strong><span className="text-[var(--dim)]"> / 100</span></td>
                    <td className="py-2 pr-3"><Badge text={d.recommendation} color={recColor(d.recommendation)} /></td>
                    <td className="py-2 pr-3"><TenderSummaryActions tender={t} canEdit={ROLE_EDIT[currentRole] ?? false} compact /></td>
                    <td className="py-2"><span className="flex gap-1"><button type="button" className={btnGhost} onClick={() => setTid(n(t.id))}>Analyse</button><button type="button" className={btnGhost} onClick={() => openTender(n(t.id))}>Open</button></span></td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </Card>

      <Card>
        <div className="max-w-xl"><TenderPicker tenders={tenders} value={tid} onChange={setTid} label="Decision report for tender" /></div>
        {!tender && <p className="mt-3 text-sm text-[var(--dim)]">Select a tender to run the full SAC decision engine: business rules, profitability, working-capital capacity and priority scoring — all computed live from stored records and your Settings rules. Nothing is fabricated; criteria that cannot be verified from records are shown as Not Evaluated.</p>}
        {tender && decision && (
          <div className="mt-4 space-y-4">
            {decision.belowMinValue && (
              <div className="rounded-lg border border-red-300 bg-[var(--bad-soft)] px-4 py-3 text-sm text-[var(--bad)]">
                <strong>BELOW SAC MINIMUM TENDER VALUE.</strong> This tender does not meet SAC India's minimum tender value criteria. It is marked <strong>Not Recommended</strong> — not auto-rejected. A Super Admin may override below with a recorded reason.
              </div>
            )}
            <div className="flex flex-wrap items-center gap-3">
              <span className="font-display text-xl font-extrabold" style={{ color: recColor(decision.recommendation) }}>{decision.recommendation}</span>
              <Badge text={`Priority Score: ${decision.score} / 100`} color="var(--navy)" />
            </div>
            <ul className="list-disc space-y-1 pl-5 text-sm text-[var(--text)]">
              {decision.reasons.map((r, i) => <li key={i}>{r}</li>)}
            </ul>
            <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
              <div>
                <h3 className="font-display mb-2 text-sm font-bold text-[var(--navy)]">18-Criteria Business Rule Check</h3>
                <div className="overflow-x-auto">
                  <table className="w-full min-w-[420px] text-sm">
                    <tbody>
                      {decision.results.map((r) => (
                        <tr key={r.key} className="border-b border-[var(--border)] align-top">
                          <td className="py-2 pr-2 font-medium">{r.label}<span className="block text-[11px] text-[var(--dim)]">{r.importance} importance</span></td>
                          <td className="py-2 pr-2"><Badge text={r.status} color={r.status === "Pass" ? "var(--good)" : r.status === "Fail" ? "var(--bad)" : r.status === "Warning" ? "var(--warn)" : "var(--dim)"} /></td>
                          <td className="py-2 text-xs text-[var(--dim)]">{r.detail}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
              <div className="space-y-4">
                <div>
                  <h3 className="font-display mb-2 text-sm font-bold text-[var(--navy)]">Profitability vs SAC Criteria</h3>
                  {decision.profitCompare ? (
                    <div className="space-y-1 text-sm">
                      <p>Expected Tender Revenue (excl. GST): <strong>{inr(decision.profitCompare.revenue)}</strong></p>
                      <p>Estimated Direct Cost: {inr(decision.profitCompare.direct)} · Indirect Cost: {inr(decision.profitCompare.indirect)}</p>
                      <p>Estimated Net Profit: <strong style={{ color: decision.profitCompare.netProfit >= 0 ? "var(--good)" : "var(--bad)" }}>{inr(decision.profitCompare.netProfit)}</strong> (minimum required {inr(decision.profitCompare.minRequired)})</p>
                      <p>Expected Profit Margin: <strong>{decision.profitCompare.margin.toFixed(1)}%</strong></p>
                      <p>Target Profit (at target margin): {inr(decision.profitCompare.targetProfit)} · Difference from Target: <strong style={{ color: decision.profitCompare.diffFromTarget >= 0 ? "var(--good)" : "var(--bad)" }}>{inr(decision.profitCompare.diffFromTarget)}</strong></p>
                      <p>Break-even Bid Value (excl. GST): <strong>{inr(decision.profitCompare.breakEven)}</strong></p>
                      {(decision.profitCompare.margin < n((data.rules as unknown as Row | null)?.minProfitMargin) || decision.profitCompare.netProfit < n((data.rules as unknown as Row | null)?.minNetProfit)) &&
                        <p className="rounded-lg bg-[var(--bad-soft)] px-3 py-2 text-[var(--bad)]">Warning: profitability is below SAC's configured limits (minimum margin {n((data.rules as unknown as Row | null)?.minProfitMargin)}%, minimum net profit {inr(n((data.rules as unknown as Row | null)?.minNetProfit))}).</p>}
                    </div>
                  ) : <Empty text="No costing saved for this tender — profitability cannot be checked." />}
                </div>
                <div>
                  <h3 className="font-display mb-2 text-sm font-bold text-[var(--navy)]">Working Capital & Financial Capacity Check</h3>
                  <div className="mb-2 grid grid-cols-2 gap-2">
                    <NumField label="Material Paid in Advance (%)" value={advancePct} onChange={setAdvancePct} />
                    <NumField label="Expected Payment Collection Period (days)" value={collectionDays} onChange={setCollectionDays} />
                  </div>
                  <div className="space-y-1 text-sm">
                    <p>EMD to be blocked: {inr(decision.capacity.emd)} · PBG required: {inr(decision.capacity.pbgNeeded)} (BG limit available: {inr(decision.capacity.bgAvailable)})</p>
                    <p>Advance Purchase (material × {advancePct}%): {inr(decision.capacity.advancePurchase)}</p>
                    <p>Operating outlay before first collection ({collectionDays} days): {inr(decision.capacity.operatingOutlay)}</p>
                    <p>Required Initial Investment: <strong>{inr(decision.capacity.emd + decision.capacity.advancePurchase)}</strong></p>
                    <p>Expected Peak Cash Requirement: <strong className="font-display text-[var(--navy)]">{inr(decision.capacity.peak)}</strong></p>
                    <p>Available Working Capital: {inr(decision.capacity.available)}</p>
                    {decision.capacity.available === 0 ? <p className="rounded-lg bg-[var(--warn-soft)] px-3 py-2 text-[var(--warn)]">Available working capital is not configured in Settings — financial feasibility cannot be confirmed.</p>
                      : decision.capacity.gap > 0 ? <p className="rounded-lg bg-[var(--bad-soft)] px-3 py-2 text-[var(--bad)]"><strong>Funding Gap: {inr(decision.capacity.gap)}.</strong> Required capital exceeds available working capital — arrange funding or do not bid.</p>
                      : <p className="rounded-lg bg-[var(--good-soft)] px-3 py-2 text-[var(--good)]">Financially feasible: peak requirement is within available working capital.</p>}
                  </div>
                </div>
                <div>
                  <h3 className="font-display mb-2 text-sm font-bold text-[var(--navy)]">How the Priority Score ({decision.score}/100) Is Calculated</h3>
                  {decision.scoreParts.map((p) => (
                    <p key={p.label} className="flex justify-between gap-2 py-0.5 text-sm"><span>{p.label} <span className="block text-xs text-[var(--dim)]">{p.why}</span></span><strong>{p.got}/{p.max}</strong></p>
                  ))}
                </div>
              </div>
            </div>
            <div>
              <h3 className="font-display mb-2 text-sm font-bold text-[var(--navy)]">Management Approval Workflow</h3>
              <div className="flex flex-wrap items-center gap-1">
                {stages.map(([label, done, detail], i) => (
                  <span key={label} className="flex items-center gap-1">
                    <span className="rounded-lg px-3 py-2 text-xs font-semibold" style={{ background: done ? "var(--navy)" : "var(--surface2)", color: done ? "#fff" : "var(--dim)", border: "1px solid var(--border)" }} title={detail}>{label}<span className="block text-[10px] font-normal opacity-80">{detail.slice(0, 60)}</span></span>
                    {i < stages.length - 1 && <span className="text-[var(--dim)]">→</span>}
                  </span>
                ))}
              </div>
              {canDecide ? (
                <div className="mt-4 grid grid-cols-1 gap-3 rounded-lg bg-[var(--surface2)] p-3 sm:grid-cols-2 lg:grid-cols-4">
                  <Field label="Your Name *"><input aria-label="Decision maker name" {...FIELDS.saveDecision.userName} className={inputCls} value={decForm.userName} onChange={(e) => setDecForm({ ...decForm, userName: e.target.value })} /></Field>
                  <Field label="Final Decision">
                    <select aria-label="Final decision" className={inputCls} value={decForm.finalDecision} onChange={(e) => setDecForm({ ...decForm, finalDecision: e.target.value })}>
                      <option value="Approved for Bidding">Approved for Bidding</option>
                      <option value="Rejected for Bidding">Rejected for Bidding</option>
                      <option value="Override — Proceed Despite Recommendation">Override — Proceed Despite Recommendation</option>
                      <option value="Override — Reject Despite Recommendation">Override — Reject Despite Recommendation</option>
                    </select>
                  </Field>
                  <Field label="Reason (required for overrides)"><input aria-label="Decision reason" {...FIELDS.saveDecision.reason} className={inputCls} value={decForm.reason} onChange={(e) => setDecForm({ ...decForm, reason: e.target.value })} placeholder="Why is this decision being taken?" /></Field>
                  <div className="flex items-end">
                    <button type="button" className={btnPrimary} disabled={!decForm.userName.trim() || decMut.isPending || (decForm.finalDecision.startsWith("Override") && !decForm.reason.trim())} onClick={() => decMut.mutate()}>
                      Record Decision
                    </button>
                  </div>
                  <p className="text-xs text-[var(--dim)] sm:col-span-2 lg:col-span-4">AI / rule recommendation at this moment: <strong>{decision.recommendation}</strong>. Any difference between it and your final decision is stored as an override with your name, role, date/time and reason. Approving sets the tender status to "Approved for Bidding".</p>
                  {msg && <p className="text-sm text-[var(--navy)] sm:col-span-2 lg:col-span-4">{msg}</p>}
                </div>
              ) : <p className="mt-3 text-sm text-[var(--warn)]">Only Super Admin and Management roles can approve, reject or override. Your current role ({currentRole}) can view this report. Switch role in the top bar to preview the approval controls.</p>}
              {tenderOverrides.length > 0 && (
                <div className="mt-3">
                  <h4 className="font-display mb-1 text-xs font-bold tracking-wide text-[var(--dim)] uppercase">Decision & Override History for this Tender</h4>
                  {tenderOverrides.map((o) => (
                    <p key={n(o.id)} className="border-b border-[var(--border)] py-1.5 text-sm"><strong>{s(o.finalDecision)}</strong> by {s(o.userName)} ({s(o.userRole)}) · {fmtDate(s(o.createdAt).slice(0, 10))} {s(o.createdAt).slice(11, 16)} · AI/rule said: {s(o.originalRecommendation)}{s(o.reason) ? ` · Reason: ${s(o.reason)}` : ""}</p>
                  ))}
                </div>
              )}
            </div>
          </div>
        )}
      </Card>
    </div>
  );
}

export function FinanceView({ data }: { data: State }) {
  const tenders = asRows(data.tenders);
  const bids = asRows(data.bids);
  const orders = asRows(data.orders);
  const expenses = asRows(data.expenses);
  const payments = asRows(data.payments);
  const costings = asRows(data.costings);
  const rules = (data.rules as unknown as Row | null) ?? null;
  const overrides = asRows(data.overrides);
  const costingBy = new Map(costings.map((c) => [n(c.tenderId), costingCalc(c)]));
  const orderActual = (o: Row) => {
    const exp = expenses.filter((e) => n(e.orderId) === n(o.id)).reduce((a, e) => a + n(e.amount), 0) + n(o.nonRecoverableGst);
    const inv = payments.filter((p) => n(p.orderId) === n(o.id) && s(p.kind) === "Invoice").reduce((a, p) => a + n(p.amount), 0);
    const rec = payments.filter((p) => n(p.orderId) === n(o.id) && s(p.kind) === "Payment").reduce((a, p) => a + n(p.amount), 0);
    const revenue = inv > 0 ? inv : n(o.awardValue);
    return { cost: exp, invoiced: inv, received: rec, revenue, profit: revenue - exp, outstanding: inv - rec };
  };
  const submitted = bids.filter((x) => s(x.approvalStage) === "Submitted");
  const wonBids = bids.filter((x) => s(x.result) === "Won");
  const totalContract = orders.reduce((a, o) => a + n(o.awardValue), 0);
  const totalRevenue = orders.reduce((a, o) => a + orderActual(o).revenue, 0);
  const estProfitAll = tenders.reduce((a, t) => a + (costingBy.get(n(t.id))?.netProfit ?? 0), 0);
  const totalActualProfit = orders.reduce((a, o) => a + orderActual(o).profit, 0);
  const totalExpenses = expenses.reduce((a, e) => a + n(e.amount), 0);
  const totalOutstanding = orders.reduce((a, o) => a + orderActual(o).outstanding, 0);
  const bt = blockedTotals(data);
  const emdBlocked = bt.emd;
  const pbgBlocked = bt.pbg;
  const months = useMemo(() => {
    const out: { month: string; revenue: number; expenses: number; profit: number; cash: number }[] = [];
    const now = new Date();
    let cum = 0;
    for (let i = 5; i >= 0; i--) {
      const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
      const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
      const rev = payments.filter((p) => s(p.kind) === "Payment" && s(p.payDate).slice(0, 7) === key).reduce((a, p) => a + n(p.amount), 0);
      const exp = expenses.filter((e) => s(e.expenseDate).slice(0, 7) === key).reduce((a, e) => a + n(e.amount), 0);
      cum += rev - exp;
      out.push({ month: d.toLocaleDateString("en-IN", { month: "short", year: "2-digit" }), revenue: Math.round(rev / 100000), expenses: Math.round(exp / 100000), profit: Math.round((rev - exp) / 100000), cash: Math.round(cum / 100000) });
    }
    return out;
  }, [payments, expenses]);
  const projectProfit = orders.map((o) => {
    const t = tenders.find((x) => n(x.id) === n(o.tenderId));
    const a = orderActual(o);
    return { name: (s(o.orderNo) || s(t?.tenderNo) || "Order").slice(0, 14), Estimated: Math.round(n(o.estimatedProfit) / 100000), Actual: Math.round(a.profit / 100000) };
  });
  const groupProfit = (key: (t: Row | undefined) => string) => {
    const map = new Map<string, number>();
    for (const o of orders) {
      const t = tenders.find((x) => n(x.id) === n(o.tenderId));
      const k = key(t) || "—";
      map.set(k, (map.get(k) ?? 0) + orderActual(o).profit);
    }
    return [...map.entries()].map(([name, v]) => ({ name: name.length > 20 ? name.slice(0, 20) + "…" : name, profit: Math.round(v / 100000) }));
  };
  const decided = bids.filter((x) => s(x.result) === "Won" || s(x.result) === "Lost");
  const winRatio = [
    { name: "Won", value: decided.filter((x) => s(x.result) === "Won").length, fill: "#43b06b" },
    { name: "Lost", value: decided.filter((x) => s(x.result) === "Lost").length, fill: "#cf222e" },
  ].filter((x) => x.value > 0);
  const chartEmpty = orders.length === 0 && payments.length === 0 && expenses.length === 0;
  return (
    <div className="space-y-5">
      <div className="grid grid-cols-2 gap-3 sm:grid-cols-3 xl:grid-cols-5">
        <Kpi label="Total Tender Opportunities" value={String(tenders.length)} />
        <Kpi label="Approved Tenders" value={String(tenders.filter((t) => s(t.status) === "Approved for Bidding").length)} sub={`${overrides.length} management decision(s) on record`} />
        <Kpi label="Bids Submitted" value={String(submitted.length)} />
        <Kpi label="Tenders Won" value={String(wonBids.length)} accent="var(--good)" />
        <Kpi label="Total Contract Value" value={inr(totalContract)} sub="awarded orders, excl. GST" />
        <Kpi label="Total Revenue Recognized" value={inr(totalRevenue)} sub="invoiced, or award value where uninvoiced — GST never counted as revenue" />
        <Kpi label="Total Estimated Profit" value={inr(estProfitAll)} sub="from saved costings" accent="var(--accent)" />
        <Kpi label="Total Actual Profit" value={inr(totalActualProfit)} accent={totalActualProfit >= 0 ? "var(--good)" : "var(--bad)"} sub="orders: revenue − actual costs" />
        <Kpi label="Total Project Expenses" value={inr(totalExpenses)} />
        <Kpi label="Total Outstanding Payments" value={inr(totalOutstanding)} accent="var(--warn)" />
        <Kpi label="Total EMD Blocked" value={inr(emdBlocked)} accent="var(--warn)" />
        <Kpi label="Total PBG Blocked" value={inr(pbgBlocked)} accent="var(--warn)" />
        <Kpi label="Available Working Capital" value={inr(Math.max(0, n(rules?.workingCapital)))} sub={n(rules?.workingCapital) === 0 ? "not configured in Settings" : "as configured in Settings"} />
        <Kpi label="Available EMD Budget" value={inr(Math.max(0, n(rules?.emdBudget) - emdBlocked))} sub={`budget ${inr(n(rules?.emdBudget))}`} />
        <Kpi label="Available Bank Guarantee Limit" value={inr(Math.max(0, n(rules?.bgLimit) - pbgBlocked))} sub={`limit ${inr(n(rules?.bgLimit))}`} />
      </div>
      {chartEmpty ? <Empty text="No financial records yet. Financial charts appear as soon as orders, expenses and payments are recorded — every figure here is computed from the database." /> : (
        <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
          <Card>
            <SectionTitle>Monthly Actual Profit & Revenue (₹ lakh, cash basis)</SectionTitle>
            <ResponsiveContainer width="100%" height={230}>
              <BarChart data={months}>
                <CartesianGrid strokeDasharray="3 3" stroke="#cfe7d2" /><XAxis dataKey="month" fontSize={12} /><YAxis fontSize={12} />
                <Tooltip formatter={(v) => [`₹${v} lakh`]} /><Legend />
                <Bar dataKey="revenue" name="Payments received" fill="#17512c" radius={[4, 4, 0, 0]} />
                <Bar dataKey="profit" name="Actual profit (received − expenses)" fill="#43b06b" radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </Card>
          <Card>
            <SectionTitle>Estimated vs Actual Profit by Project (₹ lakh)</SectionTitle>
            {projectProfit.length === 0 ? <Empty text="No orders yet." /> : (
              <ResponsiveContainer width="100%" height={230}>
                <BarChart data={projectProfit}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#cfe7d2" /><XAxis dataKey="name" fontSize={11} /><YAxis fontSize={12} />
                  <Tooltip formatter={(v) => [`₹${v} lakh`]} /><Legend />
                  <Bar dataKey="Estimated" fill="#25964a" radius={[4, 4, 0, 0]} /><Bar dataKey="Actual" fill="#43b06b" radius={[4, 4, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
            )}
          </Card>
          <Card>
            <SectionTitle>Category-wise & Department-wise Actual Profit (₹ lakh)</SectionTitle>
            <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
              <ResponsiveContainer width="100%" height={200}>
                <BarChart data={groupProfit((t) => s(t?.category))} layout="vertical">
                  <CartesianGrid strokeDasharray="3 3" stroke="#cfe7d2" /><XAxis type="number" fontSize={11} /><YAxis type="category" dataKey="name" fontSize={10} width={110} />
                  <Tooltip formatter={(v) => [`₹${v} lakh`, "Category profit"]} /><Bar dataKey="profit" fill="#17512c" radius={[0, 4, 4, 0]} />
                </BarChart>
              </ResponsiveContainer>
              <ResponsiveContainer width="100%" height={200}>
                <BarChart data={groupProfit((t) => s(t?.department))} layout="vertical">
                  <CartesianGrid strokeDasharray="3 3" stroke="#cfe7d2" /><XAxis type="number" fontSize={11} /><YAxis type="category" dataKey="name" fontSize={10} width={110} />
                  <Tooltip formatter={(v) => [`₹${v} lakh`, "Department profit"]} /><Bar dataKey="profit" fill="#25964a" radius={[0, 4, 4, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </Card>
          <Card>
            <SectionTitle>Cash Flow & Win Ratio</SectionTitle>
            <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
              <ResponsiveContainer width="100%" height={200}>
                <BarChart data={months}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#cfe7d2" /><XAxis dataKey="month" fontSize={11} /><YAxis fontSize={11} />
                  <Tooltip formatter={(v) => [`₹${v} lakh`, "Cumulative cash flow"]} /><Bar dataKey="cash" name="Cumulative cash (₹ lakh)" fill="#c77400" radius={[4, 4, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
              {winRatio.length > 0 ? (
                <ResponsiveContainer width="100%" height={200}>
                  <PieChart><Pie data={winRatio} dataKey="value" nameKey="name" innerRadius={40} outerRadius={70} paddingAngle={2}>{winRatio.map((w) => <Cell key={w.name} fill={w.fill} />)}</Pie><Tooltip /><Legend /></PieChart>
                </ResponsiveContainer>
              ) : <Empty text="No decided bids yet for the win ratio." />}
            </div>
            <p className="mt-1 text-xs text-[var(--dim)]">Estimated profit across all costed tenders: {inr(estProfitAll)} · Estimated profit booked on orders at conversion: {inr(orders.reduce((a, o) => a + n(o.estimatedProfit), 0))}.</p>
          </Card>
        </div>
      )}
    </div>
  );
}

export function OrderPnL({ data, order, canEdit }: { data: State; order: Row; canEdit: boolean }) {
  const invalidate = useInvalidate();
  const expenses = asRows(data.expenses).filter((e) => n(e.orderId) === n(order.id));
  const payments = asRows(data.payments).filter((p) => n(p.orderId) === n(order.id));
  const bid = asRows(data.bids).find((x) => n(x.tenderId) === n(order.tenderId));
  const byCat = (cats: string[]) => expenses.filter((e) => cats.includes(s(e.category))).reduce((a, e) => a + n(e.amount), 0);
  const material = byCat(["Material Purchase"]);
  const labour = byCat(["Labour"]);
  const installation = byCat(["Installation"]);
  const transport = byCat(["Transportation"]);
  const subcontractor = byCat(["Subcontractor"]);
  const bank = byCat(["Bank Charges"]);
  const finance = byCat(["Finance / Interest"]);
  const warranty = byCat(["Warranty"]);
  const amc = byCat(["AMC"]);
  const admin = byCat(["Admin"]);
  const other = byCat(["Other Expense"]);
  const directActual = material + labour + installation + transport + subcontractor;
  const totalCost = directActual + bank + finance + warranty + amc + admin + other + n(order.nonRecoverableGst);
  const invoiced = payments.filter((p) => s(p.kind) === "Invoice").reduce((a, p) => a + n(p.amount), 0);
  const received = payments.filter((p) => s(p.kind) === "Payment").reduce((a, p) => a + n(p.amount), 0);
  const revenue = invoiced > 0 ? invoiced : n(order.awardValue);
  const grossProfit = revenue - directActual;
  const netProfit = revenue - totalCost;
  const variance = netProfit - n(order.estimatedProfit);
  const overrunPct = n(order.estimatedCost) > 0 ? ((totalCost - n(order.estimatedCost)) / n(order.estimatedCost)) * 100 : 0;
  const maxOverrun = n((data.rules as unknown as Row | null)?.maxCostOverrunPct);
  const [taxForm, setTaxForm] = useState<Record<string, number> | null>(null);
  const tf = taxForm ?? { tdsDeducted: n(order.tdsDeducted), outputGst: n(order.outputGst), recoverableItc: n(order.recoverableItc), nonRecoverableGst: n(order.nonRecoverableGst) };
  const saveMut = useMutation({
    mutationFn: async () => api.saveOrder({ id: n(order.id), orderNo: s(order.orderNo), awardValue: n(order.awardValue), status: s(order.status), estimatedCost: n(order.estimatedCost), pbgAmount: n(order.pbgAmount), retention: n(order.retention), warrantyObligations: s(order.warrantyObligations), tdsDeducted: tf.tdsDeducted ?? 0, outputGst: tf.outputGst ?? 0, recoverableItc: tf.recoverableItc ?? 0, nonRecoverableGst: tf.nonRecoverableGst ?? 0 }),
    onSuccess: () => { invalidate(); setTaxForm(null); },
  });
  const stages: [string, number][] = [
    ["1 · Estimated Profit (at costing)", n(order.estimatedProfit)],
    ["2 · Quoted Profit (bid price − estimated cost)", bid ? n(bid.quotedExGst) - n(bid.estimatedCost) : 0],
    ["3 · Awarded Contract Profit (award − estimated cost)", n(order.awardValue) - n(order.estimatedCost)],
    ["4 · Actual Realized Profit (revenue − actual cost)", netProfit],
  ];
  return (
    <Card>
      <SectionTitle>Actual Profit & Loss Engine — {s(order.orderNo) || "Order"}</SectionTitle>
      <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
        <div>
          <h3 className="font-display mb-1 text-sm font-bold text-[var(--navy)]">Profit Journey (never confuse contract value with profit)</h3>
          {stages.map(([label, v], i) => (
            <p key={label} className="flex justify-between py-1 text-sm" style={i === 3 ? { fontWeight: 700 } : undefined}><span>{label}</span><span style={{ color: v >= 0 ? "var(--good)" : "var(--bad)" }}>{bid || i !== 1 ? inr(v) : "No bid recorded"}</span></p>
          ))}
          <h3 className="font-display mt-4 mb-1 text-sm font-bold text-[var(--navy)]">Actual Cost Ledger (from expense entries)</h3>
          <div className="grid grid-cols-2 gap-x-4 text-sm">
            {[["Material", material], ["Labour", labour], ["Installation", installation], ["Transportation", transport], ["Subcontractor", subcontractor], ["Bank Charges", bank], ["Finance / Interest", finance], ["Warranty", warranty], ["AMC", amc], ["Admin", admin], ["Other", other], ["Non-recoverable GST (cost)", n(order.nonRecoverableGst)]].map(([label, v]) => (
              <p key={label as string} className="flex justify-between py-0.5"><span>{label}</span><span>{inr(v as number)}</span></p>
            ))}
          </div>
          <p className="mt-1 flex justify-between border-t border-[var(--border)] pt-1 text-sm font-semibold"><span>Actual Total Project Cost</span><span>{inr(totalCost)}</span></p>
        </div>
        <div>
          <h3 className="font-display mb-1 text-sm font-bold text-[var(--navy)]">Revenue, GST & Cash</h3>
          <div className="space-y-1 text-sm">
            <p>Awarded Contract Amount (excl. GST): <strong>{inr(n(order.awardValue))}</strong></p>
            <p>Actual Revenue Recognized (excl. GST): <strong>{inr(revenue)}</strong> <span className="text-[var(--dim)]">{invoiced > 0 ? "(invoiced amount)" : "(no invoices yet — award value used)"}</span></p>
            <p>Output GST collected: {inr(n(order.outputGst))} <span className="text-[var(--dim)]">(payable to government — never revenue)</span></p>
            <p>Recoverable Input GST (ITC): {inr(n(order.recoverableItc))} <span className="text-[var(--dim)]">(excluded from cost)</span></p>
            <p>Actual Gross Profit: <strong>{inr(grossProfit)}</strong> · Actual Net Profit: <strong style={{ color: netProfit >= 0 ? "var(--good)" : "var(--bad)" }}>{inr(netProfit)}</strong></p>
            <p>Actual Profit Margin: <strong>{revenue > 0 ? ((netProfit / revenue) * 100).toFixed(1) : "0"}%</strong></p>
            <p>Estimated vs Actual Variance: <strong style={{ color: variance >= 0 ? "var(--good)" : "var(--bad)" }}>{inr(variance)}</strong></p>
            <p>Cost Overrun vs Estimate: <strong style={{ color: overrunPct > maxOverrun ? "var(--bad)" : "var(--text)" }}>{overrunPct.toFixed(1)}%</strong>{maxOverrun > 0 && overrunPct > maxOverrun ? <span className="text-[var(--bad)]"> — exceeds SAC's maximum allowed cost overrun of {maxOverrun}%</span> : null}</p>
            <p>TDS Deducted by Buyer: {inr(n(order.tdsDeducted))} · Retention Held: {inr(n(order.retention))} · PBG: {inr(n(order.pbgAmount))}</p>
            <p>Payments Received: {inr(received)} · Outstanding Receivables: <strong>{inr(invoiced - received)}</strong></p>
            <p>Cash Flow (received − actual expenses): <strong style={{ color: received - (totalCost - n(order.nonRecoverableGst)) >= 0 ? "var(--good)" : "var(--bad)" }}>{inr(received - (totalCost - n(order.nonRecoverableGst)))}</strong></p>
          </div>
          <h3 className="font-display mt-4 mb-2 text-sm font-bold text-[var(--navy)]">GST / TDS Treatment</h3>
          <div className="grid grid-cols-2 gap-2">
            <NumField label="TDS Deducted (₹)" value={tf.tdsDeducted ?? 0} onChange={(v) => setTaxForm({ ...tf, tdsDeducted: v })} disabled={!canEdit} />
            <NumField label="Output GST Collected (₹)" value={tf.outputGst ?? 0} onChange={(v) => setTaxForm({ ...tf, outputGst: v })} disabled={!canEdit} />
            <NumField label="Recoverable Input GST / ITC (₹)" value={tf.recoverableItc ?? 0} onChange={(v) => setTaxForm({ ...tf, recoverableItc: v })} disabled={!canEdit} />
            <NumField label="Non-Recoverable GST (₹)" value={tf.nonRecoverableGst ?? 0} onChange={(v) => setTaxForm({ ...tf, nonRecoverableGst: v })} disabled={!canEdit} />
          </div>
          <button type="button" className={`${btnPrimary} mt-3`} disabled={!canEdit || saveMut.isPending} onClick={() => saveMut.mutate()}>Save GST / TDS Treatment</button>
        </div>
      </div>
    </Card>
  );
}

export function BusinessRulesForm({ data, isSuperAdmin }: { data: State; isSuperAdmin: boolean }) {
  const invalidate = useInvalidate();
  const r = (data.rules as unknown as Row | null) ?? {};
  const [form, setForm] = useState<Record<string, string | number> | null>(null);
  const [cats, setCats] = useState<CatRule[] | null>(null);
  const [ruleCfg, setRuleCfg] = useState<RuleDef[] | null>(null);
  const [msg, setMsg] = useState("");
  const f: Record<string, string | number> = form ?? {
    businessCategories: s(r.businessCategories), productsServices: s(r.productsServices), operatingLocations: s(r.operatingLocations),
    minTenderValue: n(r.minTenderValue), maxTenderValue: n(r.maxTenderValue), minNetProfit: n(r.minNetProfit),
    minProfitMargin: n(r.minProfitMargin), targetProfitMargin: n(r.targetProfitMargin), preferredProfitMargin: n(r.preferredProfitMargin),
    targetAnnualProfit: n(r.targetAnnualProfit), maxCostOverrunPct: n(r.maxCostOverrunPct), maxRiskLevel: s(r.maxRiskLevel) || "Medium",
    maxProjectDurationMonths: n(r.maxProjectDurationMonths), maxPaymentDelayDays: n(r.maxPaymentDelayDays),
    preferredDepartments: s(r.preferredDepartments), preferredCategories: s(r.preferredCategories), preferredProjectTypes: s(r.preferredProjectTypes),
    preferredPaymentTerms: s(r.preferredPaymentTerms), workingCapital: n(r.workingCapital), bgLimit: n(r.bgLimit), emdBudget: n(r.emdBudget),
    manpowerCapacity: s(r.manpowerCapacity), departmentMinimums: s(r.departmentMinimums),
  };
  const catList = cats ?? categoryRules(r);
  const cfgList = ruleCfg ?? ruleConfig(r);
  const set = (k: string, v: string | number) => setForm({ ...f, [k]: v });
  const saveMut = useMutation({
    mutationFn: async () => api.saveBusinessRules({
      businessCategories: s(f.businessCategories), productsServices: s(f.productsServices), operatingLocations: s(f.operatingLocations),
      minTenderValue: n(f.minTenderValue), maxTenderValue: n(f.maxTenderValue), minNetProfit: n(f.minNetProfit),
      minProfitMargin: n(f.minProfitMargin), targetProfitMargin: n(f.targetProfitMargin), preferredProfitMargin: n(f.preferredProfitMargin),
      targetAnnualProfit: n(f.targetAnnualProfit), maxCostOverrunPct: n(f.maxCostOverrunPct), maxRiskLevel: s(f.maxRiskLevel),
      maxProjectDurationMonths: n(f.maxProjectDurationMonths), maxPaymentDelayDays: n(f.maxPaymentDelayDays),
      preferredDepartments: s(f.preferredDepartments), preferredCategories: s(f.preferredCategories), preferredProjectTypes: s(f.preferredProjectTypes),
      preferredPaymentTerms: s(f.preferredPaymentTerms), workingCapital: n(f.workingCapital), bgLimit: n(f.bgLimit), emdBudget: n(f.emdBudget),
      manpowerCapacity: s(f.manpowerCapacity), departmentMinimums: s(f.departmentMinimums),
      categoryRules: JSON.stringify(catList), rulesConfig: JSON.stringify(cfgList),
    }),
    onSuccess: () => { invalidate(); setMsg("Business rules saved. The Decision Engine, dashboard warnings and priority ranking now use these values."); },
    onError: (e) => setMsg(e instanceof Error ? e.message : "Save failed."),
  });
  const ro = !isSuperAdmin;
  return (
    <Card>
      <SectionTitle>SAC Business Rules & Tender Decision Criteria</SectionTitle>
      <p className="mb-3 text-sm text-[var(--dim)]">These rules drive the Tender Decision Engine. Defaults shown (minimum tender value ₹1 Crore, margins 15% / 20% / 25%, minimum net profit ₹15 Lakh) are starting examples — change any value and every tender is re-evaluated instantly. Tenders below the minimum are marked <strong>Not Recommended</strong>, never auto-rejected; a Super Admin can override with a recorded reason.{ro ? " Only the Super Admin role can edit these rules — switch role in the top bar to preview editing." : ""}</p>
      <h3 className="font-display mb-2 text-sm font-bold text-[var(--navy)]">Company Business Profile</h3>
      <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
        <Field label="Business Categories"><input aria-label="Business categories" {...FIELDS.saveBusinessRules.businessCategories} className={inputCls} disabled={ro} value={s(f.businessCategories)} onChange={(e) => set("businessCategories", e.target.value)} /></Field>
        <Field label="Products / Services"><input aria-label="Products and services" {...FIELDS.saveBusinessRules.productsServices} className={inputCls} disabled={ro} value={s(f.productsServices)} onChange={(e) => set("productsServices", e.target.value)} /></Field>
        <Field label="Operating Locations"><input aria-label="Operating locations" {...FIELDS.saveBusinessRules.operatingLocations} className={inputCls} disabled={ro} value={s(f.operatingLocations)} onChange={(e) => set("operatingLocations", e.target.value)} /></Field>
        <Field label="Preferred Government Departments"><input aria-label="Preferred departments" {...FIELDS.saveBusinessRules.preferredDepartments} className={inputCls} disabled={ro} value={s(f.preferredDepartments)} onChange={(e) => set("preferredDepartments", e.target.value)} /></Field>
        <Field label="Preferred Tender Categories"><input aria-label="Preferred tender categories" {...FIELDS.saveBusinessRules.preferredCategories} className={inputCls} disabled={ro} value={s(f.preferredCategories)} onChange={(e) => set("preferredCategories", e.target.value)} /></Field>
        <Field label="Preferred Project Types"><input aria-label="Preferred project types" {...FIELDS.saveBusinessRules.preferredProjectTypes} className={inputCls} disabled={ro} value={s(f.preferredProjectTypes)} onChange={(e) => set("preferredProjectTypes", e.target.value)} /></Field>
        <Field label="Preferred Payment Terms"><input aria-label="Preferred payment terms" {...FIELDS.saveBusinessRules.preferredPaymentTerms} className={inputCls} disabled={ro} value={s(f.preferredPaymentTerms)} onChange={(e) => set("preferredPaymentTerms", e.target.value)} /></Field>
        <Field label="Available Manpower Capacity"><input aria-label="Manpower capacity" {...FIELDS.saveBusinessRules.manpowerCapacity} className={inputCls} disabled={ro} value={s(f.manpowerCapacity)} onChange={(e) => set("manpowerCapacity", e.target.value)} placeholder="e.g. 4 installation teams, 25 engineers" /></Field>
      </div>
      <h3 className="font-display mt-5 mb-2 text-sm font-bold text-[var(--navy)]">Value, Profitability & Financial Limits</h3>
      <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
        <NumField label="Minimum Tender Value (₹)" value={n(f.minTenderValue)} onChange={(v) => set("minTenderValue", v)} disabled={ro} />
        <NumField label="Maximum Tender Value (₹, 0 = none)" value={n(f.maxTenderValue)} onChange={(v) => set("maxTenderValue", v)} disabled={ro} />
        <NumField label="Minimum Expected Net Profit (₹)" value={n(f.minNetProfit)} onChange={(v) => set("minNetProfit", v)} disabled={ro} />
        <NumField label="Target Annual Tender Profit (₹)" value={n(f.targetAnnualProfit)} onChange={(v) => set("targetAnnualProfit", v)} disabled={ro} />
        <NumField label="Minimum Profit Margin (%)" value={n(f.minProfitMargin)} onChange={(v) => set("minProfitMargin", v)} disabled={ro} />
        <NumField label="Target Profit Margin (%)" value={n(f.targetProfitMargin)} onChange={(v) => set("targetProfitMargin", v)} disabled={ro} />
        <NumField label="Preferred Profit Margin (%)" value={n(f.preferredProfitMargin)} onChange={(v) => set("preferredProfitMargin", v)} disabled={ro} />
        <NumField label="Maximum Allowed Cost Overrun (%)" value={n(f.maxCostOverrunPct)} onChange={(v) => set("maxCostOverrunPct", v)} disabled={ro} />
        <NumField label="Maximum Project Duration (months, 0 = none)" value={n(f.maxProjectDurationMonths)} onChange={(v) => set("maxProjectDurationMonths", v)} disabled={ro} />
        <NumField label="Maximum Acceptable Payment Delay (days, 0 = none)" value={n(f.maxPaymentDelayDays)} onChange={(v) => set("maxPaymentDelayDays", v)} disabled={ro} />
        <NumField label="Available Working Capital (₹)" value={n(f.workingCapital)} onChange={(v) => set("workingCapital", v)} disabled={ro} />
        <NumField label="Available Bank Guarantee Limit (₹)" value={n(f.bgLimit)} onChange={(v) => set("bgLimit", v)} disabled={ro} />
        <NumField label="Available EMD Budget (₹)" value={n(f.emdBudget)} onChange={(v) => set("emdBudget", v)} disabled={ro} />
        <Field label="Maximum Acceptable Project Risk">
          <select aria-label="Maximum risk level" className={inputCls} disabled={ro} value={s(f.maxRiskLevel)} onChange={(e) => set("maxRiskLevel", e.target.value)}>{["Low", "Medium", "High"].map((x) => <option key={x} value={x}>{x}</option>)}</select>
        </Field>
      </div>
      <div className="mt-3 max-w-2xl">
        <Field label="Department-wise Minimum Tender Values (one per line: Department | Amount)">
          <textarea aria-label="Department minimums" {...FIELDS.saveBusinessRules.departmentMinimums} className={inputCls} rows={3} disabled={ro} value={s(f.departmentMinimums)} onChange={(e) => set("departmentMinimums", e.target.value)} placeholder={"Railways | 5000000\nDefence | 20000000"} />
        </Field>
      </div>
      <h3 className="font-display mt-5 mb-2 text-sm font-bold text-[var(--navy)]">Category-wise Rules</h3>
      <div className="space-y-2">
        {catList.map((c, i) => (
          <div key={i} className="grid grid-cols-1 gap-2 sm:grid-cols-[1fr_1fr_1fr_auto]">
            <Field label="Category"><input aria-label={`Category ${i + 1} name`} className={inputCls} disabled={ro} value={c.category} onChange={(e) => { const next = [...catList]; next[i] = { ...c, category: e.target.value }; setCats(next); }} /></Field>
            <NumField label="Minimum Tender Value (₹)" value={c.minValue} onChange={(v) => { const next = [...catList]; next[i] = { ...c, minValue: v }; setCats(next); }} disabled={ro} />
            <NumField label="Minimum Profit Margin (%)" value={c.minMargin} onChange={(v) => { const next = [...catList]; next[i] = { ...c, minMargin: v }; setCats(next); }} disabled={ro} />
            <div className="flex items-end">{!ro && <button type="button" className={btnDanger} onClick={() => setCats(catList.filter((_, j) => j !== i))}>Remove</button>}</div>
          </div>
        ))}
        {!ro && <button type="button" className={btnGhost} onClick={() => setCats([...catList, { category: "", minValue: 0, minMargin: 15 }])}>+ Add Category Rule</button>}
      </div>
      <h3 className="font-display mt-5 mb-2 text-sm font-bold text-[var(--navy)]">18-Criteria Rule Engine — Enable / Disable / Importance / Override</h3>
      <div className="overflow-x-auto">
        <table className="w-full min-w-[560px] text-sm">
          <thead><tr className="border-b border-[var(--border)] text-left text-xs tracking-wide text-[var(--dim)] uppercase"><th className="py-2 pr-3">Rule</th><th className="py-2 pr-3">Active</th><th className="py-2 pr-3">Importance</th><th className="py-2">Override Allowed</th></tr></thead>
          <tbody>
            {cfgList.map((rc, i) => (
              <tr key={rc.key} className="border-b border-[var(--border)]">
                <td className="py-2 pr-3 font-medium">{rc.label}</td>
                <td className="py-2 pr-3"><input type="checkbox" aria-label={`${rc.label} active`} disabled={ro} checked={rc.active} onChange={(e) => { const next = [...cfgList]; next[i] = { ...rc, active: e.target.checked }; setRuleCfg(next); }} className="h-5 w-5" /></td>
                <td className="py-2 pr-3">
                  <select aria-label={`${rc.label} importance`} className={inputCls} disabled={ro} value={rc.importance} onChange={(e) => { const next = [...cfgList]; next[i] = { ...rc, importance: e.target.value }; setRuleCfg(next); }}>
                    {["Critical", "High", "Medium", "Low"].map((x) => <option key={x} value={x}>{x}</option>)}
                  </select>
                </td>
                <td className="py-2"><input type="checkbox" aria-label={`${rc.label} override allowed`} disabled={ro} checked={rc.overrideAllowed} onChange={(e) => { const next = [...cfgList]; next[i] = { ...rc, overrideAllowed: e.target.checked }; setRuleCfg(next); }} className="h-5 w-5" /></td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {msg && <p className="mt-3 rounded-lg bg-[var(--accent-soft)] px-3 py-2 text-sm text-[var(--navy)]">{msg}</p>}
      {!ro && <button type="button" className={`${btnPrimary} mt-4`} disabled={saveMut.isPending} onClick={() => saveMut.mutate()}>Save Business Rules</button>}
    </Card>
  );
}
