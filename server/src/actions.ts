import { defineAction, z, type ActionsModule, type Ctx } from "./local-runtime";
import { asc, desc, eq } from "drizzle-orm";
import * as schema from "./schema";
import { getDocument } from "pdfjs-dist/legacy/build/pdf.mjs";
import { WorkerMessageHandler } from "pdfjs-dist/legacy/build/pdf.worker.mjs";
import { PDFDocument, StandardFonts, rgb, type PDFFont, type PDFPage } from "pdf-lib";

// PDF.js runs its worker logic on the main thread inside the actions
// runtime: importing the legacy worker entry registers
// globalThis.pdfjsWorker, which PDF.js detects and uses instead of loading
// a separate worker file (which a bundled server cannot do).
const pdfGlobal = globalThis as unknown as { pdfjsWorker?: { WorkerMessageHandler: unknown } };
if (!pdfGlobal.pdfjsWorker) pdfGlobal.pdfjsWorker = { WorkerMessageHandler };

function getDb(ctx: Ctx) {
  return ctx.db<typeof schema>();
}
type Db = ReturnType<typeof getDb>;

async function log(db: Db, action: string, entity: string, detail: string) {
  await db.insert(schema.auditLogs).values({ action, entity, detail });
}

const okResponse = z.object({ ok: z.literal(true) });
type Ok = z.infer<typeof okResponse>;

// Text caps are generous on purpose: AI extraction copies real GeM clause
// text verbatim (quantity strings, eligibility clauses, tech specs), and a
// cap set for hand-typed values made REVIEW & SAVE fail validation on real
// documents. SQLite TEXT columns are unbounded, so these caps only guard
// against pathological payloads.
const tenderInput = z.object({
  tenderNo: z.string().trim().min(1).max(120),
  refNo: z.string().max(300).default(""),
  title: z.string().trim().min(1).max(1000),
  department: z.string().max(1000).default(""),
  buyer: z.string().max(1000).default(""),
  category: z.string().max(500).default(""),
  productCategory: z.string().max(500).default(""),
  tenderType: z.string().max(300).default(""),
  procurementType: z.string().max(300).default(""),
  location: z.string().max(1000).default(""),
  deliveryLocation: z.string().max(1000).default(""),
  quantity: z.string().max(2000).default(""),
  estValue: z.number().min(0).default(0),
  docFee: z.number().min(0).default(0),
  emdAmount: z.number().min(0).default(0),
  emdExemption: z.string().max(2000).default(""),
  status: z.string().max(60).default("New"),
  publishedDate: z.string().max(20).default(""),
  downloadStart: z.string().max(20).default(""),
  clarificationStart: z.string().max(20).default(""),
  clarificationEnd: z.string().max(20).default(""),
  preBidDate: z.string().max(20).default(""),
  submissionStart: z.string().max(20).default(""),
  deadline: z.string().max(20).default(""),
  techOpening: z.string().max(20).default(""),
  finOpening: z.string().max(20).default(""),
  resultDate: z.string().max(20).default(""),
  minTurnover: z.number().min(0).default(0),
  reqExperienceYears: z.number().min(0).default(0),
  similarWork: z.string().max(8000).default(""),
  workOrdersReq: z.string().max(4000).default(""),
  completionCertReq: z.string().max(4000).default(""),
  oemRequired: z.number().int().min(0).max(1).default(0),
  manufacturerAuth: z.string().max(4000).default(""),
  gstRequired: z.number().int().min(0).max(1).default(0),
  panRequired: z.number().int().min(0).max(1).default(0),
  msmeRequired: z.string().max(1000).default(""),
  startupExemption: z.string().max(1000).default(""),
  techQualification: z.string().max(8000).default(""),
  finQualification: z.string().max(8000).default(""),
  certificationsRequired: z.string().max(4000).default(""),
  emdValidity: z.string().max(1000).default(""),
  pbgAmount: z.number().min(0).default(0),
  pbgTerms: z.string().max(4000).default(""),
  securityDeposit: z.string().max(4000).default(""),
  paymentTerms: z.string().max(8000).default(""),
  advanceTerms: z.string().max(4000).default(""),
  deliveryPenalty: z.string().max(4000).default(""),
  liquidatedDamages: z.string().max(4000).default(""),
  warrantyPeriod: z.string().max(1000).default(""),
  amcRequirements: z.string().max(4000).default(""),
  additionalFinancial: z.string().max(8000).default(""),
  techSpecs: z.string().max(20000).default(""),
  brandRequirements: z.string().max(4000).default(""),
  modelRequirements: z.string().max(4000).default(""),
  standardsRequired: z.string().max(4000).default(""),
  installationReq: z.string().max(8000).default(""),
  testingReq: z.string().max(8000).default(""),
  commissioningReq: z.string().max(8000).default(""),
  afterSales: z.string().max(4000).default(""),
  submissionInstructions: z.string().max(8000).default(""),
  specialTerms: z.string().max(8000).default(""),
  risks: z.string().max(8000).default(""),
  extractionConfidence: z.number().min(0).max(100).default(0),
  summary: z.string().max(12000).default(""),
  sourceFileName: z.string().max(300).default(""),
  fieldSources: z.string().max(20000).default("{}"),
  notes: z.string().max(8000).default(""),
});
type TenderInput = z.infer<typeof tenderInput>;

// BOQ lines extracted from a tender document, saved together with the tender
// so the tender dashboard shows its item schedule immediately after upload.
const boqItemInput = z.object({
  itemNo: z.string().max(40).default(""),
  description: z.string().max(1000).default(""),
  productName: z.string().max(300).default(""),
  specs: z.string().max(2000).default(""),
  unit: z.string().max(40).default("Nos"),
  qty: z.number().min(0).default(0),
  estRate: z.number().min(0).default(0),
});

// pdf-lib's standard Helvetica only encodes WinAnsi text, so the summary PDF
// transliterates the rupee sign and common typographic characters, then drops
// anything still outside the encodable range instead of failing the build.
function pdfSafe(v: string): string {
  return v
    .replace(/₹/g, "Rs. ")
    .replace(/[–—]/g, "-")
    .replace(/[‘’]/g, "'")
    .replace(/[“”]/g, '"')
    .replace(/•/g, "-")
    .replace(/[^\x20-\x7E\n]/g, "");
}

function pdfWrap(text: string, font: PDFFont, size: number, maxWidth: number): string[] {
  const out: string[] = [];
  for (const para of text.split("\n")) {
    const words = para.split(/\s+/).filter((w) => w.length > 0);
    if (words.length === 0) { out.push(""); continue; }
    let line = "";
    for (const w of words) {
      const trial = line ? `${line} ${w}` : w;
      if (font.widthOfTextAtSize(trial, size) <= maxWidth) { line = trial; continue; }
      if (line) out.push(line);
      line = w;
    }
    if (line) out.push(line);
  }
  return out;
}

const inrPdf = (v: number): string => `Rs. ${Math.round(v).toLocaleString("en-IN")}`;
function fmtDatePdf(iso: string): string {
  if (!iso) return "-";
  const d = new Date(`${iso.slice(0, 10)}T00:00:00`);
  if (Number.isNaN(d.getTime())) return iso;
  return d.toLocaleDateString("en-IN", { day: "2-digit", month: "2-digit", year: "numeric" }).replace(/\//g, "-");
}

function costingMath(c: typeof schema.costings.$inferSelect) {
  const direct = c.material + c.labour + c.installation + c.transport + c.accessories + c.subcontractor + c.otherDirect;
  const indirect = c.admin + c.finance + c.bank + c.processing + c.warrantyProv + c.amcProv + c.contingency + c.otherOverhead;
  const totalCost = direct + indirect + c.nonRecoverableGst;
  const grossProfit = c.sellingExGst - direct;
  const netProfit = c.sellingExGst - totalCost;
  const margin = c.sellingExGst > 0 ? (netProfit / c.sellingExGst) * 100 : 0;
  const markup = totalCost > 0 ? (netProfit / totalCost) * 100 : 0;
  const gstAmount = (c.sellingExGst * c.gstRate) / 100;
  return { direct, indirect, totalCost, grossProfit, netProfit, margin, markup, gstAmount, totalQuote: c.sellingExGst + gstAmount };
}

export const Actions = {
  getState: defineAction({
    description: "Loads the complete SAC India tender ERP state: company profile, tenders, BOQ, costings, bids, securities, documents, orders, expenses, payments, users and audit log.",
    request: z.object({}),
    response: z.object({
      profile: z.object({
        id: z.number(), name: z.string(), address: z.string(), phone: z.string(), email: z.string(), website: z.string(),
        gstin: z.string(), pan: z.string(), msmeStatus: z.string(), udyam: z.string(), annualTurnover: z.number(),
        yearsExperience: z.number(), similarProjects: z.number(), certifications: z.string(), oemAuthorizations: z.string(),
        defaultGstRate: z.number(), notifyEmail: z.string(), emailReminders: z.number(),
      }).nullable(),
      tenders: z.array(z.record(z.string(), z.unknown())),
      boqItems: z.array(z.record(z.string(), z.unknown())),
      quotes: z.array(z.record(z.string(), z.unknown())),
      costings: z.array(z.record(z.string(), z.unknown())),
      bids: z.array(z.record(z.string(), z.unknown())),
      securities: z.array(z.record(z.string(), z.unknown())),
      documents: z.array(z.record(z.string(), z.unknown())),
      orders: z.array(z.record(z.string(), z.unknown())),
      expenses: z.array(z.record(z.string(), z.unknown())),
      payments: z.array(z.record(z.string(), z.unknown())),
      users: z.array(z.record(z.string(), z.unknown())),
      audit: z.array(z.record(z.string(), z.unknown())),
      rules: z.record(z.string(), z.unknown()).nullable(),
      overrides: z.array(z.record(z.string(), z.unknown())),
    }),
    async handler(ctx, _args?: unknown) {
      const db = ctx.db<typeof schema>();
      const [profile, tenders, boqItems, quotes, costings, bids, securities, documents, orders, expenses, payments, users, audit, rulesRows, overrides] = await Promise.all([
        db.select().from(schema.companyProfile),
        db.select().from(schema.tenders).orderBy(desc(schema.tenders.id)),
        db.select().from(schema.boqItems).orderBy(asc(schema.boqItems.id)),
        db.select().from(schema.supplierQuotes).orderBy(asc(schema.supplierQuotes.id)),
        db.select().from(schema.costings),
        db.select().from(schema.bids).orderBy(desc(schema.bids.id)),
        db.select().from(schema.securities).orderBy(asc(schema.securities.id)),
        db.select().from(schema.documents).orderBy(desc(schema.documents.id)),
        db.select().from(schema.orders).orderBy(desc(schema.orders.id)),
        db.select().from(schema.expenses).orderBy(asc(schema.expenses.id)),
        db.select().from(schema.payments).orderBy(asc(schema.payments.id)),
        db.select().from(schema.appUsers).orderBy(asc(schema.appUsers.id)),
        db.select().from(schema.auditLogs).orderBy(desc(schema.auditLogs.id)).limit(200),
        db.select().from(schema.businessRules),
        db.select().from(schema.decisionOverrides).orderBy(desc(schema.decisionOverrides.id)),
      ]);
      const ser = (rows: Record<string, unknown>[]) => rows.map((r) => {
        const out: Record<string, unknown> = {};
        for (const [k, v] of Object.entries(r)) out[k] = v instanceof Date ? v.toISOString() : v;
        return out;
      });
      const p = profile[0];
      return {
        profile: p ? { ...p } : null,
        tenders: ser(tenders as unknown as Record<string, unknown>[]),
        boqItems: ser(boqItems as unknown as Record<string, unknown>[]),
        quotes: ser(quotes as unknown as Record<string, unknown>[]),
        costings: ser(costings as unknown as Record<string, unknown>[]),
        bids: ser(bids as unknown as Record<string, unknown>[]),
        securities: ser(securities as unknown as Record<string, unknown>[]),
        documents: ser(documents as unknown as Record<string, unknown>[]),
        orders: ser(orders as unknown as Record<string, unknown>[]),
        expenses: ser(expenses as unknown as Record<string, unknown>[]),
        payments: ser(payments as unknown as Record<string, unknown>[]),
        users: ser(users as unknown as Record<string, unknown>[]),
        audit: ser(audit as unknown as Record<string, unknown>[]),
        rules: rulesRows[0] ? (rulesRows[0] as unknown as Record<string, unknown>) : null,
        overrides: ser(overrides as unknown as Record<string, unknown>[]),
      };
    },
  }),

  saveProfile: defineAction({
    description: "Saves the SAC India company profile and ERP settings used by the eligibility checker.",
    request: z.object({
      name: z.string().trim().min(1).max(200), address: z.string().max(500).default(""), phone: z.string().max(120).default(""),
      email: z.string().max(200).default(""), website: z.string().max(200).default(""), gstin: z.string().max(30).default(""),
      pan: z.string().max(20).default(""), msmeStatus: z.string().max(120).default(""), udyam: z.string().max(60).default(""),
      annualTurnover: z.number().min(0).default(0), yearsExperience: z.number().min(0).default(0), similarProjects: z.number().int().min(0).default(0),
      certifications: z.string().max(2000).default(""), oemAuthorizations: z.string().max(2000).default(""),
      defaultGstRate: z.number().min(0).max(40).default(18), notifyEmail: z.string().max(200).default(""),
      emailReminders: z.number().int().min(0).max(1).default(0),
    }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      const existing = await db.select().from(schema.companyProfile);
      if (existing.length === 0) await db.insert(schema.companyProfile).values({ id: 1, ...args });
      else await db.update(schema.companyProfile).set({ ...args }).where(eq(schema.companyProfile.id, 1));
      await log(db, "Profile updated", "Company Profile", args.name);
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  createTender: defineAction({
    description: "Creates a tender record (with any BOQ lines extracted from its document). If the Bid Number is already saved, returns the existing tender with alreadyExists=true instead of failing, so re-uploading the same document opens the saved tender rather than erroring or duplicating it.",
    request: tenderInput.extend({ boqItems: z.array(boqItemInput).max(100).default([]) }),
    response: z.object({ id: z.number(), alreadyExists: z.boolean() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const { boqItems, ...tenderArgs } = args;
      const dup = await db.select().from(schema.tenders).where(eq(schema.tenders.tenderNo, tenderArgs.tenderNo));
      const existing = dup[0];
      if (existing) {
        // Re-upload of an already-saved tender is NOT an error: hand back
        // the saved record so the user lands on its dashboard and can choose
        // to update it with the freshly extracted details.
        await log(db, "Tender re-uploaded", "Tender", `${tenderArgs.tenderNo} was already saved (ID ${existing.id}) — existing record opened, no duplicate created`);
        ctx.invalidateQueries();
        return { id: existing.id, alreadyExists: true };
      }
      const [row] = await db.insert(schema.tenders).values({ ...tenderArgs }).returning({ id: schema.tenders.id });
      if (!row) throw new Error("createTender failed");
      for (const it of boqItems) {
        await db.insert(schema.boqItems).values({
          tenderId: row.id, itemNo: it.itemNo, description: it.description,
          productName: it.productName || it.description, specs: it.specs, unit: it.unit || "Nos", qty: it.qty, estRate: it.estRate,
        });
      }
      await log(db, "Tender created", "Tender", `${tenderArgs.tenderNo} — ${tenderArgs.title}${boqItems.length > 0 ? ` (${boqItems.length} BOQ lines)` : ""}`);
      ctx.invalidateQueries();
      return { id: row.id, alreadyExists: false };
    },
  }),

  updateTender: defineAction({
    description: "Updates any field of an existing tender, including its workflow status. Extracted BOQ lines passed with the update are added only when the tender has no BOQ lines yet, so re-upload updates never duplicate them.",
    request: tenderInput.extend({ id: z.number().int().positive(), boqItems: z.array(boqItemInput).max(100).default([]) }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      const { id, boqItems, ...rest } = args;
      const dup = await db.select().from(schema.tenders).where(eq(schema.tenders.tenderNo, rest.tenderNo));
      if (dup.length > 0 && dup[0]?.id !== id) throw new Error(`Bid Number "${rest.tenderNo}" is already used by another tender.`);
      await db.update(schema.tenders).set({ ...rest, updatedAt: new Date() }).where(eq(schema.tenders.id, id));
      if (boqItems.length > 0) {
        const existingItems = await db.select().from(schema.boqItems).where(eq(schema.boqItems.tenderId, id));
        if (existingItems.length === 0) {
          for (const it of boqItems) {
            await db.insert(schema.boqItems).values({
              tenderId: id, itemNo: it.itemNo, description: it.description,
              productName: it.productName || it.description, specs: it.specs, unit: it.unit || "Nos", qty: it.qty, estRate: it.estRate,
            });
          }
        }
      }
      await log(db, "Tender updated", "Tender", `${rest.tenderNo} — status: ${rest.status}`);
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  deleteTender: defineAction({
    description: "Deletes a tender and its BOQ, costing, bids, securities and order records.",
    request: z.object({ id: z.number().int().positive() }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      const items = await db.select().from(schema.boqItems).where(eq(schema.boqItems.tenderId, args.id));
      for (const it of items) await db.delete(schema.supplierQuotes).where(eq(schema.supplierQuotes.boqItemId, it.id));
      const ords = await db.select().from(schema.orders).where(eq(schema.orders.tenderId, args.id));
      for (const o of ords) {
        await db.delete(schema.expenses).where(eq(schema.expenses.orderId, o.id));
        await db.delete(schema.payments).where(eq(schema.payments.orderId, o.id));
      }
      await db.delete(schema.boqItems).where(eq(schema.boqItems.tenderId, args.id));
      await db.delete(schema.costings).where(eq(schema.costings.tenderId, args.id));
      await db.delete(schema.bids).where(eq(schema.bids.tenderId, args.id));
      await db.delete(schema.securities).where(eq(schema.securities.tenderId, args.id));
      await db.delete(schema.orders).where(eq(schema.orders.tenderId, args.id));
      await db.delete(schema.tenders).where(eq(schema.tenders.id, args.id));
      await log(db, "Tender deleted", "Tender", `ID ${args.id}`);
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  extractPdfText: defineAction({
    description: "Parses an uploaded tender PDF with PDF.js and returns its text layer page by page (with [Page N] markers) for AI extraction. Scanned/image PDFs with no text layer return empty text.",
    request: z.object({
      fileName: z.string().max(300).default(""),
      fileBase64: z.string().max(20000000),
    }),
    response: z.object({ text: z.string(), pages: z.number() }),
    async handler(_ctx, args) {
      const bytes = Uint8Array.from(atob(args.fileBase64), (c) => c.charCodeAt(0));
      const task = getDocument({ data: bytes, isEvalSupported: false });
      try {
        const pdf = await task.promise;
        const pageCount = Math.min(pdf.numPages, 200);
        const pages: string[] = [];
        for (let p = 1; p <= pageCount; p++) {
          const page = await pdf.getPage(p);
          const content = await page.getTextContent();
          let text = "";
          for (const item of content.items) {
            if (!("str" in item)) continue;
            text += item.str;
            text += item.hasEOL ? "\n" : " ";
          }
          pages.push(`[Page ${p}]\n${text}`);
        }
        const joined = pages.join("\n").replace(/[ \t]+/g, " ").trim();
        return { text: joined.length > 40 ? joined.slice(0, 115000) : "", pages: pdf.numPages };
      } finally {
        await task.destroy().catch(() => undefined);
      }
    },
  }),

  extractTender: defineAction({
    description: "Runs AI extraction over uploaded tender document text and returns structured fields with per-field page hints and confidence; missing data returns Not Found.",
    request: z.object({
      fileName: z.string().max(300).default(""),
      text: z.string().max(120000),
    }),
    response: z.object({
      fields: z.record(z.string(), z.string()),
      fieldPages: z.record(z.string(), z.string()),
      confidence: z.number(),
      summary: z.string(),
      boqSummary: z.string(),
      boqItems: z.array(z.object({ description: z.string(), qty: z.number(), unit: z.string(), specs: z.string() })),
      note: z.string(),
    }),
    async handler(ctx, args) {
      if (args.text.trim().length < 40) {
        return {
          fields: {}, fieldPages: {}, confidence: 0, summary: "", boqSummary: "", boqItems: [],
          note: "No readable text could be extracted from this file (it may be a scanned image PDF or a binary format). Nothing was invented — paste the document text or fill the review form manually; every field will show Not Found until you enter it.",
        };
      }
      const fieldSchema = z.object({
        tenderNo: z.string(), refNo: z.string(), title: z.string(), department: z.string(), buyer: z.string(),
        category: z.string(), productCategory: z.string(), tenderType: z.string(), procurementType: z.string(),
        location: z.string(), deliveryLocation: z.string(), quantity: z.string(), estValue: z.string(),
        docFee: z.string(), emdAmount: z.string(), emdExemption: z.string(),
        publishedDate: z.string(), downloadStart: z.string(), clarificationStart: z.string(), clarificationEnd: z.string(),
        preBidDate: z.string(), submissionStart: z.string(), deadline: z.string(), techOpening: z.string(), finOpening: z.string(), resultDate: z.string(),
        minTurnover: z.string(), reqExperienceYears: z.string(), similarWork: z.string(), workOrdersReq: z.string(),
        completionCertReq: z.string(), oemRequired: z.string(), manufacturerAuth: z.string(), gstRequired: z.string(),
        panRequired: z.string(), msmeRequired: z.string(), startupExemption: z.string(), techQualification: z.string(),
        finQualification: z.string(), certificationsRequired: z.string(),
        emdValidity: z.string(), pbgAmount: z.string(), pbgTerms: z.string(), securityDeposit: z.string(),
        paymentTerms: z.string(), advanceTerms: z.string(), deliveryPenalty: z.string(), liquidatedDamages: z.string(),
        warrantyPeriod: z.string(), amcRequirements: z.string(), additionalFinancial: z.string(),
        techSpecs: z.string(), brandRequirements: z.string(), modelRequirements: z.string(), standardsRequired: z.string(),
        installationReq: z.string(), testingReq: z.string(), commissioningReq: z.string(), afterSales: z.string(),
        submissionInstructions: z.string(), specialTerms: z.string(), risks: z.string(),
        confidence: z.number(), fieldPages: z.record(z.string(), z.string()), summary: z.string(), boqSummary: z.string(),
        boqItems: z.array(z.object({ description: z.string(), qty: z.number(), unit: z.string(), specs: z.string() })),
      });
      const result = await ctx.inference.complete(
        `You are extracting structured data from an Indian government / GeM tender document. Extract ONLY information that is explicitly present in the document text below. NEVER invent, guess or infer values. For any field not explicitly present, return the exact string "Not Found". Money fields (estValue, docFee, emdAmount, pbgAmount, minTurnover): return digits only, no commas, no currency symbol; "Not Found" if absent. Date fields: return YYYY-MM-DD if a date is explicitly present, else "Not Found". Boolean-style fields (oemRequired, gstRequired, panRequired): return "Yes", "No", or "Not Found" strictly from the text. fieldPages: the document text is divided into pages by "[Page N]" markers; for each field you found, give the N of the page where the value appears, otherwise an empty string. confidence: 0-100 overall confidence that the extracted values are accurate. boqSummary: one short paragraph summarising any BOQ / item schedule found, or "Not Found".

GeM bid documents use these exact labels — map them as follows:
- "Bid Number" (e.g. GEM/2026/B/8336600) → tenderNo; the "Dated" printed beside it → publishedDate.
- "Bid End Date/Time" → deadline; "Bid Opening Date/Time" → techOpening. Dates are printed DD-MM-YYYY with times — convert to YYYY-MM-DD.
- "Department Name" → department; "Office Name" (and the "Beneficiary") → buyer; "Organisation Name" → append to buyer if no office name; "Ministry/State Name" → location. Copy department, organisation and buyer names EXACTLY as printed (e.g. "Department Of Panchayati Raj") — never reword, translate or normalise them.
- "Item Category" → category; when the document prints no separate tender title, use the Item Category list as the title. "Primary product category" → productCategory.
- "Type of Bid" (e.g. Two Packet Bid) → tenderType; "Bid to RA enabled: Yes" → procurementType "Reverse Auction enabled".
- "Total Quantity" → quantity: give the total AND the per-item breakdown, e.g. "4044 total — Camera for CCTV System (V3): 42 pieces; Ethernet Cables: 4000 meter; Video Recorder for CCTV System (V2): 2 pieces".
- "EMD Amount" → emdAmount (digits only). "ePBG Percentage(%)" with its duration in months → pbgTerms, e.g. "5% for 6 months"; pbgAmount stays "Not Found" unless a rupee amount is printed. "Bid Offer Validity (From End Date)" in days → emdValidity as "Bid offer validity: N days" only if no EMD validity is printed.
- "Document required from seller" → submissionInstructions: copy that list verbatim.
- "Payments shall be made to the Seller within N days of ... (CRAC)" → paymentTerms.
- Consignee address and delivery days → deliveryLocation, e.g. "GRAM PANCHAYAT IYAVA, 382170 — delivery in 15 days".
- "Past Performance" percentage and the experience-criteria text (supply of similar category products for a % of bid quantity) → similarWork.
- Buyer Added ATC clauses → specialTerms. A turnover clause such as "BIDDER TURNOVER SHOULD BE TWICE THEN BID VALUE" → finQualification verbatim; minTurnover stays "Not Found" unless a rupee figure is printed — never calculate it from the bid value.
- "BIDDER SHOULD SUBMIT EMD COMPULSARY FOR QUALIFICATION" or an OEM Authorization Certificate in the documents-required list → oemRequired only when OEM/manufacturer authorization is required; manufacturerAuth = the authorization requirement text.
- The "Comprehensive Warranty (Year)" specification → warrantyPeriod with the minimum stated, e.g. "Comprehensive warranty 2 years or higher".
- Certifications named in the ATC or specifications (ISO 9001, BIS registration, STQC ER) → certificationsRequired.
- GeM bid documents do NOT print an estimated bid value: estValue must be "Not Found" unless a labelled estimated value amount is explicitly printed. Never estimate it from quantities.
boqItems: one entry per item in the item schedule — the sections headed "<Item Name> ( <qty> pieces )" or "( <qty> meter )" and the consignee quantity tables confirm the same quantities. description = item name exactly as printed, qty = the printed quantity as a number, unit = the printed unit word (pieces, meter, etc.), specs = a one-line summary of the key specification only when stated (e.g. "4MP bullet IP camera" / "CAT 6 UTP" / "32-channel"), else "".
summary: a clear plain-language executive summary of this tender document, 180-260 words, written as 3-4 short paragraphs separated by blank lines, in simple professional English a manager can read in one minute. Cover, in order: (1) what is being procured and by whom (buyer, department, place), including the main items and quantities; (2) the money — estimated value, EMD, ePBG/performance security, payment terms — writing "not stated in the document" for any of these the document does not print, never estimating them; (3) the key dates — published, bid submission deadline, bid opening; (4) the main eligibility conditions and documents a bidder must submit, and any notable special terms, warranty or risks. Use ONLY facts from the document; never invent values, dates or conditions.

DOCUMENT (${args.fileName}):\n${args.text.slice(0, 60000)}`,
        { schema: fieldSchema },
      );
      const { confidence, fieldPages, summary, boqSummary, boqItems, ...fields } = result;
      return { fields: fields as Record<string, string>, fieldPages, confidence, summary, boqSummary, boqItems, note: "AI extraction complete. Review every field, correct anything wrong, then use REVIEW & SAVE TENDER. Fields marked Not Found were not present in the document." };
    },
  }),

  generateTenderSummary: defineAction({
    description: "Generates (or regenerates) a plain-language AI summary of a saved tender from its stored extracted record and BOQ lines, and saves it on the tender. Uses only stored data — anything the document did not state is reported as not stated, never invented.",
    request: z.object({ tenderId: z.number().int().positive() }),
    response: z.object({ summary: z.string() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const rows = await db.select().from(schema.tenders).where(eq(schema.tenders.id, args.tenderId));
      const t = rows[0];
      if (!t) throw new Error("Tender not found.");
      const items = await db.select().from(schema.boqItems).where(eq(schema.boqItems.tenderId, args.tenderId));
      const money = (v: number) => (v > 0 ? `Rs. ${v.toLocaleString("en-IN")}` : "Not stated in document");
      const txt = (v: string) => (v.trim() ? v.trim() : "Not stated in document");
      const facts = [
        `Bid Number: ${t.tenderNo}`,
        `Title: ${t.title}`,
        `Department: ${txt(t.department)}`,
        `Buyer: ${txt(t.buyer)}`,
        `Category: ${txt(t.category || t.productCategory)}`,
        `Tender type: ${txt(t.tenderType)}`,
        `Location: ${txt(t.location)}`,
        `Delivery location: ${txt(t.deliveryLocation)}`,
        `Quantity: ${txt(t.quantity)}`,
        `Estimated tender value: ${money(t.estValue)}`,
        `EMD amount: ${money(t.emdAmount)}`,
        `Performance security / ePBG: ${t.pbgTerms ? t.pbgTerms : money(t.pbgAmount)}`,
        `Published date: ${t.publishedDate || "Not stated in document"}`,
        `Bid submission deadline: ${t.deadline || "Not stated in document"}`,
        `Bid opening date: ${t.techOpening || "Not stated in document"}`,
        `Payment terms: ${txt(t.paymentTerms)}`,
        `Warranty: ${txt(t.warrantyPeriod)}`,
        `Minimum turnover required: ${t.minTurnover > 0 ? money(t.minTurnover) : txt(t.finQualification)}`,
        `Similar work / experience required: ${txt(t.similarWork)}`,
        `Required certifications: ${txt(t.certificationsRequired)}`,
        `Documents required from seller: ${txt(t.submissionInstructions)}`,
        `Special terms: ${txt(t.specialTerms)}`,
        `Identified risks: ${txt(t.risks)}`,
        items.length > 0
          ? `BOQ items:\n${items.map((i, ix) => `${ix + 1}. ${i.description || i.productName} — qty ${i.qty} ${i.unit}${i.specs ? ` (${i.specs})` : ""}`).join("\n")}`
          : "BOQ items: none saved for this tender",
      ].join("\n");
      const result = await ctx.inference.complete(
        `Write a clear plain-language executive summary of this government tender for the management of Secure Automation Consultants (SAC India), 180-260 words, as 3-4 short paragraphs separated by blank lines, in simple professional English a manager can read in one minute. Cover in order: (1) what is being procured and by whom (buyer, department, place), including the main items and quantities; (2) the money — estimated value, EMD, performance security, payment terms — repeating "not stated in the document" wherever the facts below say so, never estimating or inventing a figure; (3) the key dates — published, submission deadline, opening; (4) the main eligibility conditions, documents the bidder must submit, warranty and any notable special terms or risks. Use ONLY the facts below.\n\nTENDER FACTS (extracted from the tender document and stored in the ERP):\n${facts}`,
        { schema: z.object({ summary: z.string() }) },
      );
      const summary = result.summary.trim().slice(0, 12000);
      if (!summary) throw new Error("The summary could not be generated. Please try again.");
      await db.update(schema.tenders).set({ summary, updatedAt: new Date() }).where(eq(schema.tenders.id, args.tenderId));
      await log(db, "Tender summary generated", "Tender", `${t.tenderNo} — AI summary regenerated from stored record`);
      ctx.invalidateQueries();
      return { summary };
    },
  }),

  getTenderSummaryPdf: defineAction({
    description: "Builds a downloadable PDF of a tender's summary — SAC header, key facts, the AI summary and BOQ lines — stores it, and returns a URL the user can open and save at any time.",
    request: z.object({ tenderId: z.number().int().positive() }),
    response: z.object({ url: z.string(), fileName: z.string() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const rows = await db.select().from(schema.tenders).where(eq(schema.tenders.id, args.tenderId));
      const t = rows[0];
      if (!t) throw new Error("Tender not found.");
      const items = await db.select().from(schema.boqItems).where(eq(schema.boqItems.tenderId, args.tenderId));

      const doc = await PDFDocument.create();
      const helv = await doc.embedFont(StandardFonts.Helvetica);
      const helvBold = await doc.embedFont(StandardFonts.HelveticaBold);
      const NAVY = rgb(0.07, 0.24, 0.13);
      const BLUE = rgb(0.145, 0.588, 0.29);
      const DARK = rgb(0.08, 0.16, 0.10);
      const DIM = rgb(0.36, 0.45, 0.38);
      const LINE = rgb(0.82, 0.91, 0.83);
      const PAGE_W = 595.28;
      const PAGE_H = 841.89;
      const MARGIN = 48;
      const CONTENT_W = PAGE_W - MARGIN * 2;
      let page: PDFPage = doc.addPage([PAGE_W, PAGE_H]);
      let y = PAGE_H - MARGIN;

      const newPage = () => { page = doc.addPage([PAGE_W, PAGE_H]); y = PAGE_H - MARGIN; };
      const ensure = (h: number) => { if (y - h < MARGIN) newPage(); };
      const draw = (text: string, opts: { size?: number; font?: PDFFont; color?: ReturnType<typeof rgb>; gap?: number; indent?: number } = {}) => {
        const size = opts.size ?? 10.5;
        const font = opts.font ?? helv;
        const lines = pdfWrap(pdfSafe(text), font, size, CONTENT_W - (opts.indent ?? 0));
        for (const ln of lines) {
          ensure(size + 4);
          if (ln) page.drawText(ln, { x: MARGIN + (opts.indent ?? 0), y: y - size, size, font, color: opts.color ?? DARK });
          y -= size + 4;
        }
        y -= opts.gap ?? 2;
      };
      const heading = (text: string) => {
        ensure(30);
        y -= 8;
        page.drawText(pdfSafe(text.toUpperCase()), { x: MARGIN, y: y - 12, size: 11, font: helvBold, color: NAVY });
        y -= 18;
        page.drawLine({ start: { x: MARGIN, y }, end: { x: PAGE_W - MARGIN, y }, thickness: 0.75, color: LINE });
        y -= 8;
      };
      const kvRow = (label: string, value: string) => {
        const labelW = 150;
        const valLines = pdfWrap(pdfSafe(value || "-"), helv, 10.5, CONTENT_W - labelW);
        const h = Math.max(1, valLines.length) * 14.5 + 3;
        ensure(h);
        page.drawText(pdfSafe(label), { x: MARGIN, y: y - 10.5, size: 9, font: helvBold, color: DIM });
        valLines.forEach((ln, ix) => {
          if (ln) page.drawText(ln, { x: MARGIN + labelW, y: y - 10.5 - ix * 14.5, size: 10.5, font: helv, color: DARK });
        });
        y -= h;
      };

      // Header band
      page.drawRectangle({ x: 0, y: PAGE_H - 64, width: PAGE_W, height: 64, color: NAVY });
      page.drawText("SAC INDIA", { x: MARGIN, y: PAGE_H - 40, size: 17, font: helvBold, color: rgb(1, 1, 1) });
      page.drawText("Secure Automation Consultants  |  Tender Summary", { x: MARGIN, y: PAGE_H - 56, size: 9.5, font: helv, color: rgb(0.78, 0.92, 0.80) });
      const genLabel = `Generated ${fmtDatePdf(new Date().toISOString().slice(0, 10))}`;
      page.drawText(genLabel, { x: PAGE_W - MARGIN - helv.widthOfTextAtSize(genLabel, 9.5), y: PAGE_H - 40, size: 9.5, font: helv, color: rgb(0.78, 0.92, 0.80) });
      y = PAGE_H - 88;

      draw(t.title || t.tenderNo, { size: 15, font: helvBold, color: NAVY, gap: 0 });
      draw(`Bid Number: ${t.tenderNo}${t.refNo ? `  |  Ref: ${t.refNo}` : ""}  |  Status: ${t.status}`, { size: 10, color: BLUE, gap: 4 });

      heading("Key Facts");
      kvRow("Department", t.department);
      kvRow("Buyer", t.buyer);
      kvRow("Category", t.category || t.productCategory);
      kvRow("Estimated Value", t.estValue > 0 ? inrPdf(t.estValue) : "Not stated in document");
      kvRow("EMD Amount", t.emdAmount > 0 ? inrPdf(t.emdAmount) : "Not stated in document");
      kvRow("Performance Security", t.pbgTerms || (t.pbgAmount > 0 ? inrPdf(t.pbgAmount) : "Not stated in document"));
      kvRow("Published Date", fmtDatePdf(t.publishedDate));
      kvRow("Submission Deadline", fmtDatePdf(t.deadline));
      kvRow("Bid Opening", fmtDatePdf(t.techOpening));
      kvRow("Delivery Location", t.deliveryLocation || t.location);
      kvRow("Quantity", t.quantity);
      kvRow("Payment Terms", t.paymentTerms);
      kvRow("Warranty", t.warrantyPeriod);

      heading("Tender Summary");
      if (t.summary.trim()) {
        for (const para of t.summary.split(/\n\s*\n/)) draw(para.trim(), { gap: 6 });
      } else {
        draw("No summary has been generated for this tender yet. Open the tender in the SAC India ERP and use Generate Summary — this PDF will then include it.", { color: DIM });
      }

      if (items.length > 0) {
        heading("BOQ Lines From The Document");
        items.forEach((it, ix) => {
          draw(`${ix + 1}. ${it.description || it.productName} — Qty ${it.qty} ${it.unit}${it.specs ? ` — ${it.specs}` : ""}`, { gap: 1 });
        });
      }

      y -= 10;
      ensure(28);
      page.drawLine({ start: { x: MARGIN, y: y + 12 }, end: { x: PAGE_W - MARGIN, y: y + 12 }, thickness: 0.75, color: LINE });
      draw("Generated from the tender record stored in the SAC India Tender Management ERP. Figures are exactly as extracted from the tender document; anything the document did not state is shown as not stated.", { size: 8.5, color: DIM });

      const bytes = await doc.save();
      const key = `summaries/tender-${t.id}-summary.pdf`;
      await ctx.blobs.put(key, bytes, { contentType: "application/pdf" });
      const url = await ctx.blobs.getUrl(key);
      const fileName = `SAC-Tender-Summary-${t.tenderNo.replace(/[^\w-]+/g, "-")}.pdf`;
      await log(db, "Summary PDF downloaded", "Tender", `${t.tenderNo} — summary PDF generated`);
      return { url, fileName };
    },
  }),

  saveBoqItem: defineAction({
    description: "Creates or updates one BOQ item with item-wise cost components for a tender.",
    request: z.object({
      id: z.number().int().optional(),
      tenderId: z.number().int().positive(),
      itemNo: z.string().max(40).default(""), description: z.string().max(1000).default(""), productName: z.string().max(300).default(""),
      specs: z.string().max(2000).default(""), make: z.string().max(200).default(""), model: z.string().max(200).default(""),
      unit: z.string().max(40).default("Nos"), qty: z.number().min(0).default(0), estRate: z.number().min(0).default(0),
      purchase: z.number().min(0).default(0), transport: z.number().min(0).default(0), loading: z.number().min(0).default(0),
      installation: z.number().min(0).default(0), labour: z.number().min(0).default(0), cabling: z.number().min(0).default(0),
      configuration: z.number().min(0).default(0), testing: z.number().min(0).default(0), misc: z.number().min(0).default(0),
      warrantyProvision: z.number().min(0).default(0), otherCost: z.number().min(0).default(0),
    }),
    response: z.object({ id: z.number() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const { id, ...rest } = args;
      if (id) {
        await db.update(schema.boqItems).set(rest).where(eq(schema.boqItems.id, id));
        return { id };
      }
      const [row] = await db.insert(schema.boqItems).values(rest).returning({ id: schema.boqItems.id });
      if (!row) throw new Error("saveBoqItem failed");
      ctx.invalidateQueries();
      return { id: row.id };
    },
  }),

  deleteBoqItem: defineAction({
    description: "Deletes a BOQ item and its supplier quotations.",
    request: z.object({ id: z.number().int().positive() }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      await db.delete(schema.supplierQuotes).where(eq(schema.supplierQuotes.boqItemId, args.id));
      await db.delete(schema.boqItems).where(eq(schema.boqItems.id, args.id));
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  importBoqText: defineAction({
    description: "Uses AI to parse pasted BOQ text (from Excel/PDF) into structured BOQ rows for a tender.",
    request: z.object({ tenderId: z.number().int().positive(), text: z.string().min(10).max(60000) }),
    response: z.object({ count: z.number() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const parsed = await ctx.inference.complete(
        `Parse the following bill-of-quantities text from an Indian tender document into rows. Extract only what is present; use empty strings / 0 for anything absent. Never invent items.\n\n${args.text.slice(0, 40000)}`,
        {
          schema: z.object({
            items: z.array(z.object({
              itemNo: z.string(), description: z.string(), productName: z.string(), specs: z.string(),
              make: z.string(), model: z.string(), unit: z.string(), qty: z.number(), estRate: z.number(),
            })),
          }),
        },
      );
      let count = 0;
      for (const it of parsed.items) {
        await db.insert(schema.boqItems).values({
          tenderId: args.tenderId, itemNo: it.itemNo, description: it.description, productName: it.productName,
          specs: it.specs, make: it.make, model: it.model, unit: it.unit || "Nos", qty: it.qty, estRate: it.estRate,
        });
        count++;
      }
      await log(db, "BOQ imported", "BOQ", `${count} items for tender ${args.tenderId}`);
      ctx.invalidateQueries();
      return { count };
    },
  }),

  saveQuote: defineAction({
    description: "Adds or updates a supplier quotation against a BOQ item.",
    request: z.object({
      id: z.number().int().optional(), boqItemId: z.number().int().positive(),
      supplier: z.string().trim().min(1).max(200), price: z.number().min(0).default(0), remarks: z.string().max(500).default(""),
    }),
    response: z.object({ id: z.number() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const { id, ...rest } = args;
      if (id) { await db.update(schema.supplierQuotes).set(rest).where(eq(schema.supplierQuotes.id, id)); return { id }; }
      const [row] = await db.insert(schema.supplierQuotes).values(rest).returning({ id: schema.supplierQuotes.id });
      if (!row) throw new Error("saveQuote failed");
      ctx.invalidateQueries();
      return { id: row.id };
    },
  }),

  deleteQuote: defineAction({
    description: "Deletes a supplier quotation.",
    request: z.object({ id: z.number().int().positive() }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      await db.delete(schema.supplierQuotes).where(eq(schema.supplierQuotes.id, args.id));
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  saveCosting: defineAction({
    description: "Saves the full direct/indirect/GST costing sheet for a tender (one costing per tender).",
    request: z.object({
      tenderId: z.number().int().positive(),
      material: z.number().min(0).default(0), labour: z.number().min(0).default(0), installation: z.number().min(0).default(0),
      transport: z.number().min(0).default(0), accessories: z.number().min(0).default(0), subcontractor: z.number().min(0).default(0),
      otherDirect: z.number().min(0).default(0), admin: z.number().min(0).default(0), finance: z.number().min(0).default(0),
      bank: z.number().min(0).default(0), processing: z.number().min(0).default(0), warrantyProv: z.number().min(0).default(0),
      amcProv: z.number().min(0).default(0), contingency: z.number().min(0).default(0), otherOverhead: z.number().min(0).default(0),
      gstRate: z.number().min(0).max(40).default(18), inputGstRecoverable: z.number().min(0).default(0),
      nonRecoverableGst: z.number().min(0).default(0), tdsRate: z.number().min(0).max(40).default(0),
      otherDeductions: z.number().min(0).default(0), sellingExGst: z.number().min(0).default(0), desiredMargin: z.number().min(0).max(95).default(10),
    }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      const existing = await db.select().from(schema.costings).where(eq(schema.costings.tenderId, args.tenderId));
      if (existing.length > 0) await db.update(schema.costings).set(args).where(eq(schema.costings.tenderId, args.tenderId));
      else await db.insert(schema.costings).values(args);
      await log(db, "Costing saved", "Costing", `Tender ${args.tenderId}, quote ex-GST ₹${args.sellingExGst}`);
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  saveBid: defineAction({
    description: "Creates or updates a bid record (approval workflow, submission, result) for a tender.",
    request: z.object({
      id: z.number().int().optional(), tenderId: z.number().int().positive(),
      submissionDate: z.string().max(20).default(""), quotedExGst: z.number().min(0).default(0), gstRate: z.number().min(0).max(40).default(18),
      estimatedCost: z.number().min(0).default(0), approvalStage: z.string().max(40).default("Prepared"),
      emdSubmitted: z.number().int().min(0).max(1).default(0), emdMode: z.string().max(120).default(""),
      securityDetails: z.string().max(500).default(""), techStatus: z.string().max(40).default("Pending"),
      finStatus: z.string().max(40).default("Pending"), position: z.string().max(40).default(""),
      result: z.string().max(20).default("Pending"), competitorL1: z.number().min(0).default(0),
      awardValue: z.number().min(0).default(0), lossReason: z.string().max(1000).default(""),
      techRejection: z.string().max(1000).default(""), finRejection: z.string().max(1000).default(""),
      remarks: z.string().max(1000).default(""),
    }),
    response: z.object({ id: z.number() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const { id, ...rest } = args;
      if (id) {
        await db.update(schema.bids).set(rest).where(eq(schema.bids.id, id));
        await log(db, "Bid updated", "Bid", `Tender ${rest.tenderId} — stage ${rest.approvalStage}, result ${rest.result}`);
        ctx.invalidateQueries();
        return { id };
      }
      const [row] = await db.insert(schema.bids).values(rest).returning({ id: schema.bids.id });
      if (!row) throw new Error("saveBid failed");
      await log(db, "Bid created", "Bid", `Tender ${rest.tenderId}`);
      ctx.invalidateQueries();
      return { id: row.id };
    },
  }),

  deleteBid: defineAction({
    description: "Deletes a bid record.",
    request: z.object({ id: z.number().int().positive() }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      await db.delete(schema.bids).where(eq(schema.bids.id, args.id));
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  saveSecurity: defineAction({
    description: "Creates or updates an EMD or PBG (performance security) record for a tender.",
    request: z.object({
      id: z.number().int().optional(), tenderId: z.number().int().positive(), kind: z.string().max(10).default("EMD"),
      amount: z.number().min(0).default(0), mode: z.string().max(120).default(""), reference: z.string().max(200).default(""),
      issueDate: z.string().max(20).default(""), expiryDate: z.string().max(20).default(""), status: z.string().max(30).default("Blocked"),
    }),
    response: z.object({ id: z.number() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const { id, ...rest } = args;
      if (id) { await db.update(schema.securities).set(rest).where(eq(schema.securities.id, id)); ctx.invalidateQueries(); return { id }; }
      const [row] = await db.insert(schema.securities).values(rest).returning({ id: schema.securities.id });
      if (!row) throw new Error("saveSecurity failed");
      await log(db, `${rest.kind} recorded`, "Security", `Tender ${rest.tenderId} ₹${rest.amount}`);
      ctx.invalidateQueries();
      return { id: row.id };
    },
  }),

  deleteSecurity: defineAction({
    description: "Deletes an EMD/PBG record.",
    request: z.object({ id: z.number().int().positive() }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      await db.delete(schema.securities).where(eq(schema.securities.id, args.id));
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  saveDocument: defineAction({
    description: "Adds a document record to the repository, optionally storing an uploaded file (PDF/image) in secure blob storage.",
    request: z.object({
      id: z.number().int().optional(),
      tenderId: z.number().int().positive().nullable().default(null),
      docType: z.string().max(80).default("Other"), name: z.string().trim().min(1).max(300),
      expiryDate: z.string().max(20).default(""), owner: z.string().max(120).default(""),
      verified: z.number().int().min(0).max(1).default(0),
      fileBase64: z.string().max(14000000).optional(), fileName: z.string().max(300).default(""), mimeType: z.string().max(120).default(""),
    }),
    response: z.object({ id: z.number() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const { id, fileBase64, ...rest } = args;
      let blobKey = "";
      if (fileBase64) {
        blobKey = `docs/${Date.now()}-${Math.random().toString(36).slice(2, 9)}`;
        const bytes = Uint8Array.from(atob(fileBase64), (c) => c.charCodeAt(0));
        await ctx.blobs.put(blobKey, bytes, { contentType: rest.mimeType || "application/octet-stream" });
      }
      if (id) {
        const patch: Record<string, unknown> = { tenderId: rest.tenderId, docType: rest.docType, name: rest.name, expiryDate: rest.expiryDate, owner: rest.owner, verified: rest.verified };
        if (blobKey) { patch.blobKey = blobKey; patch.fileName = rest.fileName; patch.mimeType = rest.mimeType; }
        await db.update(schema.documents).set(patch).where(eq(schema.documents.id, id));
        ctx.invalidateQueries();
        return { id };
      }
      const [row] = await db.insert(schema.documents).values({
        tenderId: rest.tenderId, docType: rest.docType, name: rest.name, expiryDate: rest.expiryDate,
        owner: rest.owner, verified: rest.verified, blobKey, fileName: rest.fileName, mimeType: rest.mimeType,
      }).returning({ id: schema.documents.id });
      if (!row) throw new Error("saveDocument failed");
      await log(db, "Document added", "Document", rest.name);
      ctx.invalidateQueries();
      return { id: row.id };
    },
  }),

  getDocumentUrl: defineAction({
    description: "Returns a URL for previewing/downloading a stored document file.",
    request: z.object({ id: z.number().int().positive() }),
    response: z.object({ url: z.string(), mimeType: z.string(), fileName: z.string() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const rows = await db.select().from(schema.documents).where(eq(schema.documents.id, args.id));
      const doc = rows[0];
      if (!doc || !doc.blobKey) throw new Error("No file is stored for this document record.");
      const url = await ctx.blobs.getUrl(doc.blobKey);
      return { url, mimeType: doc.mimeType, fileName: doc.fileName };
    },
  }),

  deleteDocument: defineAction({
    description: "Deletes a document record and its stored file.",
    request: z.object({ id: z.number().int().positive() }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      const rows = await db.select().from(schema.documents).where(eq(schema.documents.id, args.id));
      if (rows[0]?.blobKey) await ctx.blobs.delete(rows[0].blobKey);
      await db.delete(schema.documents).where(eq(schema.documents.id, args.id));
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  convertToOrder: defineAction({
    description: "Converts a won tender into an order record for actual cost and profit tracking.",
    request: z.object({
      tenderId: z.number().int().positive(), orderNo: z.string().max(120).default(""),
      awardValue: z.number().min(0).default(0), estimatedCost: z.number().min(0).default(0),
      pbgAmount: z.number().min(0).default(0), retention: z.number().min(0).default(0),
      warrantyObligations: z.string().max(1000).default(""),
    }),
    response: z.object({ id: z.number() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const existing = await db.select().from(schema.orders).where(eq(schema.orders.tenderId, args.tenderId));
      if (existing.length > 0) throw new Error("This tender already has an order record.");
      const [row] = await db.insert(schema.orders).values({
        ...args, status: "Active", estimatedProfit: args.awardValue - args.estimatedCost,
      }).returning({ id: schema.orders.id });
      if (!row) throw new Error("convertToOrder failed");
      await db.update(schema.tenders).set({ status: "Order Received", updatedAt: new Date() }).where(eq(schema.tenders.id, args.tenderId));
      await log(db, "Order created", "Order", `Tender ${args.tenderId}, award ₹${args.awardValue}`);
      ctx.invalidateQueries();
      return { id: row.id };
    },
  }),

  saveOrder: defineAction({
    description: "Updates an order record (status, award value, PBG, retention, warranty).",
    request: z.object({
      id: z.number().int().positive(), orderNo: z.string().max(120).default(""), awardValue: z.number().min(0).default(0),
      status: z.string().max(40).default("Active"), estimatedCost: z.number().min(0).default(0),
      pbgAmount: z.number().min(0).default(0), retention: z.number().min(0).default(0), warrantyObligations: z.string().max(1000).default(""),
      tdsDeducted: z.number().min(0).default(0), outputGst: z.number().min(0).default(0),
      recoverableItc: z.number().min(0).default(0), nonRecoverableGst: z.number().min(0).default(0),
    }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      const { id, ...rest } = args;
      await db.update(schema.orders).set({ ...rest, estimatedProfit: rest.awardValue - rest.estimatedCost }).where(eq(schema.orders.id, id));
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  saveExpense: defineAction({
    description: "Adds or updates an actual project expense against an order.",
    request: z.object({
      id: z.number().int().optional(), orderId: z.number().int().positive(), category: z.string().max(80).default("Material Purchase"),
      description: z.string().max(500).default(""), amount: z.number().min(0).default(0), expenseDate: z.string().max(20).default(""),
    }),
    response: z.object({ id: z.number() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const { id, ...rest } = args;
      if (id) { await db.update(schema.expenses).set(rest).where(eq(schema.expenses.id, id)); ctx.invalidateQueries(); return { id }; }
      const [row] = await db.insert(schema.expenses).values(rest).returning({ id: schema.expenses.id });
      if (!row) throw new Error("saveExpense failed");
      ctx.invalidateQueries();
      return { id: row.id };
    },
  }),

  deleteExpense: defineAction({
    description: "Deletes an order expense entry.",
    request: z.object({ id: z.number().int().positive() }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      await db.delete(schema.expenses).where(eq(schema.expenses.id, args.id));
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  savePayment: defineAction({
    description: "Adds or updates an invoice or received payment against an order.",
    request: z.object({
      id: z.number().int().optional(), orderId: z.number().int().positive(), kind: z.string().max(20).default("Invoice"),
      refNo: z.string().max(120).default(""), amount: z.number().min(0).default(0), payDate: z.string().max(20).default(""),
      remarks: z.string().max(500).default(""),
    }),
    response: z.object({ id: z.number() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const { id, ...rest } = args;
      if (id) { await db.update(schema.payments).set(rest).where(eq(schema.payments.id, id)); ctx.invalidateQueries(); return { id }; }
      const [row] = await db.insert(schema.payments).values(rest).returning({ id: schema.payments.id });
      if (!row) throw new Error("savePayment failed");
      ctx.invalidateQueries();
      return { id: row.id };
    },
  }),

  deletePayment: defineAction({
    description: "Deletes an invoice/payment entry.",
    request: z.object({ id: z.number().int().positive() }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      await db.delete(schema.payments).where(eq(schema.payments.id, args.id));
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  saveUser: defineAction({
    description: "Adds or updates an ERP user with one of the six SAC roles.",
    request: z.object({
      id: z.number().int().optional(), name: z.string().trim().min(1).max(160), email: z.string().max(200).default(""),
      role: z.string().max(40).default("Viewer"), active: z.number().int().min(0).max(1).default(1),
    }),
    response: z.object({ id: z.number() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const { id, ...rest } = args;
      if (id) { await db.update(schema.appUsers).set(rest).where(eq(schema.appUsers.id, id)); ctx.invalidateQueries(); return { id }; }
      const [row] = await db.insert(schema.appUsers).values(rest).returning({ id: schema.appUsers.id });
      if (!row) throw new Error("saveUser failed");
      ctx.invalidateQueries();
      return { id: row.id };
    },
  }),

  deleteUser: defineAction({
    description: "Removes an ERP user record.",
    request: z.object({ id: z.number().int().positive() }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      await db.delete(schema.appUsers).where(eq(schema.appUsers.id, args.id));
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),


  saveBusinessRules: defineAction({
    description: "Saves SAC India's business rules, financial limits, category minimums and the 18-criteria rule engine configuration (Super Admin settings).",
    request: z.object({
      businessCategories: z.string().max(2000).default(""), productsServices: z.string().max(2000).default(""), operatingLocations: z.string().max(1000).default(""),
      minTenderValue: z.number().min(0).default(10000000), maxTenderValue: z.number().min(0).default(0),
      minNetProfit: z.number().min(0).default(1500000), minProfitMargin: z.number().min(0).max(95).default(15),
      targetProfitMargin: z.number().min(0).max(95).default(20), preferredProfitMargin: z.number().min(0).max(95).default(25),
      targetAnnualProfit: z.number().min(0).default(0), maxCostOverrunPct: z.number().min(0).max(100).default(10),
      maxRiskLevel: z.string().max(20).default("Medium"), maxProjectDurationMonths: z.number().min(0).default(0),
      maxPaymentDelayDays: z.number().min(0).default(0), preferredDepartments: z.string().max(1000).default(""),
      preferredCategories: z.string().max(1000).default(""), preferredProjectTypes: z.string().max(1000).default(""),
      preferredPaymentTerms: z.string().max(500).default(""), workingCapital: z.number().min(0).default(0),
      bgLimit: z.number().min(0).default(0), emdBudget: z.number().min(0).default(0),
      manpowerCapacity: z.string().max(500).default(""), categoryRules: z.string().max(8000).default("[]"),
      departmentMinimums: z.string().max(4000).default(""), rulesConfig: z.string().max(12000).default("[]"),
    }),
    response: okResponse,
    async handler(ctx, args): Promise<Ok> {
      const db = ctx.db<typeof schema>();
      const existing = await db.select().from(schema.businessRules);
      if (existing.length === 0) await db.insert(schema.businessRules).values({ id: 1, ...args });
      else await db.update(schema.businessRules).set({ ...args }).where(eq(schema.businessRules.id, 1));
      await log(db, "Business rules updated", "Settings", `Min tender value ₹${args.minTenderValue}, min margin ${args.minProfitMargin}%`);
      ctx.invalidateQueries();
      return { ok: true };
    },
  }),

  saveDecision: defineAction({
    description: "Records a management approval, rejection or override decision for a tender, with the original AI/rule recommendation and the reason.",
    request: z.object({
      tenderId: z.number().int().positive(), userName: z.string().max(160).default(""), userRole: z.string().max(60).default(""),
      originalRecommendation: z.string().max(120).default(""), finalDecision: z.string().trim().min(1).max(120),
      reason: z.string().max(2000).default(""),
    }),
    response: z.object({ id: z.number() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const [row] = await db.insert(schema.decisionOverrides).values(args).returning({ id: schema.decisionOverrides.id });
      if (!row) throw new Error("saveDecision failed");
      const t = await db.select().from(schema.tenders).where(eq(schema.tenders.id, args.tenderId));
      if (t[0]) {
        const next = args.finalDecision === "Approved for Bidding" ? "Approved for Bidding" : args.finalDecision === "Rejected for Bidding" ? "On Hold" : t[0].status;
        await db.update(schema.tenders).set({ status: next, updatedAt: new Date() }).where(eq(schema.tenders.id, args.tenderId));
      }
      await log(db, "Management decision", "Decision", `Tender ${args.tenderId}: ${args.finalDecision} (AI/rule said: ${args.originalRecommendation || "—"}) — ${args.reason}`);
      ctx.invalidateQueries();
      return { id: row.id };
    },
  }),

  assistantQuery: defineAction({
    description: "Answers a question about tenders, bids, profit, documents or deadlines using only the ERP's stored records.",
    request: z.object({ question: z.string().trim().min(2).max(500) }),
    response: z.object({ answer: z.string() }),
    async handler(ctx, args) {
      const db = ctx.db<typeof schema>();
      const [profile, tenders, boqItems, costings, bids, securities, documents, orders, expenses, payments] = await Promise.all([
        db.select().from(schema.companyProfile),
        db.select().from(schema.tenders),
        db.select().from(schema.boqItems),
        db.select().from(schema.costings),
        db.select().from(schema.bids),
        db.select().from(schema.securities),
        db.select().from(schema.documents),
        db.select().from(schema.orders),
        db.select().from(schema.expenses),
        db.select().from(schema.payments),
      ]);
      const costingByTender = new Map(costings.map((c) => [c.tenderId, costingMath(c)]));
      const summary = {
        today: new Date().toISOString().slice(0, 10),
        company: profile[0] ? { turnover: profile[0].annualTurnover, experienceYears: profile[0].yearsExperience, gstinSet: !!profile[0].gstin, panSet: !!profile[0].pan, msme: profile[0].msmeStatus } : null,
        tenders: tenders.map((t) => ({
          id: t.id, no: t.tenderNo, title: t.title, dept: t.department, category: t.category, status: t.status,
          estValue: t.estValue, deadline: t.deadline, emd: t.emdAmount,
          costing: costingByTender.get(t.id) ? { quoteExGst: costings.find((c) => c.tenderId === t.id)?.sellingExGst, netProfit: costingByTender.get(t.id)?.netProfit, marginPct: Math.round((costingByTender.get(t.id)?.margin ?? 0) * 10) / 10 } : null,
        })),
        bids: bids.map((b) => ({ tenderId: b.tenderId, quotedExGst: b.quotedExGst, stage: b.approvalStage, result: b.result, position: b.position, emdSubmitted: !!b.emdSubmitted })),
        securities: securities.map((s) => ({ tenderId: s.tenderId, kind: s.kind, amount: s.amount, status: s.status, expiry: s.expiryDate })),
        documents: documents.map((d) => ({ name: d.name, type: d.docType, tenderId: d.tenderId, verified: !!d.verified, expiry: d.expiryDate })),
        orders: orders.map((o) => {
          const exp = expenses.filter((e) => e.orderId === o.id).reduce((s, e) => s + e.amount, 0);
          const inv = payments.filter((p) => p.orderId === o.id && p.kind === "Invoice").reduce((s, p) => s + p.amount, 0);
          const rec = payments.filter((p) => p.orderId === o.id && p.kind === "Payment").reduce((s, p) => s + p.amount, 0);
          return { tenderId: o.tenderId, awardValue: o.awardValue, estimatedProfit: o.estimatedProfit, actualCost: exp, invoiced: inv, received: rec, actualProfit: o.awardValue - exp };
        }),
        topBoqItems: [...boqItems].map((i) => ({ tenderId: i.tenderId, desc: i.description || i.productName, qty: i.qty, landedUnit: i.purchase + i.transport + i.loading + i.installation + i.labour + i.cabling + i.configuration + i.testing + i.misc + i.warrantyProvision + i.otherCost })).sort((a, b) => b.qty * b.landedUnit - a.qty * a.landedUnit).slice(0, 10),
      };
      const answer = await ctx.inference.complete(
        `You are the AI Tender Assistant inside SAC India's Tender Management ERP. Answer the user's question using ONLY the stored ERP data given below. Use Indian Rupee formatting (₹) and DD-MM-YYYY dates. If the data needed is not in the records, say clearly that it is not available in the stored records. Never invent figures, tender names, dates or competitor information. For hypothetical calculations (e.g. "profit if we bid at ₹X"), compute from the stored estimated cost of the relevant tender if one is identifiable, and state the cost basis you used; if no costing exists, say so.\n\nQUESTION: ${args.question}\n\nSTORED ERP DATA:\n${JSON.stringify(summary).slice(0, 30000)}`,
        { schema: z.string() },
      );
      return { answer };
    },
  }),
} satisfies ActionsModule;

export type { TenderInput };
