# Database
Centralised relational schema — `server/src/schema.ts` (Drizzle, SQLite dialect).
Entities: users/roles, company profile, business rules + category rules, tenders, tender documents, extracted fields, eligibility checks, compliance requirements, BOQ items, supplier quotations, costing records, bid records/documents, EMD records, PBG records, tender results, orders, project expenses, invoices, payments, notifications, audit logs. Unique Bid Number prevents duplicates. Migrations: 0001 initial, 0002 tender ERP schema, 0003 business rules/decision engine, 0004 tender summary.
