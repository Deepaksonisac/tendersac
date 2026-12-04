# Deployment
## Muse (delivered route)
Already deployed as a Muse web app with managed persistent DB and HTTPS. Supported route today.
## Self-hosting checklist
1. Linux VPS, Bun runtime, HTTPS reverse proxy.
2. Copy `.env.example` to `.env`; set long random `SESSION_SECRET` and DB URL. Never expose `.env`.
3. Apply `drizzle/` SQL in order 0001–0004.
4. `bun install && bun run build`; serve `client/dist/` + server-actions host shim (see README).
5. Daily DB backups, monthly restore test, one off-site copy.
