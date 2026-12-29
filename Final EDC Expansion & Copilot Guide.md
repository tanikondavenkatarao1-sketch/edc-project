# HIPAA & 21 CFR Part 11 Compliant EDC System (BE/BA & Clinical Trials)

> **MASTER RULES FOR GITHUB COPILOT PRO (READ FIRST):**
> 1. **Direct Code Updates Only:** Do NOT give lengthy explanations, lectures, or ask the user to review complex technical plans before coding. Directly update the code and implement the features.
> 2. **Protect Existing Code:** Never delete, overwrite, or break any existing features, routes, or business logic in the current codebase. Always add new features as separate modules/files or safe extensions.
> 3. **Keep Node.js (`server.js`):** Continue using the existing **Node.js (`server.js`)** backend and existing frontend stack. Do NOT rewrite the backend in Python or any other language. Organize new backend features cleanly into separate folders (`routes/`, `middleware/`, `services/`, `db/`) and import them into `server.js`.
> 4. **Local-First & Cloud-Ready (AWS/Azure):** Keep everything runnable on **localhost** right now (zero cloud cost). Use environment variables (`.env`) for Database, Storage, Auth, and Encryption so the completed app can be deployed to **AWS or Azure** later without rewriting code.
> 5. **Target Standards:** Match or exceed Medidata Rave capabilities while adhering to HIPAA, 21 CFR Part 11, ALCOA+, and GAMP 5.

---

### Stage 1: Stack Alignment & Modular Architecture
Keep the existing frontend and `server.js` backend intact. Connect cleanly to PostgreSQL (local for dev, AWS Aurora/Azure PostgreSQL ready for prod) and object storage (local folder/mock for dev, AWS S3 Object Lock/Azure Blob Immutable Storage ready for prod) using `.env` variables.

**Copy-Paste Prompt for Copilot:**
> @workspace Follow the Master Rules in README.md and implement **Stage 1**. Do not give lengthy explanations. Directly update the code without deleting or breaking any existing routes or logic. Keep Node.js (`server.js`) and the existing frontend stack. Organize new code into clean folders (`routes/`, `middleware/`, `services/`, `db/`). Configure local PostgreSQL and local file storage using `.env` variables so it is ready for future AWS or Azure deployment. Fix only errors or missing connections.

---

### Stage 2: Security, RBAC & Encryption
Add API security (`helmet`, `cors`, `rate-limit`), encryption-at-rest helpers, TLS 1.3 ready configs, Role-Based Access Control (Admin, Investigator, CRA, Data Manager), and MFA-ready authentication (local/dev friendly now, ready for AWS KMS/Cognito or Azure Key Vault/Entra ID in production).

**Copy-Paste Prompt for Copilot:**
> @workspace Follow the Master Rules in README.md and implement **Stage 2**. Do not give lengthy explanations. Directly update the code without breaking existing login or features. Add `helmet`, `cors`, rate limiting, Role-Based Access Control (`middleware/rbac.js`), encryption helpers, and MFA-ready authentication via `.env` variables suitable for localhost now and AWS/Azure later.

---

### Stage 3: 21 CFR Part 11 & Immutable Audit Trails
Implement mandatory re-authentication (password/PIN confirmation) for electronic signatures. Ensure all database mutations automatically write to an immutable audit trail table capturing user ID, timestamp, old value, new value, and reason for change.

**Copy-Paste Prompt for Copilot:**
> @workspace Follow the Master Rules in README.md and implement **Stage 3**. Do not give lengthy explanations. Directly update the code while keeping existing forms and logic intact. Add `middleware/audit.js` for immutable audit trail logging on every data change (user ID, timestamp, old value, new value, reason) and enforce mandatory re-authentication for electronic signatures.

---

### Stage 4: Core EDC Engine (Medidata Rave Equivalent)
Build dynamic eCRF versioning, real-time edit checks, query management workflows (Open/Answered/Resolved), and Source Data Verification (SDV) flags as modular routes (`routes/ecrf.js`, `routes/queries.js`).

**Copy-Paste Prompt for Copilot:**
> @workspace Follow the Master Rules in README.md and implement **Stage 4**. Do not give lengthy explanations. Directly update the code and build on top of existing form creation features without removing them. Add eCRF versioning, real-time edit checks, query management (Open/Answered/Resolved), and SDV flags in clean new modules imported into `server.js`.

---

### Stage 5: BE/BA Specific Module
Implement specific modules (`routes/beba.js`) for crossover/replicate study designs, PK sampling schedule deviation tracking, and sample chain-of-custody barcode scanning.

**Copy-Paste Prompt for Copilot:**
> @workspace Follow the Master Rules in README.md and implement **Stage 5**. Do not give lengthy explanations. Directly update the code without modifying existing unrelated modules. Add the BE/BA module as new screens/APIs (`routes/beba.js`) covering crossover/replicate designs, PK sampling deviation tracking, and chain-of-custody barcode workflows.

---

### Stage 6: Clinical Trial Module
Add randomization/IWRS hooks, IP (Investigational Product) accountability tracking, visit window tracking, and MedDRA/WHODrug coding dictionary structures for adverse events (AE/SAE) in `routes/clinical.js`.

**Copy-Paste Prompt for Copilot:**
> @workspace Follow the Master Rules in README.md and implement **Stage 6**. Do not give lengthy explanations. Directly update the code while keeping all previous stages working. Add the Clinical Trial module (`routes/clinical.js`) covering randomization/IWRS, IP accountability, visit window tracking, and AE/SAE reporting with MedDRA/WHODrug dictionary support.

---

### Stage 7: Automated Validation & GAMP 5 Docs
Establish automated basic tests to verify nothing is broken and generate GAMP 5 validation document templates (URS, FDS, IQ/OQ/PQ) inside a `/docs` folder.

**Copy-Paste Prompt for Copilot:**
> @workspace Follow the Master Rules in README.md and implement **Stage 7**. Do not give lengthy explanations. Directly add automated basic tests to ensure existing and new routes work properly, and generate GAMP 5 validation document templates (URS, FDS, IQ/OQ/PQ) inside a `/docs` folder.

---

### Stage 8: Operational Readiness & Cloud Deployment Prep
Prepare structured logging, `/health` endpoint, monitoring hooks (ready for AWS CloudWatch or Azure Monitor in production), backup/disaster recovery documentation, and a simple AWS/Azure deployment guide.

**Copy-Paste Prompt for Copilot:**
> @workspace Follow the Master Rules in README.md and implement **Stage 8**. Do not give lengthy explanations. Directly add structured logging, a `/health` check endpoint, and a simple deployment guide for future AWS or Azure deployment and backups. Ensure the entire app still runs cleanly on localhost.