# Campus Event & Club Management System

> **Academic DBMS Project** — a full-stack system for managing campus clubs, events, venues, registrations, waitlists, budgets, attendance, certificates, and audit logs.

---

## 📚 Project Overview

- **Club management** — club profiles, membership requests, and officer roles
- **Event lifecycle** — draft → Club Advisor → Student Affairs → Admin → Venue Manager → published
- **Venue booking** — conflict-free reservations enforced by PostgreSQL `btree_gist` exclusion constraints
- **Registration & FIFO waitlists** — capacity checks and automatic FIFO waitlist promotion triggers
- **Budget tracking** — club budgets, expense requests, and trigger-enforced budget validation
- **Attendance & certificates** — real-time check-in, activity points, badges, and verifiable certificates
- **Audit logging & analytics** — immutable JSONB `audit_log` triggers, full-text search, and SQL views

---

## 🛠️ Technology Stack

| Layer | Technology |
| :--- | :--- |
| **Database** | PostgreSQL 14+ (16 recommended) — 28 normalized tables, triggers, views, functions |
| **Backend** | Python 3.11+ · FastAPI · SQLAlchemy 2.0 · psycopg 3 · PyJWT · bcrypt |
| **Frontend** | React 18 · TypeScript · Vite · Tailwind CSS · React Router 6 · Recharts |
| **Hosting** | Vercel (Frontend SPA) · Render / Railway / Fly.io + managed Postgres (Backend/DB) |

---

## 📁 Repository Structure

```text
campus-event-club-management/
├── backend/                     # FastAPI REST API + pytest suite
│   ├── app/
│   │   ├── api/                 # API route handlers (events, approvals, venues, etc.)
│   │   ├── core/                # Pydantic settings & JWT/bcrypt security helpers
│   │   ├── db/                  # SQLAlchemy engine & session management
│   │   ├── models/              # ORM models
│   │   ├── schemas/             # Pydantic request/response models
│   │   ├── services/            # Background waitlist expiration worker
│   │   └── main.py              # FastAPI app entry point
│   ├── tests/                   # Automated pytest test suite
│   ├── .env.example             # Safe environment variable template
│   └── requirements.txt         # Python dependencies
├── database/                    # PostgreSQL schema, logic, seeds & tests
│   ├── migrations/              # Versioned migration scripts
│   ├── schema/                  # DDL, functions, triggers, and views
│   ├── seeds/                   # Roles, permissions, and sample users
│   └── tests/                   # SQL-level test scripts
├── docs/                        # Documentation, diagrams & reports
│   ├── presentation-guides/     # Individual PDF & DOCX viva guides
│   ├── report_assets/           # ER, relational schema, DFD Level 0–2 diagrams & screenshots
│   ├── reports/                 # Final DBMS mini-project report (.docx)
│   ├── scripts/                 # Report/guide generation helper scripts
│   └── schema-design-decisions.md
├── frontend/                    # React + TypeScript + Vite SPA
│   ├── public/                  # Static public assets
│   ├── src/                     # Components, contexts, pages, routes, services, types
│   ├── .env.example             # Safe frontend environment variable template
│   ├── package.json
│   ├── vercel.json              # Vercel SPA config (Root Directory = frontend)
│   └── vite.config.ts
├── .gitignore
├── .vercelignore                # Excludes non-frontend files from Vercel uploads
├── run_project.bat              # One-click Windows local launcher
└── vercel.json                  # Vercel SPA config (Root Directory = .)
```

---

## 🚀 Local Setup

### Option A: One-Click (Windows)
Run **`run_project.bat`** in the project root. It checks PostgreSQL (`postgresql-x64-16`), launches FastAPI (`http://127.0.0.1:8000`) and Vite (`http://localhost:5173`), and opens the app and Swagger docs.

### Option B: Manual Setup

#### 1. Database (PostgreSQL 14+)
```bash
createdb campus_events_dev
psql -U postgres -d campus_events_dev -f database/schema/campus_event_club_management_schema.sql
psql -U postgres -d campus_events_dev -f database/schema/functions.sql
psql -U postgres -d campus_events_dev -f database/schema/triggers.sql
psql -U postgres -d campus_events_dev -f database/schema/views.sql
psql -U postgres -d campus_events_dev -f database/seeds/01_roles_and_permissions.sql
psql -U postgres -d campus_events_dev -f database/seeds/02_sample_users.sql
```

#### 2. Backend (FastAPI)
```bash
cd backend
cp .env.example .env            # Configure DATABASE_URL and JWT_SECRET_KEY
pip install -r requirements.txt
python -m uvicorn app.main:app --host 127.0.0.1 --port 8000 --reload
```
- API root: `http://127.0.0.1:8000`
- Interactive Swagger docs: `http://127.0.0.1:8000/docs`
- DB readiness check: `http://127.0.0.1:8000/health/ready`

#### 3. Frontend (React + Vite)
```bash
cd frontend
cp .env.example .env
npm ci
npm run dev
```
- Web app: `http://localhost:5173`

---

## ☁️ Deploying Frontend on Vercel

Both the repository root and `frontend/` include a pre-configured `vercel.json` with SPA routing rewrites for React Router.

1. Push this repository to **GitHub**.
2. Go to [Vercel](https://vercel.com) → **Add New Project** → import the GitHub repository.
3. Configure the project:
   - **Recommended:** Set **Root Directory** to `frontend` (Framework Preset: **Vite**, Build Command: `npm run build`, Output Directory: `dist`).
   - **Alternative:** Leave **Root Directory** as `.` — the root `vercel.json` builds `frontend/` and serves `frontend/dist` automatically.
4. Set **Environment Variables** in Vercel:
   | Variable | Value |
   | :--- | :--- |
   | `VITE_APP_NAME` | `Campus Event & Club Management System` |
   | `VITE_ENABLE_MOCK_AUTH` | `true` *(for standalone frontend demo; set `false` once connected to a live backend)* |
   | `VITE_API_BASE_URL` | `https://your-backend-url` *(or `http://localhost:8000` locally)* |
5. Click **Deploy**.

> **Note on Backend & Database:** FastAPI + PostgreSQL 16 (including the background waitlist worker) should be hosted on a persistent service such as Render, Railway, or Fly.io with a managed PostgreSQL database (e.g., Neon, Supabase, or Railway Postgres). Add your deployed Vercel URL to `CORS_ORIGINS` on the backend.

---

## 🔑 Demo Accounts (Mock Auth & Seeded Users)

| Role | Email | Password |
| :--- | :--- | :--- |
| **Student 1** | `student@campus.edu` | `StudentPassword123!` |
| **Student 2** *(mock UI)* | `alex.chen@campus.edu` | `StudentPassword123!` |
| **Student 3** *(mock UI)* | `zara.khan@campus.edu` | `StudentPassword123!` |
| **Event Coordinator** | `coordinator@campus.edu` | `CoordinatorPassword123!` |
| **Club President** | `president@campus.edu` | `PresidentPassword123!` |
| **Club Advisor** | `advisor@campus.edu` | `AdvisorPassword123!` |
| **Student Affairs** | `affairs@campus.edu` | `AffairsPassword123!` |
| **Administrator** | `admin@campus.edu` | `AdminPassword123!` |
| **Venue Manager** *(mock UI)* | `venue@campus.edu` | `VenuePassword123!` |

---

## ⚠️ Security Notice

Never commit real `.env` files, API keys, database passwords, or JWT secrets. Only `.env.example` templates are tracked by Git.
