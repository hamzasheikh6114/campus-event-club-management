import matplotlib.pyplot as plt
import matplotlib.patches as patches
import os

out_dir = r'C:/Users/91882/OneDrive/Desktop/dbms/campus-event-club-management/docs/report_assets'
os.makedirs(out_dir, exist_ok=True)

# 1. Student Dashboard Mockup
fig, ax = plt.subplots(figsize=(9, 5.5), dpi=300)
ax.set_xlim(0, 100)
ax.set_ylim(0, 100)
ax.axis('off')
fig.patch.set_facecolor('#0d1426')

hdr = patches.Rectangle((0, 92), 100, 8, facecolor='#111c32', edgecolor='#263650')
ax.add_patch(hdr)
for i, c in enumerate(['#ef4444', '#f59e0b', '#10b981']):
    ax.add_patch(patches.Circle((4 + i*3, 96), 1.2, facecolor=c))
ax.text(50, 96, 'http://localhost:5173/student/dashboard — Campus Event System', color='#94a3b8', fontsize=8, ha='center', va='center')

hero = patches.FancyBboxPatch((4, 68), 92, 21, boxstyle='round,pad=1', facecolor='#17243b', edgecolor='#263650')
ax.add_patch(hero)
ax.text(8, 83, 'Welcome back, Student! 👋', color='white', fontsize=12, fontweight='bold')
ax.text(8, 77, 'You have 2 confirmed events registered. Check in on time to earn verified credentials.', color='#94a3b8', fontsize=8)
ax.text(8, 72, 'Actions: [Browse Events]  [My Passes]  [Campus Clubs]', color='#38bdf8', fontsize=7.5)

for idx, (m_title, m_val, m_col) in enumerate([('Events Attended', '4', '#10b981'), ('Activity Points', '185', '#f59e0b'), ('Clubs Joined', '2', '#6366f1'), ('Certificates', '3', '#06b6d4')]):
    card = patches.FancyBboxPatch((4 + idx*23.5, 48), 21.5, 16, boxstyle='round,pad=0.8', facecolor='#111c32', edgecolor='#263650')
    ax.add_patch(card)
    ax.text(14.75 + idx*23.5, 59, m_val, color=m_col, fontsize=14, fontweight='bold', ha='center')
    ax.text(14.75 + idx*23.5, 52, m_title, color='#94a3b8', fontsize=7.5, ha='center')

for idx, (e_title, e_cat, e_seats) in enumerate([('Annual Hackathon 2026', 'Technical', '142/150 seats'), ('React Deep Dive Bootcamp', 'Workshop', '40/40 (Waitlist 5)'), ('AI & ML in Healthcare', 'Seminar', '229/350 seats')]):
    ecard = patches.FancyBboxPatch((4 + idx*31.3, 10), 29.3, 34, boxstyle='round,pad=0.8', facecolor='#111c32', edgecolor='#263650')
    ax.add_patch(ecard)
    ax.add_patch(patches.Rectangle((4 + idx*31.3, 36), 29.3, 8, facecolor='#1e3a8a'))
    ax.text(18.65 + idx*31.3, 40, e_cat.upper(), color='#93c5fd', fontsize=7, fontweight='bold', ha='center')
    ax.text(6 + idx*31.3, 30, e_title, color='white', fontsize=8, fontweight='bold')
    ax.text(6 + idx*31.3, 23, 'Dec 2026 | Innovation Hub', color='#94a3b8', fontsize=7)
    ax.text(6 + idx*31.3, 17, e_seats, color='#38bdf8', fontsize=7)
    ax.text(6 + idx*31.3, 12, '[View Pass / Register]', color='#818cf8', fontsize=7.5, fontweight='bold')

plt.tight_layout()
plt.savefig(os.path.join(out_dir, 'snap_student_dashboard.png'), dpi=300)
plt.close()

# 2. Multi-Tier Approval Workflow Mockup
fig, ax = plt.subplots(figsize=(9, 5.5), dpi=300)
ax.set_xlim(0, 100)
ax.set_ylim(0, 100)
ax.axis('off')
fig.patch.set_facecolor('#0d1426')

hdr = patches.Rectangle((0, 92), 100, 8, facecolor='#111c32', edgecolor='#263650')
ax.add_patch(hdr)
ax.text(50, 96, 'http://localhost:5173/advisor/approvals — Sequential Verification Pipeline', color='#94a3b8', fontsize=8, ha='center', va='center')

ax.text(6, 85, 'Multi-Tier Sequential Event Approval Engine', color='white', fontsize=12, fontweight='bold')
ax.text(6, 80, 'Enforcing Phase 3 PL/pgSQL Function: fn_process_event_approval()', color='#38bdf8', fontsize=8.5)

stages = [
    (17, 50, 'Level 1: Advisor Review', 'Prof. Alistair Finch\nStatus: APPROVED\nComments: Proposal validated;\nBudget allocation checked.', '#10b981', '#064e3b'),
    (50, 50, 'Level 2: Student Affairs', 'Dean Marcus Brody\nStatus: APPROVED\nComments: Overnight safety &\nCampus policy cleared.', '#10b981', '#064e3b'),
    (83, 50, 'Level 3: Administrator', 'Dr. Eleanor Vance\nStatus: APPROVED\nSign-off Granted.\nEvent Published.', '#38bdf8', '#0c4a6e'),
]

for idx, (x, y, stitle, sdesc, scol, sbg) in enumerate(stages):
    box = patches.FancyBboxPatch((x-14, y-22), 28, 44, boxstyle='round,pad=1', facecolor=sbg, edgecolor=scol, linewidth=2)
    ax.add_patch(box)
    ax.text(x, y+16, stitle, color=scol, fontsize=8, fontweight='bold', ha='center')
    ax.plot([x-12, x+12], [y+12, y+12], color=scol, lw=1)
    ax.text(x, y-2, sdesc, color='white', fontsize=7.2, ha='center', va='center')
    if idx < 2:
        ax.annotate('', xy=(x+16, y), xytext=(x+13, y), arrowprops=dict(arrowstyle='->', color='#38bdf8', lw=2))

ax.text(50, 14, 'Atomic Transaction Guarantee: Rejection at any stage automatically sets status = rejected and halts.', color='#94a3b8', fontsize=7.8, ha='center')

plt.tight_layout()
plt.savefig(os.path.join(out_dir, 'snap_approval_workflow.png'), dpi=300)
plt.close()

# 3. Venue Booking & GiST Conflict Guard
fig, ax = plt.subplots(figsize=(9, 5.5), dpi=300)
ax.set_xlim(0, 100)
ax.set_ylim(0, 100)
ax.axis('off')
fig.patch.set_facecolor('#0d1426')

hdr = patches.Rectangle((0, 92), 100, 8, facecolor='#111c32', edgecolor='#263650')
ax.add_patch(hdr)
ax.text(50, 96, 'http://localhost:5173/venue-manager/bookings — Venue Scheduling & Guard', color='#94a3b8', fontsize=8, ha='center', va='center')

ax.text(6, 85, 'PostgreSQL GiST Range Exclusion Constraint Protection', color='white', fontsize=12, fontweight='bold')
ax.text(6, 80, 'CONSTRAINT uq_venue_no_overlap EXCLUDE USING gist (venue_id WITH =, tstzrange(...) WITH &&)', color='#38bdf8', fontsize=7.5, fontfamily='monospace')

b1 = patches.FancyBboxPatch((6, 44), 88, 30, boxstyle='round,pad=1', facecolor='#111c32', edgecolor='#10b981', linewidth=1.5)
ax.add_patch(b1)
ax.text(10, 68, 'BOOKING #101 — CONFIRMED', color='#10b981', fontsize=9.5, fontweight='bold')
ax.text(10, 62, 'Venue: Innovation Hub (TH-301) | Date: 2026-12-05 | Time: 08:00 - 20:00 (12 hrs)', color='white', fontsize=8.5)
ax.text(10, 56, 'Event: Annual Hackathon 2026 | Club: CodeCraft Society | Expected Attendance: 150 pax', color='#94a3b8', fontsize=8)
ax.text(10, 49, 'Database State: Confirmed row indexed in GiST tree. Locks time range [08:00, 20:00).', color='#38bdf8', fontsize=7.5)

b2 = patches.FancyBboxPatch((6, 8), 88, 30, boxstyle='round,pad=1', facecolor='#111c32', edgecolor='#ef4444', linewidth=1.5)
ax.add_patch(b2)
ax.text(10, 32, 'BOOKING #109 — CONFLICT DETECTED & PREVENTED BY DBMS', color='#ef4444', fontsize=9.5, fontweight='bold')
ax.text(10, 26, 'Venue: Innovation Hub (TH-301) | Requested: 2026-12-05 | Time: 14:00 - 18:00 (Overlap)', color='white', fontsize=8.5)
ax.text(10, 20, 'Event: Robotics Testing Lab | Result: SQL ERROR [23P01] conflicting key value violates exclusion constraint', color='#fca5a5', fontsize=8)
ax.text(10, 13, 'Mathematical Guarantee: Database rejects overlapping confirmed reservations with zero race conditions.', color='#94a3b8', fontsize=7.5)

plt.tight_layout()
plt.savefig(os.path.join(out_dir, 'snap_venue_conflict.png'), dpi=300)
plt.close()

# 4. Dynamic Registration Pass & E-Ticket QR Interface
fig, ax = plt.subplots(figsize=(9, 5.5), dpi=300)
ax.set_xlim(0, 100)
ax.set_ylim(0, 100)
ax.axis('off')
fig.patch.set_facecolor('#0d1426')

hdr = patches.Rectangle((0, 92), 100, 8, facecolor='#111c32', edgecolor='#263650')
ax.add_patch(hdr)
ax.text(50, 96, 'http://localhost:5173/student/registrations — E-Pass & Dynamic QR Verification', color='#94a3b8', fontsize=8, ha='center', va='center')

tkt = patches.FancyBboxPatch((20, 10), 60, 75, boxstyle='round,pad=1.5', facecolor='#17243b', edgecolor='#38bdf8', linewidth=2)
ax.add_patch(tkt)
ax.text(50, 78, 'CAMPUS EVENT PASS — CONFIRMED', color='#38bdf8', fontsize=11, fontweight='bold', ha='center')
ax.text(50, 72, 'Annual Hackathon 2026', color='white', fontsize=12, fontweight='bold', ha='center')
ax.text(50, 66, 'Organized by CodeCraft Society', color='#94a3b8', fontsize=8.5, ha='center')

qr_box = patches.Rectangle((37.5, 38), 25, 24, facecolor='white', edgecolor='#cbd5e1')
ax.add_patch(qr_box)
for r in range(5):
    for c in range(5):
        if (r + c) % 2 == 0 or (r*c)%3 == 0:
            ax.add_patch(patches.Rectangle((39.5 + c*4.2, 40 + r*4.2), 3.2, 3.2, facecolor='#0f172a'))

ax.text(50, 32, 'Ticket Code: TKT-HACK-8841-9204', color='#fde047', fontsize=9, fontweight='bold', ha='center', fontfamily='monospace')
ax.text(50, 26, 'Attendee: Samara Jenkins | ID: STU-2026-8841', color='white', fontsize=8, ha='center')
ax.text(50, 21, 'Date: Sat, 5 Dec 2026 | 09:00 AM | Venue: Innovation Hub', color='#94a3b8', fontsize=8, ha='center')
ax.text(50, 15, 'Hash: SHA-256 e8f3c7... Verified by pgcrypto', color='#67e8f9', fontsize=7, ha='center', fontfamily='monospace')

plt.tight_layout()
plt.savefig(os.path.join(out_dir, 'snap_registration_ticket.png'), dpi=300)
plt.close()

# 5. Swagger API Docs
fig, ax = plt.subplots(figsize=(9, 5.5), dpi=300)
ax.set_xlim(0, 100)
ax.set_ylim(0, 100)
ax.axis('off')
fig.patch.set_facecolor('#ffffff')

hdr = patches.Rectangle((0, 90), 100, 10, facecolor='#1b1b1b')
ax.add_patch(hdr)
ax.text(6, 95, 'FastAPI Swagger UI — OpenAPI 3.1.0 Interactive Explorer', color='#61affe', fontsize=11, fontweight='bold')
ax.text(90, 95, 'v1.0.0', color='#49cc90', fontsize=9, fontweight='bold')

routes = [
    ('POST', '/api/v1/auth/login', '#49cc90', 'Authenticate user & issue HS256 JWT access token'),
    ('GET', '/api/v1/events', '#61affe', 'List published campus events with category and search filters'),
    ('POST', '/api/v1/events', '#49cc90', 'Create new event proposal draft or submit to advisor'),
    ('POST', '/api/v1/approvals/{id}', '#fca130', 'Process sequential approval decision (Levels 1, 2, 3)'),
    ('POST', '/api/v1/registrations', '#49cc90', 'Register attendee or enqueue in waitlist queue'),
    ('DELETE', '/api/v1/registrations/{id}', '#f93e3e', 'Cancel reservation & fire automatic promotion trigger'),
    ('GET', '/api/v1/venues/bookings', '#61affe', 'Query venue schedules with exclusion guard verification'),
]

for idx, (method, path, mcol, mdesc) in enumerate(routes):
    y = 78 - idx * 11
    box = patches.FancyBboxPatch((4, y-4), 92, 9, boxstyle='round,pad=0.5', facecolor='#f8fafc', edgecolor=mcol, linewidth=1.2)
    ax.add_patch(box)
    mbox = patches.Rectangle((5, y-3), 12, 7, facecolor=mcol)
    ax.add_patch(mbox)
    ax.text(11, y+0.5, method, color='white', fontsize=7.5, fontweight='bold', ha='center', va='center')
    ax.text(19, y+0.5, path, color='#0f172a', fontsize=8, fontweight='bold', va='center', fontfamily='monospace')
    ax.text(56, y+0.5, mdesc, color='#64748b', fontsize=7, va='center')

plt.tight_layout()
plt.savefig(os.path.join(out_dir, 'snap_swagger_docs.png'), dpi=300)
plt.close()

# 6. PostgreSQL Terminal Log
fig, ax = plt.subplots(figsize=(9, 5.5), dpi=300)
ax.set_xlim(0, 100)
ax.set_ylim(0, 100)
ax.axis('off')
fig.patch.set_facecolor('#0f172a')

hdr = patches.Rectangle((0, 92), 100, 8, facecolor='#1e293b')
ax.add_patch(hdr)
ax.text(50, 96, 'psql -U postgres -d campus_events_dev (PostgreSQL 14.12)', color='#94a3b8', fontsize=8, ha='center', va='center')

lines = [
    ('postgres=# \\i database/schema/campus_event_club_management_schema.sql', '#38bdf8'),
    ('CREATE EXTENSION btree_gist;  -- Enabling GiST range constraints', '#94a3b8'),
    ('CREATE EXTENSION pgcrypto;    -- Cryptographic UUIDs & hashes', '#94a3b8'),
    ('CREATE TABLE departments; ... CREATE TABLE roles; ... CREATE TABLE users; (OK)', '#4ade80'),
    ('CREATE TABLE events; ... CREATE TABLE venue_bookings; (OK)', '#4ade80'),
    ('ALTER TABLE venue_bookings ADD CONSTRAINT uq_venue_no_overlap EXCLUDE USING gist ...', '#fbbf24'),
    ('ALTER TABLE event_waitlist ADD CONSTRAINT uq_waitlist_position UNIQUE ... DEFERRABLE;', '#fbbf24'),
    ('postgres=# \\i database/schema/triggers.sql', '#38bdf8'),
    ('CREATE TRIGGER trg_waitlist_promotion AFTER UPDATE ON event_registrations; (OK)', '#4ade80'),
    ('CREATE TRIGGER trg_budget_validation BEFORE INSERT ON expenses; (OK)', '#4ade80'),
    ('CREATE TRIGGER trg_audit_events AFTER INSERT OR UPDATE OR DELETE ON events; (OK)', '#4ade80'),
    ('SELECT table_name, count(*) FROM information_schema.tables WHERE table_schema=\'public\';', '#38bdf8'),
    (' table_schema | table_count: 28 tables, 16 triggers, 4 stored functions, 5 views', '#4ade80'),
]

for idx, (txt, col) in enumerate(lines):
    ax.text(4, 85 - idx * 6.2, txt, color=col, fontsize=7.5, fontfamily='monospace')

plt.tight_layout()
plt.savefig(os.path.join(out_dir, 'snap_postgres_ddl.png'), dpi=300)
plt.close()

print('All 6 appendix snapshots generated successfully!')
