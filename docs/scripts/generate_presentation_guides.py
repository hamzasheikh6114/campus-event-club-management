import os
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.backends.backend_pdf import PdfPages
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

out_dir = r'C:/Users/91882/OneDrive/Desktop/dbms/campus-event-club-management'
asset_dir = r'C:/Users/91882/OneDrive/Desktop/dbms/campus-event-club-management/docs/report_assets'

# -----------------------------------------------------------------------------
# HELPER FOR DOCX CREATION
# -----------------------------------------------------------------------------
def set_table_styling(table, header_bg="E2E8F0", border_color="CBD5E1"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>
            <w:bottom w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)
    if len(table.rows) > 0:
        for cell in table.rows[0].cells:
            shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{header_bg}"/>')
            cell._tc.get_or_add_tcPr().append(shd)

def apply_font(run, font_name="Times New Roman", font_size=11, bold=False, italic=False, color=RGBColor(15, 23, 42)):
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}"/>')
    rPr.append(rFonts)

def add_callout(doc, title, text, bg="F8FAFC", border="3B82F6"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.2)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg}"/>')
    cell._tc.get_or_add_tcPr().append(shd)
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="none"/>
            <w:bottom w:val="none"/>
            <w:left w:val="single" w:sz="24" w:space="0" w:color="{border}"/>
            <w:right w:val="none"/>
        </w:tblBorders>
    ''')
    tbl._tbl.tblPr.append(borders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.15
    r1 = p.add_run(title + "\n")
    apply_font(r1, "Times New Roman", 11, bold=True, color=RGBColor(30, 58, 138))
    r2 = p.add_run(text)
    apply_font(r2, "Times New Roman", 10.5, bold=False, color=RGBColor(51, 65, 85))

# -----------------------------------------------------------------------------
# STUDENT 1: SHEIKH HAMZAH (1RV24CS261)
# -----------------------------------------------------------------------------
def build_hamzah_guide():
    doc_path = os.path.join(out_dir, 'Presentation_Guide_Sheikh_Hamzah.docx')
    pdf_path = os.path.join(out_dir, 'Presentation_Guide_Sheikh_Hamzah.pdf')
    
    # 1. DOCX
    d = docx.Document()
    for sec in d.sections:
        sec.top_margin = Inches(0.8)
        sec.bottom_margin = Inches(0.8)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(1.0)
    
    # Header
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("RV COLLEGE OF ENGINEERING® | DEPT. OF COMPUTER SCIENCE & ENGG.\n")
    apply_font(r, "Times New Roman", 11, bold=True, color=RGBColor(100, 116, 139))
    r = p.add_run("CAMPUS EVENT & CLUB MANAGEMENT SYSTEM — VIVA & DEMO GUIDE\n")
    apply_font(r, "Times New Roman", 14, bold=True, color=RGBColor(30, 58, 138))
    r = p.add_run("SPEAKER 1: SHEIKH HAMZAH (USN: 1RV24CS261)\n")
    apply_font(r, "Times New Roman", 12, bold=True, color=RGBColor(15, 23, 42))
    r = p.add_run("Role: System Architecture, Security/RBAC & Club Governance Engine")
    apply_font(r, "Times New Roman", 11, bold=False, italic=True, color=RGBColor(71, 85, 105))

    add_callout(d, "🎯 30-Second Opening Pitch to Evaluator",
                "\"Good morning respected evaluators. I am Sheikh Hamzah (1RV24CS261). Today our team is demonstrating our DBMS mini-project: "
                "the Campus Event & Club Management System. Most campus portals fail because they treat databases as passive storage—delegating rules "
                "to application code that breaks during concurrent registrations, double-books auditoriums, or causes budget overruns. "
                "Our core breakthrough is Database-Centric Business-Rule Enforcement on PostgreSQL 14+. I will present our 3-tier architecture, "
                "RBAC security, club governance, and active budget guardrails, followed by a live demonstration.\"")

    # Section 1
    p = d.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run("1. System Architecture & Context Flow (DFD Level 0)")
    apply_font(r, "Times New Roman", 13, bold=True, color=RGBColor(30, 58, 138))
    
    p = d.add_paragraph()
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run("Our platform is organized into three distinct tiers:\n"
                  "• Tier 1: Frontend Client (React 18 + TypeScript + Vite + Tailwind CSS) with dedicated role-based dashboards.\n"
                  "• Tier 2: Backend API (Python FastAPI + SQLAlchemy + psycopg3) providing RESTful routes, JWT authentication, and request orchestration.\n"
                  "• Tier 3: Core Database Engine (PostgreSQL 14+) housing 28 normalized tables across 5 groups, declarative exclusion constraints, and triggers.\n"
                  "In our Level 0 DFD, the system coordinates 6 stakeholders: Students (E1), Coordinators (E2), Faculty Advisors (E3), Administrators (E4), Venue Managers (E5), and Corporate Sponsors (E6).")
    apply_font(r, "Times New Roman", 11)

    # Section 2
    p = d.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run("2. Database Components Owned by Speaker 1")
    apply_font(r, "Times New Roman", 13, bold=True, color=RGBColor(30, 58, 138))

    t = d.add_table(rows=1, cols=3)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_styling(t)
    t.cell(0, 0).paragraphs[0].text = "Module / Domain"
    apply_font(t.cell(0, 0).paragraphs[0].runs[0], "Times New Roman", 10, bold=True)
    t.cell(0, 1).paragraphs[0].text = "Target Tables & Keys"
    apply_font(t.cell(0, 1).paragraphs[0].runs[0], "Times New Roman", 10, bold=True)
    t.cell(0, 2).paragraphs[0].text = "Database-Level Mechanism"
    apply_font(t.cell(0, 2).paragraphs[0].runs[0], "Times New Roman", 10, bold=True)

    rows_s1 = [
        ("Authentication & Access", "departments, roles, permissions, role_permissions, users", "Normalized RBAC, bcrypt password hashing, UUID primary keys via gen_random_uuid(), soft-delete (is_deleted)."),
        ("Club Governance", "clubs, club_members", "Partial Unique Index: Enforces at most ONE active holder per executive office (President, VP, Treasurer, Secretary) per club."),
        ("Club Fiscal Accounting", "club_budgets, expenses, sponsors, event_sponsors", "CHECK (spent_amount <= allocated_amount) and trg_expense_budget_check trigger blocking budget overruns.")
    ]
    for m, tk, dm in rows_s1:
        r = t.add_row()
        r.cells[0].paragraphs[0].text = m
        r.cells[0].width = Inches(1.6)
        r.cells[1].paragraphs[0].text = tk
        r.cells[1].width = Inches(2.2)
        r.cells[2].paragraphs[0].text = dm
        r.cells[2].width = Inches(2.4)
        for c_idx, cell in enumerate(r.cells):
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            apply_font(p.runs[0], "Times New Roman", 9.5, bold=(c_idx == 0))

    # Section 3: Live Demo Script
    p = d.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run("3. Live Demonstration Script for the Evaluator")
    apply_font(r, "Times New Roman", 13, bold=True, color=RGBColor(30, 58, 138))

    demo_steps_1 = [
        ("Step 1: Role-Based Login", "Open the live app at localhost:5173. Switch user persona to 'Club Coordinator'. Explain how the frontend receives a cryptographically signed JWT token embedding verified permissions from role_permissions."),
        ("Step 2: Club Roster & Executive Officers", "Navigate to 'Club Management'. Show the club officers table. Explain the Partial Unique Index: If a second user is assigned 'President' with is_active = TRUE, PostgreSQL immediately aborts the transaction with an index violation."),
        ("Step 3: The Financial Guardrail Showstopper Demo", "Go to the 'Club Budget & Expense' screen. Show Coding Club with Allocated: ₹50,000, Spent: ₹48,000, Available: ₹2,000. Now click 'Submit Expense Voucher' for ₹5,000. Show the database trigger trg_expense_budget_check instantly rejecting the transaction with an error message: 'Expense ₹5,000 exceeds available budget ₹2,000'. Then enter ₹1,500 and show approval with spent_amount automatically updating to ₹49,500!")
    ]
    for s_title, s_desc in demo_steps_1:
        p = d.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        r1 = p.add_run(s_title + ": ")
        apply_font(r1, "Times New Roman", 10.5, bold=True, color=RGBColor(21, 128, 61))
        r2 = p.add_run(s_desc)
        apply_font(r2, "Times New Roman", 10.5)

    # Section 4: Top Viva Questions
    p = d.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run("4. Top Evaluator Viva Questions & Killer Answers")
    apply_font(r, "Times New Roman", 13, bold=True, color=RGBColor(30, 58, 138))

    qas_1 = [
        ("Q1: Why enforce budget limits via a database trigger instead of API backend logic?",
         "Answer: Backend checks suffer from concurrency race conditions. If two coordinators submit ₹3,000 expenses simultaneously against a ₹4,000 balance, both API instances might see ₹4,000 available and commit, causing a ₹2,000 deficit. Our trigger locks the club_budgets row inside the transaction, guaranteeing serializable fiscal integrity."),
        ("Q2: How does your Partial Unique Index prevent duplicate club presidents?",
         "Answer: We use CREATE UNIQUE INDEX uq_active_club_office ON club_members (club_id, role_in_club) WHERE (is_active = TRUE). Past officers have is_active = FALSE so history is preserved, but exactly one active president is guaranteed."),
        ("Q3: Why did you use UUID for user IDs instead of auto-incrementing SERIAL?",
         "Answer: SERIAL IDs are sequential and predictable, exposing enumeration attack vulnerabilities (e.g. /users/42). UUIDs generated via gen_random_uuid() are mathematically collision-free, distributed, and tamper-resistant.")
    ]
    for q, a in qas_1:
        p = d.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(2)
        r1 = p.add_run(q + "\n")
        apply_font(r1, "Times New Roman", 10.5, bold=True, color=RGBColor(180, 83, 9))
        r2 = p.add_run(a)
        apply_font(r2, "Times New Roman", 10.5, italic=True)

    d.save(doc_path)
    print("Saved Hamzah DOCX")

    # 2. PDF GENERATION VIA MATPLOTLIB
    with PdfPages(pdf_path) as pdf:
        # Page 1: Overview & Architecture
        fig, ax = plt.subplots(figsize=(8.5, 11), dpi=250)
        ax.set_xlim(0, 100); ax.set_ylim(0, 100); ax.axis('off')
        fig.patch.set_facecolor('#FFFFFF')

        # Header Box
        hdr = patches.Rectangle((0, 91), 100, 9, facecolor='#1E3A8A')
        ax.add_patch(hdr)
        ax.text(50, 96.5, 'RV COLLEGE OF ENGINEERING® — DEPT. OF CSE', color='white', fontsize=11, fontweight='bold', ha='center')
        ax.text(50, 93, 'VIVA & PRESENTATION GUIDE | SPEAKER 1: SHEIKH HAMZAH (1RV24CS261)', color='#93C5FD', fontsize=8.5, fontweight='bold', ha='center')

        # Role & Persona Box
        role_box = patches.FancyBboxPatch((4, 82), 92, 7.5, boxstyle='round,pad=0.5', facecolor='#EFF6FF', edgecolor='#3B82F6', lw=1.2)
        ax.add_patch(role_box)
        ax.text(6, 87, 'Assigned Ownership: System Architecture, RBAC Security & Club Governance', color='#1E40AF', fontsize=9, fontweight='bold')
        ax.text(6, 83.5, 'Target Entities: departments, roles, permissions, role_permissions, users, clubs, club_members, club_budgets, expenses', color='#475569', fontsize=7.5)

        # 30-Second Opening Pitch
        pitch_box = patches.FancyBboxPatch((4, 69), 92, 11.5, boxstyle='round,pad=0.5', facecolor='#FEF3C7', edgecolor='#D97706', lw=1.2)
        ax.add_patch(pitch_box)
        ax.text(6, 78, '🎯 30-Second Opening Pitch to Evaluator (Memorize & Speak):', color='#B45309', fontsize=8.5, fontweight='bold')
        pitch_txt = ("\"Good morning evaluators. I am Sheikh Hamzah. Our project addresses a fundamental flaw in campus administration: "
                     "treating databases as passive storage layers where business logic breaks under concurrent load. We engineered an active, "
                     "database-centric solution on PostgreSQL 14+. I will present our 3-tier architecture, normalized RBAC access control, "
                     "and automated club budget guardrails enforced directly by database triggers.\"")
        ax.text(6, 71, pitch_txt, color='#1E293B', fontsize=7.5, wrap=True, style='italic')

        # Diagram Embed (DFD Level 0)
        dfd0_file = os.path.join(asset_dir, 'fig_dfd_level_0.png')
        if os.path.exists(dfd0_file):
            img = plt.imread(dfd0_file)
            ax.imshow(img, extent=[4, 96, 25, 66], aspect='auto', zorder=2)
            ax.text(50, 23.5, 'Figure 1: Context-Level Interaction (DFD Level 0) — 6 Institutional Stakeholders', fontsize=7.5, ha='center', color='#475569', style='italic')

        # Key Technical Invariants owned
        inv_box = patches.FancyBboxPatch((4, 4), 92, 18, boxstyle='round,pad=0.5', facecolor='#F8FAFC', edgecolor='#CBD5E1', lw=1.2)
        ax.add_patch(inv_box)
        ax.text(6, 19, 'Key Technical Invariants Owned by Speaker 1:', color='#0F172A', fontsize=8.5, fontweight='bold')
        ax.text(6, 15.5, '1. Normalized RBAC: Separate tables for roles, permissions, and role_permissions to allow modular permission grants without schema changes.', color='#334155', fontsize=7.2)
        ax.text(6, 12, '2. Executive Office Uniqueness: Partial unique index (uq_active_club_office) guarantees exactly ONE active President/Treasurer per club.', color='#334155', fontsize=7.2)
        ax.text(6, 8.5, '3. Real-Time Fiscal Guardrails: trg_expense_budget_check blocks approvals where spent_amount + amount > allocated_amount in club_budgets.', color='#334155', fontsize=7.2)
        ax.text(6, 5.5, '4. Referential Auditability: Soft deletion (is_deleted = TRUE) keeps historical membership rosters and financial audit records intact.', color='#334155', fontsize=7.2)

        pdf.savefig(fig); plt.close()

        # Page 2: Live Demo Script & Viva Q&A
        fig, ax = plt.subplots(figsize=(8.5, 11), dpi=250)
        ax.set_xlim(0, 100); ax.set_ylim(0, 100); ax.axis('off')
        fig.patch.set_facecolor('#FFFFFF')

        # Header Banner
        hdr = patches.Rectangle((0, 92), 100, 8, facecolor='#15803D')
        ax.add_patch(hdr)
        ax.text(50, 96, 'LIVE DEMONSTRATION SCRIPT & VIVA QUESTIONS — SPEAKER 1', color='white', fontsize=11, fontweight='bold', ha='center')

        # Step by Step Demo
        demo_box = patches.FancyBboxPatch((4, 55), 92, 35, boxstyle='round,pad=0.5', facecolor='#F0FDF4', edgecolor='#16A34A', lw=1.2)
        ax.add_patch(demo_box)
        ax.text(6, 87.5, '🖥️ Step-by-Step Live Project Demonstration (Follow this exact sequence):', color='#15803D', fontsize=9, fontweight='bold')
        
        ax.text(6, 83.5, 'Step 1: Role-Based Authentication & Permissions', color='#0F172A', fontsize=8, fontweight='bold')
        ax.text(8, 80.5, '• Open localhost:5173. Login as Coordinator. Point out how navbar adjusts dynamically based on JWT permissions.', color='#334155', fontsize=7.2)
        ax.text(8, 78, '• Open DevTools Network tab: show Authorization: Bearer <jwt> containing verified user role claim.', color='#334155', fontsize=7.2)

        ax.text(6, 74, 'Step 2: Club Governance & Partial Unique Index Demo', color='#0F172A', fontsize=8, fontweight='bold')
        ax.text(8, 71, '• Navigate to Club Details -> Officers tab. Point to current President (is_active = TRUE).', color='#334155', fontsize=7.2)
        ax.text(8, 68.5, '• Explain that attempting to insert a 2nd active President triggers uq_active_club_office, rejecting the command.', color='#334155', fontsize=7.2)

        ax.text(6, 64.5, 'Step 3: The Showstopper Financial Overrun Demonstration', color='#0F172A', fontsize=8, fontweight='bold')
        ax.text(8, 61.5, '• Navigate to Club Finance / Expenses. Show Allocated: ₹50,000, Spent: ₹48,000, Balance Available: ₹2,000.', color='#334155', fontsize=7.2)
        ax.text(8, 59, '• Submit a voucher for ₹5,000. Show trigger trg_expense_budget_check immediately throwing an exception!', color='#B91C1C', fontsize=7.2, fontweight='bold')
        ax.text(8, 56.5, '• Now enter ₹1,500: show successful transaction and spent_amount atomically incrementing to ₹49,500.', color='#15803D', fontsize=7.2, fontweight='bold')

        # Viva Q&A
        qna_box = patches.FancyBboxPatch((4, 4), 92, 48, boxstyle='round,pad=0.5', facecolor='#FDF2F8', edgecolor='#DB2777', lw=1.2)
        ax.add_patch(qna_box)
        ax.text(6, 49, '💡 Evaluator Viva Questions & Ready Technical Answers:', color='#9D174D', fontsize=9, fontweight='bold')

        qas = [
            ("Q1: Why enforce budget validation in a trigger rather than in Python FastAPI code?",
             "Answer: If two coordinators approve ₹3,000 expenses at the exact same millisecond against a ₹4,000 balance, application-level checks read ₹4,000 simultaneously and approve both, creating a ₹2,000 overdraft. Our PostgreSQL trigger acquires a row lock on club_budgets, forcing atomic serial execution."),
            ("Q2: How does your Partial Unique Index differ from a standard UNIQUE constraint?",
             "Answer: Standard UNIQUE constraint enforces uniqueness across all rows, which prevents retaining past presidents. Our partial index has WHERE (is_active = TRUE). Past officers have is_active = FALSE so history is preserved, but exactly one active president is guaranteed at any given time."),
            ("Q3: What normal form is your user and club schema in?",
             "Answer: It conforms to BCNF (Boyce-Codd Normal Form). All non-prime attributes functionally depend strictly on candidate keys. Department and role names live in normalized lookup tables (departments, roles), eliminating transitive dependencies.")
        ]
        curr_y = 44.5
        for q, a in qas:
            ax.text(6, curr_y, q, color='#9D174D', fontsize=8, fontweight='bold')
            curr_y -= 3.0
            ax.text(8, curr_y, a, color='#1E293B', fontsize=7.2, style='italic', wrap=True)
            curr_y -= 8.5

        pdf.savefig(fig); plt.close()
    print("Saved Hamzah PDF")

# -----------------------------------------------------------------------------
# STUDENT 2: SHIVANSH SINGH (1RV24CS263)
# -----------------------------------------------------------------------------
def build_shivansh_guide():
    doc_path = os.path.join(out_dir, 'Presentation_Guide_Shivansh_Singh.docx')
    pdf_path = os.path.join(out_dir, 'Presentation_Guide_Shivansh_Singh.pdf')

    d = docx.Document()
    for sec in d.sections:
        sec.top_margin = Inches(0.8)
        sec.bottom_margin = Inches(0.8)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(1.0)

    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("RV COLLEGE OF ENGINEERING® | DEPT. OF COMPUTER SCIENCE & ENGG.\n")
    apply_font(r, "Times New Roman", 11, bold=True, color=RGBColor(100, 116, 139))
    r = p.add_run("CAMPUS EVENT & CLUB MANAGEMENT SYSTEM — VIVA & DEMO GUIDE\n")
    apply_font(r, "Times New Roman", 14, bold=True, color=RGBColor(30, 58, 138))
    r = p.add_run("SPEAKER 2: SHIVANSH SINGH (USN: 1RV24CS263)\n")
    apply_font(r, "Times New Roman", 12, bold=True, color=RGBColor(15, 23, 42))
    r = p.add_run("Role: Event Lifecycle, Multi-Tier Approvals & GiST Venue Scheduling")
    apply_font(r, "Times New Roman", 11, bold=False, italic=True, color=RGBColor(71, 85, 105))

    add_callout(d, "🎯 30-Second Opening Pitch to Evaluator",
                "\"Respected evaluators, I am Shivansh Singh (1RV24CS263). Picking up from Sheikh Hamzah's architecture overview, "
                "I own the operational heart of the system: the Event Lifecycle, the Sequential 3-Tier Approval State Machine, and "
                "our most significant DBMS innovation: Conflict-Free Venue Scheduling via PostgreSQL btree_gist Exclusion Constraints. "
                "I will explain how we mathematically eliminate auditorium double-bookings at the storage engine level and route proposals "
                "from Faculty Advisors to Administration.\"")

    p = d.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run("1. Technical Modules Owned by Speaker 2")
    apply_font(r, "Times New Roman", 13, bold=True, color=RGBColor(30, 58, 138))

    t = d.add_table(rows=1, cols=3)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_styling(t)
    t.cell(0, 0).paragraphs[0].text = "Module / Domain"
    apply_font(t.cell(0, 0).paragraphs[0].runs[0], "Times New Roman", 10, bold=True)
    t.cell(0, 1).paragraphs[0].text = "Target Tables & Keys"
    apply_font(t.cell(0, 1).paragraphs[0].runs[0], "Times New Roman", 10, bold=True)
    t.cell(0, 2).paragraphs[0].text = "Database-Level Mechanism"
    apply_font(t.cell(0, 2).paragraphs[0].runs[0], "Times New Roman", 10, bold=True)

    rows_s2 = [
        ("Event Lifecycle & FTS", "events, event_categories, event_series", "Weighted TSVECTOR (Title: 'A', Description: 'B') with GIN index for sub-millisecond keyword search."),
        ("Multi-Tier Approvals", "event_approvals", "Stored function fn_process_event_approval(): Level 1 (Advisor) -> Level 2 (Student Affairs) -> Level 3 (Admin). Early rejection halts pipeline."),
        ("Venue & Equipment Booking", "venues, equipment, venue_bookings, equipment_bookings", "PostgreSQL btree_gist EXCLUDE USING gist (venue_id WITH =, tsrange(start_time, end_time) WITH &&) WHERE (status = 'CONFIRMED').")
    ]
    for m, tk, dm in rows_s2:
        r = t.add_row()
        r.cells[0].paragraphs[0].text = m
        r.cells[0].width = Inches(1.6)
        r.cells[1].paragraphs[0].text = tk
        r.cells[1].width = Inches(2.2)
        r.cells[2].paragraphs[0].text = dm
        r.cells[2].width = Inches(2.4)
        for c_idx, cell in enumerate(r.cells):
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            apply_font(p.runs[0], "Times New Roman", 9.5, bold=(c_idx == 0))

    p = d.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run("2. Live Demonstration Script for the Evaluator")
    apply_font(r, "Times New Roman", 13, bold=True, color=RGBColor(30, 58, 138))

    demo_steps_2 = [
        ("Step 1: Event Proposal Submission", "Login as Coordinator. Click 'Create Event Proposal'. Fill in Title: 'Advanced AI Workshop', Category: 'Technical', Capacity: 100. Show status created as 'PENDING_APPROVAL' with Level 1 approval step initialized."),
        ("Step 2: Multi-Tier Approval Workflow Execution", "Switch persona to 'Faculty Advisor'. Open 'Pending Approvals'. Review proposal, enter remarks: 'Pedagogically approved', and click Approve. Show the status advancing to Level 2 (Student Affairs). Then login as Admin and complete Level 3 approval: show events.approval_status transitioning to 'APPROVED'!"),
        ("Step 3: The Showstopper GiST Double-Booking Demonstration", "Open Venue Booking. Book 'K.S. Rajan Auditorium' for Today 10:00 AM - 01:00 PM. The reservation confirms successfully. NOW attempt to book the EXACT SAME HALL for an overlapping window (11:00 AM - 02:00 PM). Click Book: Show PostgreSQL throwing an instant Exclusion Constraint Violation: 'Conflicting key (venue_id, time_range) already exists'. Explain to evaluator that double-booking is physically impossible at the DBMS engine boundary!")
    ]
    for s_title, s_desc in demo_steps_2:
        p = d.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        r1 = p.add_run(s_title + ": ")
        apply_font(r1, "Times New Roman", 10.5, bold=True, color=RGBColor(21, 128, 61))
        r2 = p.add_run(s_desc)
        apply_font(r2, "Times New Roman", 10.5)

    p = d.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run("3. Top Evaluator Viva Questions & Killer Answers")
    apply_font(r, "Times New Roman", 13, bold=True, color=RGBColor(30, 58, 138))

    qas_2 = [
        ("Q1: What is a GiST exclusion constraint and why not just use a CHECK constraint?",
         "Answer: CHECK constraints only evaluate a single row at a time (e.g. end_time > start_time). They cannot compare the incoming row against other rows in the table. Traditional systems do SELECT then INSERT in application code, which causes race conditions under concurrent requests. GiST exclusion uses an index-level Generalized Search Tree with the && range overlap operator, detecting and aborting collisions in logarithmic O(log N) time."),
        ("Q2: Why do you need the btree_gist extension in PostgreSQL?",
         "Answer: By default, GiST indexes only support geometric/range operators (&&). To include scalar equality on venue_id (venue_id WITH =), PostgreSQL requires the btree_gist extension to bridge B-Tree equality with GiST range operations into a single composite constraint."),
        ("Q3: How does your full-text search differ from SQL LIKE '%workshop%'?",
         "Answer: SQL LIKE forces an O(N) sequential table scan across all rows and cannot perform linguistic stemming or ranking. Our schema maintains a TSVECTOR column indexed with GIN (Generalized Inverted Index), matching stemmed words ('programming' matches 'program') and ranking title matches (Weight A) above description matches (Weight B) in sub-millisecond execution.")
    ]
    for q, a in qas_2:
        p = d.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(2)
        r1 = p.add_run(q + "\n")
        apply_font(r1, "Times New Roman", 10.5, bold=True, color=RGBColor(180, 83, 9))
        r2 = p.add_run(a)
        apply_font(r2, "Times New Roman", 10.5, italic=True)

    d.save(doc_path)
    print("Saved Shivansh DOCX")

    # PDF
    with PdfPages(pdf_path) as pdf:
        fig, ax = plt.subplots(figsize=(8.5, 11), dpi=250)
        ax.set_xlim(0, 100); ax.set_ylim(0, 100); ax.axis('off')
        fig.patch.set_facecolor('#FFFFFF')

        hdr = patches.Rectangle((0, 91), 100, 9, facecolor='#1E3A8A')
        ax.add_patch(hdr)
        ax.text(50, 96.5, 'RV COLLEGE OF ENGINEERING® — DEPT. OF CSE', color='white', fontsize=11, fontweight='bold', ha='center')
        ax.text(50, 93, 'VIVA & PRESENTATION GUIDE | SPEAKER 2: SHIVANSH SINGH (1RV24CS263)', color='#93C5FD', fontsize=8.5, fontweight='bold', ha='center')

        role_box = patches.FancyBboxPatch((4, 82), 92, 7.5, boxstyle='round,pad=0.5', facecolor='#FDF2F8', edgecolor='#BE185D', lw=1.2)
        ax.add_patch(role_box)
        ax.text(6, 87, 'Assigned Ownership: Event Lifecycle, 3-Tier Approvals & GiST Venue Scheduling', color='#9D174D', fontsize=9, fontweight='bold')
        ax.text(6, 83.5, 'Target Entities: events, event_categories, event_series, event_approvals, venues, equipment, venue_bookings, equipment_bookings', color='#475569', fontsize=7.5)

        pitch_box = patches.FancyBboxPatch((4, 69), 92, 11.5, boxstyle='round,pad=0.5', facecolor='#FEF3C7', edgecolor='#D97706', lw=1.2)
        ax.add_patch(pitch_box)
        ax.text(6, 78, '🎯 30-Second Opening Pitch to Evaluator (Memorize & Speak):', color='#B45309', fontsize=8.5, fontweight='bold')
        pitch_txt = ("\"Respected evaluators, I am Shivansh Singh. Building on our architecture, I own the operational core: the Event Lifecycle, "
                     "our sequential 3-tier approval state machine, and our primary DBMS innovation: Conflict-Free Venue Scheduling via PostgreSQL "
                     "btree_gist Exclusion Constraints. I will demonstrate how we eliminate auditorium double-bookings at the storage engine level "
                     "and enforce governance before events go live.\"")
        ax.text(6, 71, pitch_txt, color='#1E293B', fontsize=7.5, wrap=True, style='italic')

        dfd1_file = os.path.join(asset_dir, 'fig_dfd_level_1.png')
        if os.path.exists(dfd1_file):
            img = plt.imread(dfd1_file)
            ax.imshow(img, extent=[4, 96, 25, 66], aspect='auto', zorder=2)
            ax.text(50, 23.5, 'Figure 2: Functional Decomposition (DFD Level 1) — Process 4.0 & Process 5.0 Interactions', fontsize=7.5, ha='center', color='#475569', style='italic')

        inv_box = patches.FancyBboxPatch((4, 4), 92, 18, boxstyle='round,pad=0.5', facecolor='#F8FAFC', edgecolor='#CBD5E1', lw=1.2)
        ax.add_patch(inv_box)
        ax.text(6, 19, 'Key Technical Invariants Owned by Speaker 2:', color='#0F172A', fontsize=8.5, fontweight='bold')
        ax.text(6, 15.5, '1. GiST Temporal Range Exclusion: EXCLUDE USING gist (venue_id WITH =, tsrange(start_time, end_time) WITH &&) WHERE (status = \'CONFIRMED\').', color='#334155', fontsize=7.2)
        ax.text(6, 12, '2. Sequential Approval State Machine: fn_process_event_approval() enforces strict ordering (Advisor -> Student Affairs -> Admin).', color='#334155', fontsize=7.2)
        ax.text(6, 8.5, '3. Full-Text Search (FTS): Weighted TSVECTOR with GIN indexing eliminates slow sequential LIKE queries and supports linguistic stemming.', color='#334155', fontsize=7.2)
        ax.text(6, 5.5, '4. Equipment Stock Requisitions: Associative equipment_bookings ties physical hardware quantities directly to verified event windows.', color='#334155', fontsize=7.2)

        pdf.savefig(fig); plt.close()

        # Page 2
        fig, ax = plt.subplots(figsize=(8.5, 11), dpi=250)
        ax.set_xlim(0, 100); ax.set_ylim(0, 100); ax.axis('off')
        fig.patch.set_facecolor('#FFFFFF')

        hdr = patches.Rectangle((0, 92), 100, 8, facecolor='#BE185D')
        ax.add_patch(hdr)
        ax.text(50, 96, 'LIVE DEMONSTRATION SCRIPT & VIVA QUESTIONS — SPEAKER 2', color='white', fontsize=11, fontweight='bold', ha='center')

        demo_box = patches.FancyBboxPatch((4, 55), 92, 35, boxstyle='round,pad=0.5', facecolor='#FFF1F2', edgecolor='#F43F5E', lw=1.2)
        ax.add_patch(demo_box)
        ax.text(6, 87.5, '🖥️ Step-by-Step Live Project Demonstration (Follow this exact sequence):', color='#BE185D', fontsize=9, fontweight='bold')
        
        ax.text(6, 83.5, 'Step 1: Event Draft Creation & Search Vector Trigger', color='#0F172A', fontsize=8, fontweight='bold')
        ax.text(8, 80.5, '• Login as Coordinator -> Create Event Proposal. Set Title: \'Deep Learning Summit\', Capacity: 150.', color='#334155', fontsize=7.2)
        ax.text(8, 78, '• Show event in \'PENDING_APPROVAL\' state. Explain that TSVECTOR trigger immediately indexes title & desc.', color='#334155', fontsize=7.2)

        ax.text(6, 74, 'Step 2: Sequential Multi-Tier Approval Demonstration', color='#0F172A', fontsize=8, fontweight='bold')
        ax.text(8, 71, '• Login as Faculty Advisor. Show the approval timeline. Click Approve with comments.', color='#334155', fontsize=7.2)
        ax.text(8, 68.5, '• Show status advancing to Student Affairs, then login as Admin to grant final approval. Status becomes \'APPROVED\'.', color='#334155', fontsize=7.2)

        ax.text(6, 64.5, 'Step 3: The GiST Double-Booking Showstopper Demonstration', color='#0F172A', fontsize=8, fontweight='bold')
        ax.text(8, 61.5, '• Open Venue Booking. Book \'Seminar Hall A\' from 10:00 AM to 01:00 PM. Booking confirms.', color='#334155', fontsize=7.2)
        ax.text(8, 59, '• Now submit a 2nd booking for SAME hall from 11:30 AM to 02:30 PM (overlapping interval).', color='#B91C1C', fontsize=7.2, fontweight='bold')
        ax.text(8, 56.5, '• Click Book: Show PostgreSQL throwing Exclusion Error! Explain that double-booking is impossible at DBMS engine.', color='#15803D', fontsize=7.2, fontweight='bold')

        qna_box = patches.FancyBboxPatch((4, 4), 92, 48, boxstyle='round,pad=0.5', facecolor='#EFF6FF', edgecolor='#2563EB', lw=1.2)
        ax.add_patch(qna_box)
        ax.text(6, 49, '💡 Evaluator Viva Questions & Ready Technical Answers:', color='#1D4ED8', fontsize=9, fontweight='bold')

        qas = [
            ("Q1: What is a GiST exclusion constraint and why is it better than application validation?",
             "Answer: Checking availability via SELECT ... WHERE start < new_end followed by INSERT suffers from phantom read race conditions under concurrent user load. GiST exclusion uses an index-level Generalized Search Tree with the && range overlap operator, serializing reservations and rejecting conflicts at the storage engine level in O(log N) time."),
            ("Q2: What is the purpose of btree_gist extension in PostgreSQL?",
             "Answer: Native GiST indexes only index geometric or range datatypes. To combine scalar equality on venue_id (venue_id WITH =) with interval overlap (tsrange WITH &&) in a single constraint, btree_gist is required."),
            ("Q3: How does your multi-tier approval state machine handle rejection?",
             "Answer: In fn_process_event_approval(), if any reviewer enters 'REJECTED', the function immediately updates events.approval_status = 'REJECTED' and halts subsequent levels. Higher tiers cannot approve an event until all prerequisite lower tiers approve.")
        ]
        curr_y = 44.5
        for q, a in qas:
            ax.text(6, curr_y, q, color='#1D4ED8', fontsize=8, fontweight='bold')
            curr_y -= 3.0
            ax.text(8, curr_y, a, color='#1E293B', fontsize=7.2, style='italic', wrap=True)
            curr_y -= 8.5

        pdf.savefig(fig); plt.close()
    print("Saved Shivansh PDF")

# -----------------------------------------------------------------------------
# STUDENT 3: SAUSHTHAV GOEL (1RV24CS257)
# -----------------------------------------------------------------------------
def build_saushthav_guide():
    doc_path = os.path.join(out_dir, 'Presentation_Guide_Saushthav_Goel.docx')
    pdf_path = os.path.join(out_dir, 'Presentation_Guide_Saushthav_Goel.pdf')

    d = docx.Document()
    for sec in d.sections:
        sec.top_margin = Inches(0.8)
        sec.bottom_margin = Inches(0.8)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(1.0)

    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("RV COLLEGE OF ENGINEERING® | DEPT. OF COMPUTER SCIENCE & ENGG.\n")
    apply_font(r, "Times New Roman", 11, bold=True, color=RGBColor(100, 116, 139))
    r = p.add_run("CAMPUS EVENT & CLUB MANAGEMENT SYSTEM — VIVA & DEMO GUIDE\n")
    apply_font(r, "Times New Roman", 14, bold=True, color=RGBColor(30, 58, 138))
    r = p.add_run("SPEAKER 3: SAUSHTHAV GOEL (USN: 1RV24CS257)\n")
    apply_font(r, "Times New Roman", 12, bold=True, color=RGBColor(15, 23, 42))
    r = p.add_run("Role: Capacity-Aware Registration, Waitlists, Attendance, Certificates & Audit")
    apply_font(r, "Times New Roman", 11, bold=False, italic=True, color=RGBColor(71, 85, 105))

    add_callout(d, "🎯 30-Second Opening Pitch to Evaluator",
                "\"Respected evaluators, I am Saushthav Goel (1RV24CS257). Completing our team's presentation, I own the participant lifecycle, "
                "attendance verification, gamification, and administrative auditability. I will demonstrate our Concurrency-Safe Waitlist Engine "
                "with DEFERRABLE constraints, automatic trigger-driven promotion, cryptographic UUID certificate issuance upon event completion, "
                "and tamper-evident JSONB audit logging across all sensitive database mutations.\"")

    p = d.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run("1. Technical Modules Owned by Speaker 3")
    apply_font(r, "Times New Roman", 13, bold=True, color=RGBColor(30, 58, 138))

    t = d.add_table(rows=1, cols=3)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_styling(t)
    t.cell(0, 0).paragraphs[0].text = "Module / Domain"
    apply_font(t.cell(0, 0).paragraphs[0].runs[0], "Times New Roman", 10, bold=True)
    t.cell(0, 1).paragraphs[0].text = "Target Tables & Keys"
    apply_font(t.cell(0, 1).paragraphs[0].runs[0], "Times New Roman", 10, bold=True)
    t.cell(0, 2).paragraphs[0].text = "Database-Level Mechanism"
    apply_font(t.cell(0, 2).paragraphs[0].runs[0], "Times New Roman", 10, bold=True)

    rows_s3 = [
        ("Registration & Waitlist", "event_registrations, event_waitlist", "fn_register_for_event() with SELECT ... FOR UPDATE; DEFERRABLE constraint on (event_id, position); trg_waitlist_promotion on cancellation."),
        ("Attendance & Certification", "attendance, certificates", "trg_attendance_points awards points and unlocks badges; trg_issue_certificates issues unique UUID codes via pgcrypto on COMPLETED status."),
        ("Analytics & Forensic Audit", "audit_log, feedback, user_badges, 4 SQL Views", "JSONB before-and-after snapshots via security-definer trigger; fn_club_score() composite scoring view vw_club_leaderboard.")
    ]
    for m, tk, dm in rows_s3:
        r = t.add_row()
        r.cells[0].paragraphs[0].text = m
        r.cells[0].width = Inches(1.6)
        r.cells[1].paragraphs[0].text = tk
        r.cells[1].width = Inches(2.2)
        r.cells[2].paragraphs[0].text = dm
        r.cells[2].width = Inches(2.4)
        for c_idx, cell in enumerate(r.cells):
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            apply_font(p.runs[0], "Times New Roman", 9.5, bold=(c_idx == 0))

    p = d.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run("2. Live Demonstration Script for the Evaluator")
    apply_font(r, "Times New Roman", 13, bold=True, color=RGBColor(30, 58, 138))

    demo_steps_3 = [
        ("Step 1: Capacity Exhaustion & FIFO Waitlist Placement", "Login as Student A. Click Register on an event with 1 seat remaining. Show status CONFIRMED and ticket code TKT-AI-8841 generated. Now login as Student B and click Register for the SAME event: Capacity is full! Show Student B placed at Position 1 in event_waitlist."),
        ("Step 2: The Showstopper Cancellation & Automatic Promotion Demo", "Switch back to Student A and click 'Cancel Registration'. Show that within the exact same database transaction, trigger trg_waitlist_promotion fires automatically: Student B's waitlist row transitions to CONFIRMED, a new ticket pass is issued, and a notification alert is inserted!"),
        ("Step 3: Attendance, Activity Points & UUID Certificates", "Coordinator opens Attendance sheet and marks Student B as 'PRESENT'. Show Student B's points balance increasing live from 50 to 70 points, unlocking a 'Silver Participant' badge! Then set the event to 'COMPLETED': show trigger trg_issue_certificates generating a verifiable digital certificate with a SHA-256 UUID code!"),
        ("Step 4: Forensic Audit Trail Inspection", "Open the audit_log table in Swagger UI or psql terminal: Show the structured JSONB before-and-after snapshot capturing exact column deltas, user ID, and timestamp.")
    ]
    for s_title, s_desc in demo_steps_3:
        p = d.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        r1 = p.add_run(s_title + ": ")
        apply_font(r1, "Times New Roman", 10.5, bold=True, color=RGBColor(21, 128, 61))
        r2 = p.add_run(s_desc)
        apply_font(r2, "Times New Roman", 10.5)

    p = d.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run("3. Top Evaluator Viva Questions & Killer Answers")
    apply_font(r, "Times New Roman", 13, bold=True, color=RGBColor(30, 58, 138))

    qas_3 = [
        ("Q1: How do you prevent race conditions when two students click 'Register' for the last remaining seat?",
         "Answer: In fn_register_for_event(), we execute SELECT capacity FROM events WHERE event_id = p_event_id FOR UPDATE. This row-level lock serializes concurrent transactions. The second transaction waits until the first commits, sees capacity = 0, and places the user into the waitlist instead."),
        ("Q2: Why did you declare the unique constraint on (event_id, position) as DEFERRABLE?",
         "Answer: When a student at position 2 cancels, subsequent students must be renumbered (e.g., 3 becomes 2, 4 becomes 3). Under standard constraints, an intermediate UPDATE throws a unique key violation. DEFERRABLE INITIALLY DEFERRED delays uniqueness checks until transaction commit."),
        ("Q3: How are certificates issued and protected against forgery?",
         "Answer: Trigger trg_issue_certificates fires strictly when event status transitions to COMPLETED. It queries verified PRESENT attendees and generates non-sequential UUID codes via pgcrypto. An external evaluator can verify authenticity by querying the public certificate code against our database.")
    ]
    for q, a in qas_3:
        p = d.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(2)
        r1 = p.add_run(q + "\n")
        apply_font(r1, "Times New Roman", 10.5, bold=True, color=RGBColor(180, 83, 9))
        r2 = p.add_run(a)
        apply_font(r2, "Times New Roman", 10.5, italic=True)

    d.save(doc_path)
    print("Saved Saushthav DOCX")

    # PDF
    with PdfPages(pdf_path) as pdf:
        fig, ax = plt.subplots(figsize=(8.5, 11), dpi=250)
        ax.set_xlim(0, 100); ax.set_ylim(0, 100); ax.axis('off')
        fig.patch.set_facecolor('#FFFFFF')

        hdr = patches.Rectangle((0, 91), 100, 9, facecolor='#1E3A8A')
        ax.add_patch(hdr)
        ax.text(50, 96.5, 'RV COLLEGE OF ENGINEERING® — DEPT. OF CSE', color='white', fontsize=11, fontweight='bold', ha='center')
        ax.text(50, 93, 'VIVA & PRESENTATION GUIDE | SPEAKER 3: SAUSHTHAV GOEL (1RV24CS257)', color='#93C5FD', fontsize=8.5, fontweight='bold', ha='center')

        role_box = patches.FancyBboxPatch((4, 82), 92, 7.5, boxstyle='round,pad=0.5', facecolor='#ECFEFF', edgecolor='#0E7490', lw=1.2)
        ax.add_patch(role_box)
        ax.text(6, 87, 'Assigned Ownership: Capacity-Aware Registration, Waitlists, Attendance & Audit', color='#0E7490', fontsize=9, fontweight='bold')
        ax.text(6, 83.5, 'Target Entities: event_registrations, event_waitlist, attendance, certificates, feedback, badges, user_badges, audit_log', color='#475569', fontsize=7.5)

        pitch_box = patches.FancyBboxPatch((4, 69), 92, 11.5, boxstyle='round,pad=0.5', facecolor='#FEF3C7', edgecolor='#D97706', lw=1.2)
        ax.add_patch(pitch_box)
        ax.text(6, 78, '🎯 30-Second Opening Pitch to Evaluator (Memorize & Speak):', color='#B45309', fontsize=8.5, fontweight='bold')
        pitch_txt = ("\"Respected evaluators, I am Saushthav Goel. Concluding our team's demonstration, I own the participant lifecycle, "
                     "attendance verification, gamification, and administrative accountability. I will demonstrate our Concurrency-Safe "
                     "Waitlist Engine with DEFERRABLE constraints, automatic promotion triggers upon cancellation, cryptographic UUID "
                     "certificate generation upon event completion, and immutable JSONB audit logging.\"")
        ax.text(6, 71, pitch_txt, color='#1E293B', fontsize=7.5, wrap=True, style='italic')

        dfd2_file = os.path.join(asset_dir, 'fig_dfd_level_2.png')
        if os.path.exists(dfd2_file):
            img = plt.imread(dfd2_file)
            ax.imshow(img, extent=[4, 96, 25, 66], aspect='auto', zorder=2)
            ax.text(50, 23.5, 'Figure 3: Detailed Sub-Process Flow (DFD Level 2) — Registration & Automatic Waitlist Promotion', fontsize=7.5, ha='center', color='#475569', style='italic')

        inv_box = patches.FancyBboxPatch((4, 4), 92, 18, boxstyle='round,pad=0.5', facecolor='#F8FAFC', edgecolor='#CBD5E1', lw=1.2)
        ax.add_patch(inv_box)
        ax.text(6, 19, 'Key Technical Invariants Owned by Speaker 3:', color='#0F172A', fontsize=8.5, fontweight='bold')
        ax.text(6, 15.5, '1. Row-Level Concurrency Locking: SELECT ... FOR UPDATE on events ensures serialization during registration spikes.', color='#334155', fontsize=7.2)
        ax.text(6, 12, '2. Atomic Trigger Promotion: trg_waitlist_promotion promotes earliest waitlisted student (position = 1) upon confirmed seat cancellation.', color='#334155', fontsize=7.2)
        ax.text(6, 8.5, '3. Cryptographic Verification: trg_issue_certificates generates UUID-based tokens via pgcrypto on event completion.', color='#334155', fontsize=7.2)
        ax.text(6, 5.5, '4. Forensic JSONB Audit Log: Captures complete old_data and new_data state payloads on every sensitive table modification.', color='#334155', fontsize=7.2)

        pdf.savefig(fig); plt.close()

        # Page 2
        fig, ax = plt.subplots(figsize=(8.5, 11), dpi=250)
        ax.set_xlim(0, 100); ax.set_ylim(0, 100); ax.axis('off')
        fig.patch.set_facecolor('#FFFFFF')

        hdr = patches.Rectangle((0, 92), 100, 8, facecolor='#0E7490')
        ax.add_patch(hdr)
        ax.text(50, 96, 'LIVE DEMONSTRATION SCRIPT & VIVA QUESTIONS — SPEAKER 3', color='white', fontsize=11, fontweight='bold', ha='center')

        demo_box = patches.FancyBboxPatch((4, 55), 92, 35, boxstyle='round,pad=0.5', facecolor='#ECFEFF', edgecolor='#06B6D4', lw=1.2)
        ax.add_patch(demo_box)
        ax.text(6, 87.5, '🖥️ Step-by-Step Live Project Demonstration (Follow this exact sequence):', color='#0E7490', fontsize=9, fontweight='bold')
        
        ax.text(6, 83.5, 'Step 1: Capacity Exhaustion & FIFO Waitlist Placement', color='#0F172A', fontsize=8, fontweight='bold')
        ax.text(8, 80.5, '• Student A registers for last remaining seat -> Status: CONFIRMED, digital pass generated.', color='#334155', fontsize=7.2)
        ax.text(8, 78, '• Student B registers for SAME event: Capacity full! Student B placed at Position 1 in event_waitlist.', color='#334155', fontsize=7.2)

        ax.text(6, 74, 'Step 2: The Showstopper Cancellation & Automatic Promotion Demo', color='#0F172A', fontsize=8, fontweight='bold')
        ax.text(8, 71, '• Student A cancels ticket. Show that in the SAME transaction, trg_waitlist_promotion fires automatically!', color='#B91C1C', fontsize=7.2, fontweight='bold')
        ax.text(8, 68.5, '• Refresh Student B: Status updated to CONFIRMED, pass generated, and notification alert inserted.', color='#15803D', fontsize=7.2, fontweight='bold')

        ax.text(6, 64.5, 'Step 3: Attendance Marking, Gamification & UUID Certificates', color='#0F172A', fontsize=8, fontweight='bold')
        ax.text(8, 61.5, '• Coordinator marks Student B as PRESENT in attendance. Show Student B activity points increasing live by +20.', color='#334155', fontsize=7.2)
        ax.text(8, 59, '• Mark event COMPLETED. Show certificates table generating verifiable UUID certificate with SHA-256 hash.', color='#334155', fontsize=7.2)
        ax.text(8, 56.5, '• Open audit_log in database/Swagger: Show before-and-after JSONB snapshot verifying full audit accountability.', color='#0F172A', fontsize=7.2)

        qna_box = patches.FancyBboxPatch((4, 4), 92, 48, boxstyle='round,pad=0.5', facecolor='#FEF3C7', edgecolor='#D97706', lw=1.2)
        ax.add_patch(qna_box)
        ax.text(6, 49, '💡 Evaluator Viva Questions & Ready Technical Answers:', color='#B45309', fontsize=9, fontweight='bold')

        qas = [
            ("Q1: How do you prevent race conditions when two students click Register for the last seat?",
             "Answer: fn_register_for_event() acquires a row-level lock via SELECT capacity FROM events WHERE event_id = p_event_id FOR UPDATE. The second transaction is queued behind the lock, observes capacity is exhausted, and safely enqueues to the waitlist."),
            ("Q2: Why is the waitlist position constraint DEFERRABLE INITIALLY DEFERRED?",
             "Answer: When a waitlisted student cancels, all subsequent positions are decremented by 1. Under standard constraints, updating position 3 to 2 while position 2 exists throws a duplicate key error. Deferring the check allows PostgreSQL to validate uniqueness at transaction commit."),
            ("Q3: How are certificates cryptographically verified without a blockchain?",
             "Answer: When an event completes, trg_issue_certificates generates a unique UUID code via pgcrypto and stores a deterministic SHA-256 hash of (certificate_code, user_id, event_id). Anyone can verify authenticity by verifying the hash against the public endpoint.")
        ]
        curr_y = 44.5
        for q, a in qas:
            ax.text(6, curr_y, q, color='#B45309', fontsize=8, fontweight='bold')
            curr_y -= 3.0
            ax.text(8, curr_y, a, color='#1E293B', fontsize=7.2, style='italic', wrap=True)
            curr_y -= 8.5

        pdf.savefig(fig); plt.close()
    print("Saved Saushthav PDF")

if __name__ == '__main__':
    build_hamzah_guide()
    build_shivansh_guide()
    build_saushthav_guide()
    print("ALL 3 GUIDES GENERATED SUCCESSFULLY!")
