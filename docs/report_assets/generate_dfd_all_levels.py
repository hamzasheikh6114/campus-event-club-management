import os
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.path import Path

out_dir = r'C:/Users/91882/OneDrive/Desktop/dbms/campus-event-club-management/docs/report_assets'
os.makedirs(out_dir, exist_ok=True)

# Set high-quality styling
plt.rcParams['font.family'] = 'DejaVu Sans'
plt.rcParams['font.size'] = 8.5

# =============================================================================
# 1. GENERATE DFD LEVEL 0 (CONTEXT DIAGRAM)
# =============================================================================
def generate_dfd_level_0():
    fig, ax = plt.subplots(figsize=(11, 7.5), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis('off')
    fig.patch.set_facecolor('#FFFFFF')

    # Title Banner
    ax.text(50, 96, 'DATA FLOW DIAGRAM (DFD) LEVEL 0 — CONTEXT DIAGRAM', fontsize=13, fontweight='bold', ha='center', color='#0F172A')
    ax.text(50, 93, 'Project: Campus Event & Club Management System (PostgreSQL 14+)', fontsize=9.5, fontstyle='italic', ha='center', color='#475569')

    # Central Process 0.0 (Circle)
    proc_circle = patches.Circle((50, 48), 14, edgecolor='#1D4ED8', facecolor='#EFF6FF', linewidth=2.5, zorder=3)
    ax.add_patch(proc_circle)
    ax.plot([36.5, 63.5], [54, 54], color='#1D4ED8', lw=1.2, zorder=4)
    ax.text(50, 56.5, '0.0', fontsize=11, fontweight='bold', ha='center', va='center', color='#1E40AF', zorder=5)
    ax.text(50, 48, 'CAMPUS EVENT\n& CLUB MANAGEMENT\nSYSTEM', fontsize=9, fontweight='bold', ha='center', va='center', color='#1E3A8A', zorder=5)
    ax.text(50, 39, '(Central Engine)', fontsize=7.5, fontstyle='italic', ha='center', va='center', color='#3B82F6', zorder=5)

    # External Entities (6 Entities around the perimeter)
    entities = [
        # (id, name, x, y, w, h, fill, border)
        ('E1', 'Student / General User', 14, 78, 22, 10, '#FEF3C7', '#B45309'),
        ('E2', 'Club Coordinator', 14, 48, 22, 10, '#F0FDF4', '#15803D'),
        ('E3', 'Faculty Club Advisor', 14, 18, 22, 10, '#EFF6FF', '#1D4ED8'),
        ('E4', 'Administrator / Student Affairs', 86, 78, 22, 10, '#FDF2F8', '#BE185D'),
        ('E5', 'Venue & Equipment Manager', 86, 48, 22, 10, '#F5F3FF', '#6D28D9'),
        ('E6', 'External Corporate Sponsor', 86, 18, 22, 10, '#ECFEFF', '#0E7490')
    ]

    for eid, ename, cx, cy, w, h, bg, bdr in entities:
        # Entity Box
        box = patches.Rectangle((cx - w/2, cy - h/2), w, h, edgecolor=bdr, facecolor=bg, linewidth=1.8, zorder=3)
        ax.add_patch(box)
        # ID badge
        ax.plot([cx - w/2, cx - w/2 + 5], [cy + h/2, cy + h/2], color=bdr, lw=1.8)
        id_badge = patches.Rectangle((cx - w/2, cy + h/2 - 3.2), 5, 3.2, facecolor=bdr, edgecolor=bdr, zorder=4)
        ax.add_patch(id_badge)
        ax.text(cx - w/2 + 2.5, cy + h/2 - 1.6, eid, color='white', fontsize=7.5, fontweight='bold', ha='center', va='center', zorder=5)
        # Name
        ax.text(cx + 1, cy, ename, fontsize=8, fontweight='bold', ha='center', va='center', color='#0F172A', zorder=5)

    # Data Flow Connectors and Label Callouts
    flows = [
        # E1 Student -> 0.0
        ((25, 78), (38, 57), '• Registration Request\n• Waitlist Request\n• Star Rating & Feedback', '#B45309', (28, 66), 'left'),
        # 0.0 -> E1 Student
        ((39, 59), (25, 80), '• Event Catalog & Passes\n• Promotion Alerts\n• Verified Certificates', '#1D4ED8', (35, 74), 'right'),

        # E2 Coordinator -> 0.0
        ((25, 49), (36, 49), '• Event Proposals\n• Expense Claims\n• Venue/Equip Requests', '#15803D', (30, 52), 'center'),
        # 0.0 -> E2 Coordinator
        ((36, 46), (25, 46), '• Approval Decisions\n• Budget Balances\n• Attendee Rosters', '#15803D', (30, 42), 'center'),

        # E3 Advisor -> 0.0
        ((25, 19), (38, 39), '• Level-1 Approvals\n• Review Comments', '#1D4ED8', (28, 29), 'left'),
        # 0.0 -> E3 Advisor
        ((40, 37), (25, 17), '• Pending Proposals\n• Club Health Stats', '#1D4ED8', (35, 23), 'right'),

        # E4 Administrator -> 0.0
        ((75, 78), (62, 57), '• L2/L3 Final Approvals\n• Annual Budget Grants\n• System Role Config', '#BE185D', (72, 66), 'right'),
        # 0.0 -> E4 Administrator
        ((61, 59), (75, 80), '• Pending Approval Queue\n• Institutional Analytics\n• Forensic Audit Logs', '#BE185D', (65, 74), 'left'),

        # E5 Venue Manager -> 0.0
        ((75, 49), (64, 49), '• Booking Confirmations\n• Maintenance Schedules', '#6D28D9', (70, 52), 'center'),
        # 0.0 -> E5 Venue Manager
        ((64, 46), (75, 46), '• Hall Requisitions\n• GiST Conflict Alerts', '#6D28D9', (70, 42), 'center'),

        # E6 Sponsor -> 0.0
        ((75, 19), (62, 39), '• Sponsorship Pledges\n• Contribution Details', '#0E7490', (72, 29), 'right'),
        # 0.0 -> E6 Sponsor
        ((60, 37), (75, 17), '• Impact Analytics\n• Sponsorship Receipts', '#0E7490', (65, 23), 'left'),
    ]

    for (x1, y1), (x2, y2), text, col, (tx, ty), align in flows:
        ax.annotate('', xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle='->', color=col, lw=1.3, shrinkA=3, shrinkB=3), zorder=2)
        ax.text(tx, ty, text, fontsize=6.8, ha=align, va='center', color='#1E293B',
                bbox=dict(boxstyle='round,pad=0.25', facecolor='#FFFFFF', edgecolor='#CBD5E1', lw=0.8, alpha=0.92), zorder=4)

    plt.tight_layout()
    plt.savefig(os.path.join(out_dir, 'fig_dfd_level_0.png'), dpi=300)
    plt.close()
    print('Generated fig_dfd_level_0.png successfully')

# =============================================================================
# 2. GENERATE DFD LEVEL 1 (FUNCTIONAL PROCESS DECOMPOSITION)
# =============================================================================
def generate_dfd_level_1():
    fig, ax = plt.subplots(figsize=(14, 9.5), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis('off')
    fig.patch.set_facecolor('#FFFFFF')

    # Title
    ax.text(50, 97, 'DATA FLOW DIAGRAM (DFD) LEVEL 1 — SYSTEM PROCESS DECOMPOSITION', fontsize=13, fontweight='bold', ha='center', color='#0F172A')
    ax.text(50, 94.5, 'Decomposition of Process 0.0 into Eight Core Sub-Processes and Eight Data Stores (D1 to D8)', fontsize=9.5, fontstyle='italic', ha='center', color='#475569')

    # 8 Processes (Arranged in 2 balanced rows)
    # Row 1 (y=72): 1.0, 2.0, 3.0, 4.0
    # Row 2 (y=28): 5.0, 6.0, 7.0, 8.0
    processes = [
        ('1.0', 'User & Access\nManagement', 14, 72, '#EFF6FF', '#1D4ED8'),
        ('2.0', 'Club Governance\n& Members', 38, 72, '#F0FDF4', '#15803D'),
        ('3.0', 'Finance & Budget\nAccounting', 62, 72, '#FEF3C7', '#B45309'),
        ('4.0', 'Event Lifecycle\n& Approvals', 86, 72, '#FDF2F8', '#BE185D'),
        
        ('5.0', 'Venue & Equip\nReservation', 14, 28, '#F5F3FF', '#6D28D9'),
        ('6.0', 'Registration &\nWaitlist Queue', 38, 28, '#ECFEFF', '#0E7490'),
        ('7.0', 'Attendance &\nCertification', 62, 28, '#EFF6FF', '#2563EB'),
        ('8.0', 'Feedback, Badges\n& Audit Trail', 86, 28, '#FFF1F2', '#E11D48')
    ]

    for pid, pname, px, py, bg, bdr in processes:
        box = patches.FancyBboxPatch((px - 9.5, py - 6.5), 19, 13, boxstyle='round,pad=0.8', edgecolor=bdr, facecolor=bg, lw=1.8, zorder=3)
        ax.add_patch(box)
        # Process divider line
        ax.plot([px - 8.5, px + 8.5], [py + 2.2, py + 2.2], color=bdr, lw=1.0, zorder=4)
        ax.text(px, py + 4.2, f'Process {pid}', fontsize=8, fontweight='bold', ha='center', va='center', color=bdr, zorder=5)
        ax.text(px, py - 1.8, pname, fontsize=7.5, fontweight='bold', ha='center', va='center', color='#0F172A', zorder=5)

    # 8 Data Stores (Arranged centrally across y=50)
    # Using Gane-Sarson open-ended rectangle notation: parallel lines with ID bar
    datastores = [
        ('D1', 'Users & Roles', 14, 50),
        ('D2', 'Clubs & Members', 38, 50),
        ('D3', 'Budgets & Expenses', 62, 50),
        ('D4', 'Events & Approvals', 86, 50),
        ('D5', 'Venues & Bookings', 14, 10),
        ('D6', 'Registrations/Waitlist', 38, 10),
        ('D7', 'Attendance & Certs', 62, 10),
        ('D8', 'Audit Log & Badges', 86, 10)
    ]

    for did, dname, dx, dy in datastores:
        # Open-ended rectangle
        w, h = 18, 5.5
        # Top line
        ax.plot([dx - w/2, dx + w/2], [dy + h/2, dy + h/2], color='#334155', lw=1.5, zorder=4)
        # Bottom line
        ax.plot([dx - w/2, dx + w/2], [dy - h/2, dy - h/2], color='#334155', lw=1.5, zorder=4)
        # Left bar (enclosed)
        ax.plot([dx - w/2, dx - w/2], [dy - h/2, dy + h/2], color='#334155', lw=1.5, zorder=4)
        # ID delimiter line
        ax.plot([dx - w/2 + 4.5, dx - w/2 + 4.5], [dy - h/2, dy + h/2], color='#334155', lw=1.2, zorder=4)
        # Fill
        bg_rect = patches.Rectangle((dx - w/2, dy - h/2), w, h, facecolor='#F8FAFC', edgecolor='none', zorder=2)
        ax.add_patch(bg_rect)
        # Texts
        ax.text(dx - w/2 + 2.2, dy, did, fontsize=7.5, fontweight='bold', ha='center', va='center', color='#1E293B', zorder=5)
        ax.text(dx + 2.2, dy, dname, fontsize=7, fontweight='bold', ha='center', va='center', color='#334155', zorder=5)

    # External Entities on Borders
    ext_entities = [
        ('E1', 'Student User', 2, 88, '#FEF3C7', '#B45309'),
        ('E2', 'Coordinator', 38, 88, '#F0FDF4', '#15803D'),
        ('E3', 'Advisor', 62, 88, '#EFF6FF', '#1D4ED8'),
        ('E4', 'Administrator', 86, 88, '#FDF2F8', '#BE185D'),
        ('E5', 'Venue Mgr', 2, 28, '#F5F3FF', '#6D28D9'),
        ('E6', 'Sponsor', 98, 28, '#ECFEFF', '#0E7490')
    ]

    for eid, ename, ex, ey, bg, bdr in ext_entities:
        w, h = 10, 5
        box = patches.Rectangle((ex - w/2, ey - h/2), w, h, edgecolor=bdr, facecolor=bg, lw=1.5, zorder=4)
        ax.add_patch(box)
        ax.text(ex, ey, f'[{eid}]\n{ename}', fontsize=6.5, fontweight='bold', ha='center', va='center', color='#0F172A', zorder=5)

    # Process to Store Connections (Vertical Bidirectional Arrows with labels)
    p_to_d_links = [
        # Process, Store, label_up, label_down
        ((14, 65.5), (14, 52.8), 'Auth / Profile', 'Role Grants'),
        ((38, 65.5), (38, 52.8), 'Charter / Officers', 'Roster Info'),
        ((62, 65.5), (62, 52.8), 'Expense Voucher', 'Budget Check'),
        ((86, 65.5), (86, 52.8), 'Event Metadata', 'Approval State'),

        ((14, 21.5), (14, 12.8), 'Booking Request', 'GiST Range Check'),
        ((38, 21.5), (38, 12.8), 'Registration Slot', 'Waitlist Promotion'),
        ((62, 21.5), (62, 12.8), 'Attendance Mark', 'UUID Certificate'),
        ((86, 21.5), (86, 12.8), 'Rating / Feedback', 'JSONB Snapshot')
    ]

    for (x1, y1), (x2, y2), lbl1, lbl2 in p_to_d_links:
        ax.annotate('', xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle='<->', color='#2563EB', lw=1.2, shrinkA=2, shrinkB=2), zorder=2)
        mid_y = (y1 + y2) / 2
        ax.text(x1 + 0.5, mid_y, f'{lbl1}\n({lbl2})', fontsize=6, ha='left', va='center', color='#475569',
                bbox=dict(boxstyle='round,pad=0.15', facecolor='#FFFFFF', edgecolor='#CBD5E1', lw=0.6, alpha=0.9), zorder=5)

    # Inter-Process Connections
    # 2.0 -> 3.0 (Club ID for Budget)
    ax.annotate('', xy=(52.5, 72), xytext=(47.5, 72),
                arrowprops=dict(arrowstyle='->', color='#15803D', lw=1.2), zorder=2)
    ax.text(50, 74, 'Club ID', fontsize=6.5, fontweight='bold', ha='center', va='bottom', color='#15803D')

    # 4.0 -> 5.0 (Event Hall Requisition across)
    ax.annotate('', xy=(23.5, 30), xytext=(80, 65.5),
                arrowprops=dict(arrowstyle='->', color='#BE185D', lw=1.0, connectionstyle='arc3,rad=-0.15'), zorder=2)
    ax.text(55, 41, 'Schedule Window (Event ID)', fontsize=6.5, fontweight='bold', ha='center', va='center', color='#BE185D',
            bbox=dict(boxstyle='round,pad=0.2', facecolor='#FFF1F2', edgecolor='#FDA4AF', lw=0.6))

    # 4.0 -> 6.0 (Approved Event ID opens Registrations)
    ax.annotate('', xy=(44, 34.5), xytext=(82, 65.5),
                arrowprops=dict(arrowstyle='->', color='#0E7490', lw=1.1, connectionstyle='arc3,rad=0.1'), zorder=2)
    ax.text(67, 59, 'Approved Event (Capacity)', fontsize=6.5, fontweight='bold', ha='center', va='center', color='#0E7490',
            bbox=dict(boxstyle='round,pad=0.2', facecolor='#ECFEFF', edgecolor='#A5F3FC', lw=0.6))

    # 6.0 -> 7.0 (Confirmed Attendees for Attendance)
    ax.annotate('', xy=(52.5, 28), xytext=(47.5, 28),
                arrowprops=dict(arrowstyle='->', color='#0E7490', lw=1.2), zorder=2)
    ax.text(50, 26, 'Attendee Roster', fontsize=6.5, fontweight='bold', ha='center', va='top', color='#0E7490')

    # 7.0 -> 8.0 (Present Attendees for Badges & Feedback)
    ax.annotate('', xy=(76.5, 28), xytext=(71.5, 28),
                arrowprops=dict(arrowstyle='->', color='#2563EB', lw=1.2), zorder=2)
    ax.text(74, 26, 'Verified Presence', fontsize=6.5, fontweight='bold', ha='center', va='top', color='#2563EB')

    # Entity to Process Connections
    ax.annotate('', xy=(14, 78.5), xytext=(7, 86), arrowprops=dict(arrowstyle='->', color='#B45309', lw=1.1), zorder=2)
    ax.annotate('', xy=(38, 78.5), xytext=(38, 85.5), arrowprops=dict(arrowstyle='->', color='#15803D', lw=1.1), zorder=2)
    ax.annotate('', xy=(86, 78.5), xytext=(86, 85.5), arrowprops=dict(arrowstyle='->', color='#BE185D', lw=1.1), zorder=2)

    plt.tight_layout()
    plt.savefig(os.path.join(out_dir, 'fig_dfd_level_1.png'), dpi=300)
    plt.close()
    print('Generated fig_dfd_level_1.png successfully')

# =============================================================================
# 3. GENERATE DFD LEVEL 2 (SUB-PROCESS DECOMPOSITION)
# =============================================================================
def generate_dfd_level_2():
    fig, ax = plt.subplots(figsize=(13, 9.0), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis('off')
    fig.patch.set_facecolor('#FFFFFF')

    # Title
    ax.text(50, 97, 'DATA FLOW DIAGRAM (DFD) LEVEL 2 — DETAILED SUB-PROCESS DECOMPOSITION', fontsize=12.5, fontweight='bold', ha='center', color='#0F172A')
    ax.text(50, 94.5, 'Sub-Process Breakdown for Process 4.0 (Event Lifecycle & Approvals) and Process 6.0 (Waitlist & Registration)', fontsize=9, fontstyle='italic', ha='center', color='#475569')

    # Boundary Boxes separating the two decomposed modules
    b1 = patches.FancyBboxPatch((2, 50), 96, 42, boxstyle='round,pad=0.8', facecolor='#F8FAFC', edgecolor='#CBD5E1', lw=1.2, ls='--', zorder=1)
    ax.add_patch(b1)
    ax.text(4, 90, 'MODULE A: DECOMPOSITION OF PROCESS 4.0 (EVENT LIFECYCLE & MULTILEVEL APPROVALS)', fontsize=8.5, fontweight='bold', color='#1E40AF', zorder=2)

    b2 = patches.FancyBboxPatch((2, 4), 96, 43, boxstyle='round,pad=0.8', facecolor='#F8FAFC', edgecolor='#CBD5E1', lw=1.2, ls='--', zorder=1)
    ax.add_patch(b2)
    ax.text(4, 45, 'MODULE B: DECOMPOSITION OF PROCESS 6.0 (CAPACITY-AWARE REGISTRATION & WAITLIST PROMOTION)', fontsize=8.5, fontweight='bold', color='#0E7490', zorder=2)

    # -------------------------------------------------------------
    # SUB-PROCESSES FOR PROCESS 4.0
    # -------------------------------------------------------------
    p4_sub = [
        ('4.1', 'Event Proposal\n& Draft Creation', 15, 75, '#EFF6FF', '#1D4ED8'),
        ('4.2', 'Sequential Multi-Tier\nApproval Routing', 38, 75, '#FDF2F8', '#BE185D'),
        ('4.3', 'Conflict Check &\nResource Binding', 62, 75, '#F5F3FF', '#6D28D9'),
        ('4.4', 'Event Publication\n& GIN Indexing', 85, 75, '#F0FDF4', '#15803D'),
    ]

    for sid, sname, sx, sy, bg, bdr in p4_sub:
        box = patches.FancyBboxPatch((sx - 9, sy - 6), 18, 12, boxstyle='round,pad=0.6', edgecolor=bdr, facecolor=bg, lw=1.5, zorder=3)
        ax.add_patch(box)
        ax.plot([sx - 8, sx + 8], [sy + 2, sy + 2], color=bdr, lw=0.9, zorder=4)
        ax.text(sx, sy + 3.8, f'Sub-Process {sid}', fontsize=7.5, fontweight='bold', ha='center', va='center', color=bdr, zorder=5)
        ax.text(sx, sy - 1.8, sname, fontsize=7.2, fontweight='bold', ha='center', va='center', color='#0F172A', zorder=5)

    # Data Stores for 4.0
    d4_stores = [
        ('D4.1', 'events (Draft State)', 26, 58),
        ('D4.2', 'event_approvals (L1-L3)', 50, 58),
        ('D5', 'venue_bookings (GiST)', 74, 58)
    ]
    for did, dname, dx, dy in d4_stores:
        w, h = 18, 4.8
        ax.plot([dx - w/2, dx + w/2], [dy + h/2, dy + h/2], color='#334155', lw=1.3, zorder=4)
        ax.plot([dx - w/2, dx + w/2], [dy - h/2, dy - h/2], color='#334155', lw=1.3, zorder=4)
        ax.plot([dx - w/2, dx - w/2], [dy - h/2, dy + h/2], color='#334155', lw=1.3, zorder=4)
        ax.plot([dx - w/2 + 4.5, dx - w/2 + 4.5], [dy - h/2, dy + h/2], color='#334155', lw=1.0, zorder=4)
        bg_r = patches.Rectangle((dx - w/2, dy - h/2), w, h, facecolor='#FFFFFF', edgecolor='none', zorder=2)
        ax.add_patch(bg_r)
        ax.text(dx - w/2 + 2.2, dy, did, fontsize=7, fontweight='bold', ha='center', va='center', color='#1E293B', zorder=5)
        ax.text(dx + 2.2, dy, dname, fontsize=6.8, fontweight='bold', ha='center', va='center', color='#334155', zorder=5)

    # Arrows for 4.0
    # 4.1 -> 4.2
    ax.annotate('', xy=(29, 75), xytext=(24, 75), arrowprops=dict(arrowstyle='->', color='#1D4ED8', lw=1.2), zorder=2)
    ax.text(26.5, 77, 'Draft Event ID', fontsize=6.5, ha='center', color='#1D4ED8', fontweight='bold')
    # 4.2 -> 4.3
    ax.annotate('', xy=(53, 75), xytext=(47, 75), arrowprops=dict(arrowstyle='->', color='#BE185D', lw=1.2), zorder=2)
    ax.text(50, 77, 'Tier Approvals OK', fontsize=6.5, ha='center', color='#BE185D', fontweight='bold')
    # 4.3 -> 4.4
    ax.annotate('', xy=(76, 75), xytext=(71, 75), arrowprops=dict(arrowstyle='->', color='#6D28D9', lw=1.2), zorder=2)
    ax.text(73.5, 77, 'No Conflict (GiST)', fontsize=6.5, ha='center', color='#6D28D9', fontweight='bold')

    # Stores links for 4.0
    ax.annotate('', xy=(22, 60.5), xytext=(17, 69), arrowprops=dict(arrowstyle='->', color='#475569', lw=1.0), zorder=2)
    ax.text(17.5, 63, 'Insert Draft', fontsize=6, color='#475569')

    ax.annotate('', xy=(44, 60.5), xytext=(39, 69), arrowprops=dict(arrowstyle='<->', color='#475569', lw=1.0), zorder=2)
    ax.text(39.5, 63, 'fn_process_approval()', fontsize=6, color='#475569')

    ax.annotate('', xy=(68, 60.5), xytext=(63, 69), arrowprops=dict(arrowstyle='<->', color='#475569', lw=1.0), zorder=2)
    ax.text(63.5, 63, 'EXCLUDE gist (&&)', fontsize=6, color='#475569')

    # -------------------------------------------------------------
    # SUB-PROCESSES FOR PROCESS 6.0
    # -------------------------------------------------------------
    p6_sub = [
        ('6.1', 'Check Seat Capacity\n(SELECT FOR UPDATE)', 15, 27, '#ECFEFF', '#0E7490'),
        ('6.2', 'Confirm Registration\n& Issue E-Pass', 38, 27, '#F0FDF4', '#15803D'),
        ('6.3', 'Enqueue Waitlist\n(FIFO Queue)', 62, 27, '#FEF3C7', '#B45309'),
        ('6.4', 'Cancellation &\nTrigger Promotion', 85, 27, '#FFF1F2', '#E11D48'),
    ]

    for sid, sname, sx, sy, bg, bdr in p6_sub:
        box = patches.FancyBboxPatch((sx - 9, sy - 6), 18, 12, boxstyle='round,pad=0.6', edgecolor=bdr, facecolor=bg, lw=1.5, zorder=3)
        ax.add_patch(box)
        ax.plot([sx - 8, sx + 8], [sy + 2, sy + 2], color=bdr, lw=0.9, zorder=4)
        ax.text(sx, sy + 3.8, f'Sub-Process {sid}', fontsize=7.5, fontweight='bold', ha='center', va='center', color=bdr, zorder=5)
        ax.text(sx, sy - 1.8, sname, fontsize=7.2, fontweight='bold', ha='center', va='center', color='#0F172A', zorder=5)

    # Data Stores for 6.0
    d6_stores = [
        ('D6.1', 'events (capacity)', 26, 10),
        ('D6.2', 'event_registrations', 50, 10),
        ('D6.3', 'event_waitlist (FIFO)', 74, 10)
    ]
    for did, dname, dx, dy in d6_stores:
        w, h = 18, 4.8
        ax.plot([dx - w/2, dx + w/2], [dy + h/2, dy + h/2], color='#334155', lw=1.3, zorder=4)
        ax.plot([dx - w/2, dx + w/2], [dy - h/2, dy - h/2], color='#334155', lw=1.3, zorder=4)
        ax.plot([dx - w/2, dx - w/2], [dy - h/2, dy + h/2], color='#334155', lw=1.3, zorder=4)
        ax.plot([dx - w/2 + 4.5, dx - w/2 + 4.5], [dy - h/2, dy + h/2], color='#334155', lw=1.0, zorder=4)
        bg_r = patches.Rectangle((dx - w/2, dy - h/2), w, h, facecolor='#FFFFFF', edgecolor='none', zorder=2)
        ax.add_patch(bg_r)
        ax.text(dx - w/2 + 2.2, dy, did, fontsize=7, fontweight='bold', ha='center', va='center', color='#1E293B', zorder=5)
        ax.text(dx + 2.2, dy, dname, fontsize=6.8, fontweight='bold', ha='center', va='center', color='#334155', zorder=5)

    # Branching Flows for 6.0
    # 6.1 -> 6.2 (If seats < capacity)
    ax.annotate('', xy=(29, 29), xytext=(24, 29), arrowprops=dict(arrowstyle='->', color='#15803D', lw=1.2), zorder=2)
    ax.text(26.5, 31, '[Seats Free]', fontsize=6.5, ha='center', color='#15803D', fontweight='bold')
    
    # 6.1 -> 6.3 (If seats == capacity)
    ax.annotate('', xy=(53, 24), xytext=(24, 24),
                arrowprops=dict(arrowstyle='->', color='#B45309', lw=1.2, connectionstyle='arc3,rad=-0.15'), zorder=2)
    ax.text(38.5, 19.5, '[Capacity Full -> Queue FIFO]', fontsize=6.5, ha='center', color='#B45309', fontweight='bold')

    # 6.2 -> 6.4 (When cancellation occurs)
    ax.annotate('', xy=(76, 27), xytext=(47, 27), arrowprops=dict(arrowstyle='->', color='#E11D48', lw=1.2), zorder=2)
    ax.text(61.5, 29, 'Student Cancels Seat', fontsize=6.5, ha='center', color='#E11D48', fontweight='bold')

    # 6.4 -> 6.3 / 6.2 (Promotion Trigger loop)
    ax.annotate('', xy=(47, 31), xytext=(76, 31),
                arrowprops=dict(arrowstyle='->', color='#0E7490', lw=1.2, connectionstyle='arc3,rad=-0.15'), zorder=2)
    ax.text(61.5, 36.5, 'trg_waitlist_promotion (Promote Earliest Rank 1)', fontsize=6.5, ha='center', color='#0E7490', fontweight='bold',
            bbox=dict(boxstyle='round,pad=0.2', facecolor='#ECFEFF', edgecolor='#A5F3FC', lw=0.6))

    # Stores links for 6.0
    ax.annotate('', xy=(20, 12.5), xytext=(17, 21), arrowprops=dict(arrowstyle='<->', color='#475569', lw=1.0), zorder=2)
    ax.text(16.5, 15.5, 'Read Capacity', fontsize=6, color='#475569')

    ax.annotate('', xy=(44, 12.5), xytext=(39, 21), arrowprops=dict(arrowstyle='->', color='#475569', lw=1.0), zorder=2)
    ax.text(39.5, 15.5, 'Insert CONFIRMED', fontsize=6, color='#475569')

    ax.annotate('', xy=(68, 12.5), xytext=(63, 21), arrowprops=dict(arrowstyle='->', color='#475569', lw=1.0), zorder=2)
    ax.text(63.5, 15.5, 'Insert WAITLIST', fontsize=6, color='#475569')

    plt.tight_layout()
    plt.savefig(os.path.join(out_dir, 'fig_dfd_level_2.png'), dpi=300)
    plt.close()
    print('Generated fig_dfd_level_2.png successfully')

if __name__ == '__main__':
    generate_dfd_level_0()
    generate_dfd_level_1()
    generate_dfd_level_2()
