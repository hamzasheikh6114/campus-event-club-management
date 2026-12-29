with open('docs/generate_report_v3.py', 'r', encoding='utf-8') as f:
    text = f.read()

# Update List of Figures table in preliminaries to include Figure 4.3
old_lof = """    lof_data = [
        ('Figure 3.1', 'Entity-Relationship (ER) Diagram of Campus Event & Club Management System', '13'),
        ('Figure 4.1', 'Data Flow Diagram (DFD) Level 0 — Context-Level Interaction', '17'),
        ('Figure 4.2', 'Data Flow Diagram (DFD) Level 1 — Functional Decomposition Across Sub-Processes', '18'),
        ('Figure 5.1', 'Relational Schema Architecture Across 5 Core Table Groups', '20'),"""

new_lof = """    lof_data = [
        ('Figure 3.1', 'Entity-Relationship (ER) Diagram of Campus Event & Club Management System', '13'),
        ('Figure 4.1', 'Data Flow Diagram (DFD) Level 0 — Context-Level Interaction', '17'),
        ('Figure 4.2', 'Data Flow Diagram (DFD) Level 1 — Functional Decomposition Across Sub-Processes', '18'),
        ('Figure 4.3', 'Data Flow Diagram (DFD) Level 2 — Detailed Sub-Process Decomposition', '19'),
        ('Figure 5.1', 'Relational Schema Architecture Across 5 Core Table Groups', '21'),"""

text = text.replace(old_lof, new_lof)

# In Chapter 4 Section 4.4, add the Figure 4.3 embed and caption
old_ch4_4 = """    add_p("Process 4.0: Registration & Waitlist Management Decomposition:", bold=True, space_before=6, space_after=2)
    add_bullet("4.1 Check Capacity:", "Compares active confirmed registrations against events.capacity.", font_size=11.5, indent=0.25)
    add_bullet("4.2 Register User:", "Atomically inserts a CONFIRMED record into event_registrations if capacity remains.", font_size=11.5, indent=0.25)
    add_bullet("4.3 Add User to Waitlist:", "Assigns ordered queue position in event_waitlist when capacity is exhausted.", font_size=11.5, indent=0.25)
    add_bullet("4.4 Cancel Registration:", "Marks cancellation timestamp (cancelled_at) on the registration record.", font_size=11.5, indent=0.25)
    add_bullet("4.5 Promote Waitlisted User:", "trg_waitlist_promotion fires automatically to promote the earliest waiting student and dispatches a notification.", font_size=11.5, indent=0.25)

    doc.add_page_break()"""

new_ch4_4 = """    add_p("Process 4.0: Registration & Waitlist Management Decomposition:", bold=True, space_before=6, space_after=2)
    add_bullet("4.1 Check Capacity:", "Compares active confirmed registrations against events.capacity.", font_size=11.5, indent=0.25)
    add_bullet("4.2 Register User:", "Atomically inserts a CONFIRMED record into event_registrations if capacity remains.", font_size=11.5, indent=0.25)
    add_bullet("4.3 Add User to Waitlist:", "Assigns ordered queue position in event_waitlist when capacity is exhausted.", font_size=11.5, indent=0.25)
    add_bullet("4.4 Cancel Registration:", "Marks cancellation timestamp (cancelled_at) on the registration record.", font_size=11.5, indent=0.25)
    add_bullet("4.5 Promote Waitlisted User:", "trg_waitlist_promotion fires automatically to promote the earliest waiting student and dispatches a notification.", font_size=11.5, indent=0.25)

    add_p("Figure 4.3 depicts the detailed Level 2 Data Flow Diagram illustrating the step-by-step sub-process state transitions, branching validation logic, and automated trigger interactions for both Event Approval and Waitlist Queuing:")
    dfd2_path = os.path.join(asset_dir, 'fig_dfd_level_2.png')
    add_figure(dfd2_path, '4.3', 'Data Flow Diagram Level 2 — Detailed Sub-Process Decomposition for Event Lifecycle and Waitlist Queue', width=Inches(6.2))

    doc.add_page_break()"""

text = text.replace(old_ch4_4, new_ch4_4)

with open('docs/generate_report_v3.py', 'w', encoding='utf-8') as f:
    f.write(text)

with open('docs/generate_report_docx.py', 'w', encoding='utf-8') as f:
    f.write(text)

print('Updated both scripts with Figure 4.3 successfully')
