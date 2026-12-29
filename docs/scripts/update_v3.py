with open('docs/generate_report_v3.py', 'r', encoding='utf-8') as f:
    text = f.read()

# Replace bullet run '•  ' with '• '
text = text.replace('r_b = p.add_run("•  ")', 'r_b = p.add_run("• ")')
# Replace reference run f'{ref_num}  ' with f'{ref_num} '
text = text.replace('r_num = p_ref.add_run(f"{ref_num}  ")', 'r_num = p_ref.add_run(f"{ref_num} ")')

# Cover page guide department split
old_gd3 = '''    p_gd3 = doc.add_paragraph()
    p_gd3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_gd3.paragraph_format.space_before = Pt(0)
    p_gd3.paragraph_format.space_after = Pt(8)
    r_gd3 = p_gd3.add_run('Department of Computer Science & Engineering\\nRV College of Engineering, Bengaluru - 560059')
    apply_run_font(r_gd3, "Times New Roman", 11, bold=False, color=RGBColor(92, 90, 40))'''

new_gd3 = '''    p_gd3a = doc.add_paragraph()
    p_gd3a.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_gd3a.paragraph_format.space_before = Pt(0)
    p_gd3a.paragraph_format.space_after = Pt(2)
    r_gd3a = p_gd3a.add_run('Department of Computer Science & Engineering')
    apply_run_font(r_gd3a, "Times New Roman", 11, bold=False, color=RGBColor(92, 90, 40))

    p_gd3b = doc.add_paragraph()
    p_gd3b.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_gd3b.paragraph_format.space_before = Pt(0)
    p_gd3b.paragraph_format.space_after = Pt(8)
    r_gd3b = p_gd3b.add_run('RV College of Engineering, Bengaluru - 560059')
    apply_run_font(r_gd3b, "Times New Roman", 11, bold=False, color=RGBColor(92, 90, 40))'''

text = text.replace(old_gd3, new_gd3)

# Acknowledgement signature split
old_ack_sig = '''    sig_lines = [
        "SHEIKH HAMZAH (1RV24CS261)",
        "SHIVANSH SINGH (1RV24CS263)",
        "SAUSHTHAV GOEL (1RV24CS257)",
        "Department of Computer Science and Engineering",
        "RV College of Engineering, Bengaluru"
    ]
    for s_idx, sl in enumerate(sig_lines):
        r_sl = p_ack_sig.add_run(sl + ("\\n" if s_idx < len(sig_lines)-1 else ""))
        apply_run_font(r_sl, "Times New Roman", 11, bold=(s_idx < 3))'''

new_ack_sig = '''    sig_lines = [
        "SHEIKH HAMZAH (1RV24CS261)",
        "SHIVANSH SINGH (1RV24CS263)",
        "SAUSHTHAV GOEL (1RV24CS257)",
        "Department of Computer Science and Engineering",
        "RV College of Engineering, Bengaluru"
    ]
    for s_idx, sl in enumerate(sig_lines):
        p_sig = doc.add_paragraph()
        p_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_sig.paragraph_format.space_before = Pt(16 if s_idx == 0 else 0)
        p_sig.paragraph_format.space_after = Pt(2 if s_idx < len(sig_lines)-1 else 6)
        p_sig.paragraph_format.line_spacing = 1.15
        r_sl = p_sig.add_run(sl)
        apply_run_font(r_sl, "Times New Roman", 11, bold=(s_idx < 3))'''

# Also remove p_ack_sig definition right before old_ack_sig if present
old_block = '''    p_ack_sig = doc.add_paragraph()
    p_ack_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_ack_sig.paragraph_format.space_before = Pt(18)
    p_ack_sig.paragraph_format.space_after = Pt(6)
    p_ack_sig.paragraph_format.line_spacing = 1.2
    
''' + old_ack_sig

text = text.replace(old_block, new_ack_sig)

with open('docs/generate_report_v3.py', 'w', encoding='utf-8') as f:
    f.write(text)

print('Update successful')
