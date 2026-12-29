import docx

doc = docx.Document('Campus_Event_Club_Management_Report.docx')

print('--- AUDIT REPORT FOR INDENTATION & IRREGULAR SPACING ---')
print(f'Total paragraphs in document: {len(doc.paragraphs)}')
print(f'Total tables in document: {len(doc.tables)}')

nl_paras = []
multi_space_paras = []
tab_paras = []

for i, p in enumerate(doc.paragraphs):
    txt = p.text
    if '\n' in txt:
        nl_paras.append((i, p.alignment, repr(txt[:60])))
    if '  ' in txt:
        # Check if it's intentional (e.g. after a bullet or reference number) or within text
        # If there are two spaces not following a bullet or reference
        cleaned = txt.replace('•  ', '').replace('[1]  ', '').replace('[2]  ', '').replace('[3]  ', '')
        if '  ' in cleaned:
            multi_space_paras.append((i, repr(txt[:60])))
    if '\t' in txt:
        tab_paras.append((i, repr(txt[:60])))

print(f'Paragraphs with newline (\\n): {len(nl_paras)}')
for p in nl_paras:
    print('  ', p)

print(f'Paragraphs with unintended double spaces: {len(multi_space_paras)}')
for p in multi_space_paras:
    print('  ', p)

print(f'Paragraphs with raw tabs: {len(tab_paras)}')
for p in tab_paras:
    print('  ', p)

# Check students
full_text = ' '.join(p.text for p in doc.paragraphs)
for t in doc.tables:
    for row in t.rows:
        for cell in row.cells:
            full_text += ' ' + cell.text

students = ['SHEIKH HAMZAH', '1RV24CS261', 'SHIVANSH SINGH', '1RV24CS263', 'SAUSHTHAV GOEL', '1RV24CS257']
for s in students:
    print(f'Verification "{s}": {full_text.count(s)}')

print('Old name "VEEKSHA":', full_text.count('VEEKSHA'))
