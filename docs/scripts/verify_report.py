import docx
import re

doc = docx.Document('Campus_Event_Club_Management_Report.docx')

print('Total paragraphs:', len(doc.paragraphs))
print('Total tables:', len(doc.tables))

full_text = []
for p in doc.paragraphs:
    full_text.append(p.text)
for t in doc.tables:
    for row in t.rows:
        for cell in row.cells:
            full_text.append(cell.text)
full_str = ' '.join(full_text)

words = len(full_str.split())
print(f'Total word count: {words}')
print(f'Estimated pages (including 10 figures & 14 tables): ~{words/350 + 10*0.4 + 14*0.3 + 6:.1f} pages')

# Student verification
students = ['SHEIKH HAMZAH', '1RV24CS261', 'SHIVANSH SINGH', '1RV24CS263', 'SAUSHTHAV GOEL', '1RV24CS257']
for s in students:
    count = full_str.count(s)
    print(f'Count of "{s}": {count}')

# Check for old name
print('Occurrences of VEEKSHA:', full_str.count('VEEKSHA'))

# Verify preambles in all 8 chapters
preambles = re.findall(r'Preamble:.*', full_str)
print(f'Total Preambles found: {len(preambles)}')
for idx, pr in enumerate(preambles, 1):
    print(f'  Preamble {idx}: {pr[:70]}...')

# Verify figures captioned and referenced
figs = ['3.1', '4.1', '4.2', '5.1', '8.1', '8.2', '8.3', '8.4', '8.5', '8.6']
for fig in figs:
    cap_found = any(f'Figure {fig}:' in p.text for p in doc.paragraphs)
    ref_found = any(f'Figure {fig}' in p.text for p in doc.paragraphs if f'Figure {fig}:' not in p.text)
    print(f'Figure {fig} -> Caption: {cap_found}, Referenced in text: {ref_found}')
