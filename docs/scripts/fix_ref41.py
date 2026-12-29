with open('docs/generate_report_v3.py', 'r', encoding='utf-8') as f:
    text = f.read()

text = text.replace(
    "across the system boundary as shown in Figure 4.1:",
    "across the system boundary as illustrated in Figure 4.1."
)

with open('docs/generate_report_v3.py', 'w', encoding='utf-8') as f:
    f.write(text)

with open('docs/generate_report_docx.py', 'w', encoding='utf-8') as f:
    f.write(text)

print('Updated Figure 4.1 reference text.')
