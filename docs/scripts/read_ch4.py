with open('docs/generate_report_v3.py', 'r', encoding='utf-8') as f:
    text = f.read()

ch4_idx = text.find("add_chapter_title('4', 'Detailed Design')")
ch5_idx = text.find("add_chapter_title('5', 'Relational Schema and Normalization')")
print(text[ch4_idx:ch5_idx])
