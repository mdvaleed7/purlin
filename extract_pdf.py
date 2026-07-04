import fitz
import sys

doc = fitz.open(r'c:\Users\mdval\Downloads\purlin\V. IS 801-Zee with lips having axial compression and bending.pdf')
with open(r'c:\Users\mdval\Downloads\purlin\staad_reference.txt', 'w', encoding='utf-8') as f:
    for page_num in range(len(doc)):
        page = doc[page_num]
        text = page.get_text()
        f.write(f'=== PAGE {page_num+1} ===\n')
        f.write(text)
        f.write('\n\n')
print(f"Extracted {len(doc)} pages to staad_reference.txt")
