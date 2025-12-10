import fitz  # PyMuPDF

# Open the Project Guide PDF
pdf_path = 'Project Guide -Microsoft-supported AI Developers Training- Power BI Associate .pdf'
doc = fitz.open(pdf_path)

print(f"Number of pages: {len(doc)}\n")
print("=" * 80)

# Extract text from each page
for page_num in range(len(doc)):
    page = doc[page_num]
    text = page.get_text()
    
    print(f"\n\n--- PAGE {page_num + 1} ---\n")
    print(text)
    print("\n" + "=" * 80)

doc.close()
