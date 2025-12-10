import fitz  # PyMuPDF
from PIL import Image
import io

# Open the PDF
pdf_path = 'David_Balogun_Sales_Report_Project.pdf'
doc = fitz.open(pdf_path)

print(f"PDF Metadata:")
print(f"Number of pages: {len(doc)}")
print(f"Metadata: {doc.metadata}")
print("\n" + "=" * 80 + "\n")

# Try to get images from each page
for page_num in range(len(doc)):
    page = doc[page_num]
    
    # Get page dimensions
    rect = page.rect
    print(f"Page {page_num + 1}:")
    print(f"  Dimensions: {rect.width} x {rect.height}")
    
    # Get images on the page
    image_list = page.get_images()
    print(f"  Number of images: {len(image_list)}")
    
    # Try to extract any text
    text = page.get_text()
    if text.strip():
        print(f"  Text found: {len(text)} characters")
        print(f"  Text preview: {text[:200]}")
    else:
        print(f"  No extractable text")
    
    print()

doc.close()
