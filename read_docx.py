import sys
from docx import Document

def read_docx_with_tables(file_path):
    doc = Document(file_path)
    fullText = []
    
    # Iterate through elements (simplistic approach: just paragraphs then tables, 
    # but to preserve order we should iterate document.iter_inner_content() if possible,
    # but python-docx doesn't easily support interleaved paragraphs and tables.
    # Let's just print paragraphs, and if we hit a table place, we might not know exactly where it is.
    # Actually, we can check doc.elements but there's a workaround: iterate body children.)
    
    for block in doc.element.body:
        if block.tag.endswith('p'):
            para = [p for p in doc.paragraphs if p._element == block]
            if para:
                fullText.append(para[0].text)
        elif block.tag.endswith('tbl'):
            table = [t for t in doc.tables if t._element == block]
            if table:
                t = table[0]
                fullText.append("--- TABLE START ---")
                for row in t.rows:
                    row_data = [cell.text.replace('\n', ' ') for cell in row.cells]
                    fullText.append(" | ".join(row_data))
                fullText.append("--- TABLE END ---")
                
    return '\n'.join(fullText)

if __name__ == '__main__':
    text = read_docx_with_tables(sys.argv[1])
    with open('docx_content_with_tables.txt', 'w', encoding='utf-8') as f:
        f.write(text)
    print("Extracted to docx_content_with_tables.txt")
