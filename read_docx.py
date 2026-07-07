import docx
import sys
import io

# Set stdout to UTF-8
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

def print_headings(file_path):
    print(f"\n========================================\nHEADINGS FOR: {file_path}\n========================================")
    try:
        doc = docx.Document(file_path)
        for p in doc.paragraphs:
            text = p.text.strip()
            if not text:
                continue
            is_heading = p.style.name.startswith('Heading')
            is_upper = text.isupper() and len(text) < 150
            is_numbered = len(text) < 120 and any(text.startswith(f"{i}.") or text.startswith(f"Chương {i}") or text.startswith(f"CHƯƠNG {i}") for i in range(1, 10))
            if is_heading or is_upper or is_numbered:
                print(f"[{p.style.name}] {text}")
    except Exception as e:
        print("Error:", e)

print_headings(r"c:\STUDENT\Nam 3\Dot_2\TT_CSUDIOT\23161292_Đồng Gia Lượng _BT_QT.docx")

