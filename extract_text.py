import docx
import sys
import io

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

def extract_to_txt(docx_path, txt_path):
    print(f"Extracting {docx_path} to {txt_path}...")
    try:
        doc = docx.Document(docx_path)
        with open(txt_path, 'w', encoding='utf-8') as f:
            for p in doc.paragraphs:
                f.write(p.text + "\n")
            
            for table in doc.tables:
                f.write("\n--- TABLE ---\n")
                for row in table.rows:
                    cells = [cell.text.replace("\n", " ").strip() for cell in row.cells]
                    f.write(" | ".join(cells) + "\n")
        print("Success!")
    except Exception as e:
        print("Error:", e)

extract_to_txt(r"c:\STUDENT\Nam 3\Dot_2\TT_CSUDIOT\prj\prj\BaoCao_Chuong4.docx", "extracted_chuong4.txt")
extract_to_txt(r"c:\STUDENT\Nam 3\Dot_2\TT_CSUDIOT\QT_IOT_TT\BaoCao_SmartSwitch_GiaoDien.docx", "extracted_smartswitch.txt")
extract_to_txt(r"c:\STUDENT\Nam 3\Dot_2\TT_CSUDIOT\Baocaobai1_html.docx", "extracted_baocaobai1.txt")

