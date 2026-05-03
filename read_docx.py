import zipfile
import xml.etree.ElementTree as ET
import sys

def read_docx(file_path):
    with zipfile.ZipFile(file_path, 'r') as z:
        xml_content = z.read('word/document.xml')
        
    tree = ET.fromstring(xml_content)
    namespace = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    text = []
    for paragraph in tree.findall('.//w:p', namespace):
        para_text = ''
        for run in paragraph.findall('.//w:r', namespace):
            for t in run.findall('.//w:t', namespace):
                if t.text:
                    para_text += t.text
        if para_text:
            text.append(para_text)
    return '\n'.join(text)

if __name__ == '__main__':
    content = read_docx('Requirements and usecase description.docx')
    with open('docx_content.txt', 'w', encoding='utf-8') as f:
        f.write(content)
    print("Extracted content saved to docx_content.txt")
