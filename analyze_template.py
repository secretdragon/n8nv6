import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import re

def analyze_template_format(docx_path):
    """分析模板文档的格式结构"""
    doc = docx.Document(docx_path)
    
    print("=== 模板文档格式分析 ===")
    print(f"文档标题: {doc.paragraphs[0].text}")
    print(f"标题字体: {doc.paragraphs[0].runs[0].font.name}")
    print(f"标题字号: {doc.paragraphs[0].runs[0].font.size}")
    print(f"标题是否加粗: {doc.paragraphs[0].runs[0].font.bold}")
    print()
    
    for i, para in enumerate(doc.paragraphs[1:], 1):
        if para.text.strip():
            print(f"段落 {i}: {para.text[:50]}...")
            if para.runs:
                run = para.runs[0]
                print(f"  字体: {run.font.name}")
                print(f"  字号: {run.font.size}")
                print(f"  加粗: {run.font.bold}")
                print(f"  对齐: {para.alignment}")
            print()

def extract_template_structure(docx_path):
    """提取模板文档的结构模式"""
    doc = docx.Document(docx_path)
    
    print("=== 模板文档结构模式 ===")
    
    # 分析标题层级
    heading_patterns = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if text:
            # 检测一级标题（数字+、）
            if re.match(r'^\d+、', text):
                heading_patterns.append(('一级标题', text, para.runs[0].font.size if para.runs else None))
            # 检测二级标题（括号+数字）
            elif re.match(r'^（\d+）', text):
                heading_patterns.append(('二级标题', text, para.runs[0].font.size if para.runs else None))
            # 检测其他格式
            elif len(text) < 20 and not text.endswith('。'):
                heading_patterns.append(('可能标题', text, para.runs[0].font.size if para.runs else None))
    
    for pattern_type, text, size in heading_patterns:
        print(f"{pattern_type}: {text} (字号: {size})")
    
    return heading_patterns

if __name__ == "__main__":
    analyze_template_format('体检报告.docx')
    print("\n" + "="*50 + "\n")
    extract_template_structure('体检报告.docx')
