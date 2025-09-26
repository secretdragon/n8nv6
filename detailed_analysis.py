import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import re

def detailed_format_analysis(docx_path):
    """详细分析模板文档的格式"""
    doc = docx.Document(docx_path)
    
    print("=== 详细格式分析 ===")
    
    # 分析文档样式
    print("文档样式:")
    for style in doc.styles:
        if style.name in ['Normal', 'Heading 1', 'Heading 2', 'Title']:
            print(f"  {style.name}:")
            if style.font:
                print(f"    字体: {style.font.name}")
                print(f"    字号: {style.font.size}")
                print(f"    加粗: {style.font.bold}")
    
    print("\n段落格式分析:")
    for i, para in enumerate(doc.paragraphs[:10]):  # 只分析前10个段落
        if para.text.strip():
            print(f"\n段落 {i+1}: {para.text[:30]}...")
            print(f"  段落样式: {para.style.name}")
            print(f"  对齐方式: {para.alignment}")
            
            if para.runs:
                for j, run in enumerate(para.runs):
                    if run.text.strip():
                        print(f"  Run {j+1}: '{run.text[:20]}...'")
                        print(f"    字体: {run.font.name}")
                        print(f"    字号: {run.font.size}")
                        print(f"    加粗: {run.font.bold}")
                        print(f"    斜体: {run.font.italic}")
                        if run.font.color.rgb:
                            print(f"    颜色: {run.font.color.rgb}")

def extract_formatting_patterns(docx_path):
    """提取格式模式"""
    doc = docx.Document(docx_path)
    
    patterns = {
        'primary_headings': [],  # 一级标题格式
        'secondary_headings': [],  # 二级标题格式
        'content_paragraphs': []  # 内容段落格式
    }
    
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
            
        # 检测一级标题（数字+、）
        if re.match(r'^\d+、', text):
            patterns['primary_headings'].append({
                'text': text,
                'style': para.style.name,
                'alignment': para.alignment,
                'runs': [{'text': run.text, 'font': run.font} for run in para.runs]
            })
        # 检测二级标题（括号+数字）
        elif re.match(r'^（\d+）', text):
            patterns['secondary_headings'].append({
                'text': text,
                'style': para.style.name,
                'alignment': para.alignment,
                'runs': [{'text': run.text, 'font': run.font} for run in para.runs]
            })
        # 检测内容段落（较长的文本）
        elif len(text) > 30 and text.endswith('。'):
            patterns['content_paragraphs'].append({
                'text': text[:50] + '...',
                'style': para.style.name,
                'alignment': para.alignment,
                'runs': [{'text': run.text, 'font': run.font} for run in para.runs]
            })
    
    return patterns

if __name__ == "__main__":
    detailed_format_analysis('体检报告.docx')
    print("\n" + "="*60 + "\n")
    patterns = extract_formatting_patterns('体检报告.docx')
    
    print("=== 格式模式提取 ===")
    print(f"一级标题数量: {len(patterns['primary_headings'])}")
    print(f"二级标题数量: {len(patterns['secondary_headings'])}")
    print(f"内容段落数量: {len(patterns['content_paragraphs'])}")
    
    if patterns['primary_headings']:
        print("\n一级标题示例:")
        for heading in patterns['primary_headings'][:2]:
            print(f"  文本: {heading['text']}")
            print(f"  样式: {heading['style']}")
            print(f"  对齐: {heading['alignment']}")
            if heading['runs']:
                run = heading['runs'][0]
                print(f"  字体: {run['font'].name}")
                print(f"  字号: {run['font'].size}")
                print(f"  加粗: {run['font'].bold}")
    
    if patterns['secondary_headings']:
        print("\n二级标题示例:")
        for heading in patterns['secondary_headings'][:2]:
            print(f"  文本: {heading['text']}")
            print(f"  样式: {heading['style']}")
            print(f"  对齐: {heading['alignment']}")
            if heading['runs']:
                run = heading['runs'][0]
                print(f"  字体: {run['font'].name}")
                print(f"  字号: {run['font'].size}")
                print(f"  加粗: {run['font'].bold}")
    
    if patterns['content_paragraphs']:
        print("\n内容段落示例:")
        for para in patterns['content_paragraphs'][:2]:
            print(f"  文本: {para['text']}")
            print(f"  样式: {para['style']}")
            print(f"  对齐: {para['alignment']}")
            if para['runs']:
                run = para['runs'][0]
                print(f"  字体: {run['font'].name}")
                print(f"  字号: {run['font'].size}")
                print(f"  加粗: {run['font'].bold}")
