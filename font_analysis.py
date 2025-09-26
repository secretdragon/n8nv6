import docx
from docx.shared import Pt
import re

def get_actual_font_info(docx_path):
    """获取文档的实际字体信息"""
    doc = docx.Document(docx_path)
    
    print(f"=== {docx_path} 实际字体信息 ===")
    
    # 检查文档样式
    print("\n文档样式信息:")
    for style in doc.styles:
        if hasattr(style, 'font') and style.font:
            print(f"  {style.name}:")
            print(f"    字体: {style.font.name}")
            print(f"    字号: {style.font.size}")
            print(f"    加粗: {style.font.bold}")
    
    # 检查段落实际格式
    print("\n段落实际格式:")
    for i, para in enumerate(doc.paragraphs[:5]):  # 只检查前5个段落
        if para.text.strip():
            print(f"\n段落 {i+1}: {para.text[:30]}...")
            print(f"  段落样式: {para.style.name}")
            
            if para.runs:
                for j, run in enumerate(para.runs):
                    if run.text.strip():
                        print(f"  Run {j+1}: '{run.text[:15]}...'")
                        print(f"    实际字体: {run.font.name}")
                        print(f"    实际字号: {run.font.size}")
                        print(f"    实际加粗: {run.font.bold}")
                        
                        # 检查是否使用样式字体
                        if run.font.name is None:
                            print(f"    使用样式字体: {para.style.font.name if para.style.font else 'None'}")
                            print(f"    样式字号: {para.style.font.size if para.style.font else 'None'}")

def analyze_template_styles(docx_path):
    """分析模板文档的样式设置"""
    doc = docx.Document(docx_path)
    
    print(f"\n=== {docx_path} 样式分析 ===")
    
    # 分析Normal样式
    normal_style = doc.styles['Normal']
    print(f"Normal样式:")
    print(f"  字体: {normal_style.font.name}")
    print(f"  字号: {normal_style.font.size}")
    print(f"  加粗: {normal_style.font.bold}")
    
    # 分析Heading 2样式
    heading2_style = doc.styles['Heading 2']
    print(f"Heading 2样式:")
    print(f"  字体: {heading2_style.font.name}")
    print(f"  字号: {heading2_style.font.size}")
    print(f"  加粗: {heading2_style.font.bold}")
    
    # 检查段落是否继承样式
    print(f"\n段落样式继承情况:")
    for i, para in enumerate(doc.paragraphs[:3]):
        if para.text.strip():
            print(f"段落 {i+1}: {para.text[:20]}...")
            print(f"  段落样式: {para.style.name}")
            print(f"  段落字体: {para.style.font.name if para.style.font else 'None'}")
            print(f"  段落字号: {para.style.font.size if para.style.font else 'None'}")
            print(f"  段落加粗: {para.style.font.bold if para.style.font else 'None'}")

if __name__ == "__main__":
    get_actual_font_info('体检报告.docx')
    analyze_template_styles('体检报告.docx')
