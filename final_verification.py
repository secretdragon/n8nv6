import docx
from docx.shared import Pt
import re

def final_format_verification(template_path, generated_path):
    """最终格式验证"""
    print("=== 最终格式验证 ===")
    
    # 读取文档
    template_doc = docx.Document(template_path)
    generated_doc = docx.Document(generated_path)
    
    print(f"模板文档段落数: {len(template_doc.paragraphs)}")
    print(f"生成文档段落数: {len(generated_doc.paragraphs)}")
    
    # 检查样式设置
    print("\n=== 样式设置对比 ===")
    
    # 模板文档样式
    template_normal = template_doc.styles['Normal']
    template_heading2 = template_doc.styles['Heading 2']
    
    print("模板文档样式:")
    print(f"  Normal: 字体={template_normal.font.name}, 字号={template_normal.font.size}")
    print(f"  Heading 2: 字体={template_heading2.font.name}, 字号={template_heading2.font.size}, 加粗={template_heading2.font.bold}")
    
    # 生成文档样式
    generated_normal = generated_doc.styles['Normal']
    generated_heading2 = generated_doc.styles['Heading 2']
    
    print("\n生成文档样式:")
    print(f"  Normal: 字体={generated_normal.font.name}, 字号={generated_normal.font.size}")
    print(f"  Heading 2: 字体={generated_heading2.font.name}, 字号={generated_heading2.font.size}, 加粗={generated_heading2.font.bold}")
    
    # 检查段落格式
    print("\n=== 段落格式检查 ===")
    
    # 检查一级标题
    template_primary = None
    generated_primary = None
    
    for para in template_doc.paragraphs:
        if re.match(r'^\d+、', para.text.strip()):
            template_primary = para
            break
    
    for para in generated_doc.paragraphs:
        if re.match(r'^\d+、', para.text.strip()):
            generated_primary = para
            break
    
    if template_primary and generated_primary:
        print("一级标题格式对比:")
        print(f"  模板: 样式={template_primary.style.name}")
        print(f"  生成: 样式={generated_primary.style.name}")
        
        if template_primary.style.name == generated_primary.style.name:
            print("  ✓ 一级标题样式一致")
        else:
            print("  ✗ 一级标题样式不一致")
    
    # 检查二级标题
    template_secondary = None
    generated_secondary = None
    
    for para in template_doc.paragraphs:
        if re.match(r'^（\d+）', para.text.strip()):
            template_secondary = para
            break
    
    for para in generated_doc.paragraphs:
        if re.match(r'^（\d+）', para.text.strip()):
            generated_secondary = para
            break
    
    if template_secondary and generated_secondary:
        print("\n二级标题格式对比:")
        print(f"  模板: 样式={template_secondary.style.name}")
        print(f"  生成: 样式={generated_secondary.style.name}")
        
        if template_secondary.style.name == generated_secondary.style.name:
            print("  ✓ 二级标题样式一致")
        else:
            print("  ✗ 二级标题样式不一致")
    
    # 检查内容段落
    template_content = None
    generated_content = None
    
    for para in template_doc.paragraphs:
        if len(para.text.strip()) > 30 and para.text.strip().endswith('。'):
            template_content = para
            break
    
    for para in generated_doc.paragraphs:
        if len(para.text.strip()) > 30 and para.text.strip().endswith('。'):
            generated_content = para
            break
    
    if template_content and generated_content:
        print("\n内容段落格式对比:")
        print(f"  模板: 样式={template_content.style.name}")
        print(f"  生成: 样式={generated_content.style.name}")
        
        if template_content.style.name == generated_content.style.name:
            print("  ✓ 内容段落样式一致")
        else:
            print("  ✗ 内容段落样式不一致")
    
    # 总结
    print("\n=== 格式匹配总结 ===")
    if (template_normal.font.name == generated_normal.font.name and 
        template_normal.font.size == generated_normal.font.size and
        template_heading2.font.name == generated_heading2.font.name and
        template_heading2.font.size == generated_heading2.font.size and
        template_heading2.font.bold == generated_heading2.font.bold):
        print("✓ 文档格式完全匹配模板！")
    else:
        print("✗ 文档格式与模板存在差异")

if __name__ == "__main__":
    final_format_verification('体检报告.docx', '生成的报告_完全匹配版.docx')
