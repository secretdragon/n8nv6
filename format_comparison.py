import docx
from docx.shared import Pt
import re

def compare_document_formats(template_path, generated_path):
    """比较模板文档和生成文档的格式"""
    print("=== 文档格式对比分析 ===")
    
    # 读取模板文档
    template_doc = docx.Document(template_path)
    generated_doc = docx.Document(generated_path)
    
    print(f"模板文档段落数: {len(template_doc.paragraphs)}")
    print(f"生成文档段落数: {len(generated_doc.paragraphs)}")
    
    # 分析模板文档格式
    print("\n=== 模板文档格式 ===")
    template_patterns = analyze_document_format(template_doc, "模板")
    
    # 分析生成文档格式
    print("\n=== 生成文档格式 ===")
    generated_patterns = analyze_document_format(generated_doc, "生成")
    
    # 对比分析
    print("\n=== 格式对比结果 ===")
    compare_patterns(template_patterns, generated_patterns)

def analyze_document_format(doc, doc_type):
    """分析文档格式"""
    patterns = {
        'primary_headings': [],
        'secondary_headings': [],
        'content_paragraphs': []
    }
    
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text:
            continue
            
        para_info = {
            'index': i,
            'text': text[:50] + '...' if len(text) > 50 else text,
            'style': para.style.name,
            'alignment': para.alignment,
            'runs': []
        }
        
        # 分析runs
        for run in para.runs:
            if run.text.strip():
                run_info = {
                    'text': run.text[:20] + '...' if len(run.text) > 20 else run.text,
                    'font_name': run.font.name,
                    'font_size': run.font.size,
                    'bold': run.font.bold
                }
                para_info['runs'].append(run_info)
        
        # 分类段落
        if re.match(r'^\d+、', text):
            patterns['primary_headings'].append(para_info)
        elif re.match(r'^（\d+）', text):
            patterns['secondary_headings'].append(para_info)
        elif len(text) > 30 and text.endswith('。'):
            patterns['content_paragraphs'].append(para_info)
    
    # 打印分析结果
    print(f"\n{doc_type}文档分析:")
    print(f"  一级标题数量: {len(patterns['primary_headings'])}")
    print(f"  二级标题数量: {len(patterns['secondary_headings'])}")
    print(f"  内容段落数量: {len(patterns['content_paragraphs'])}")
    
    # 显示示例
    if patterns['primary_headings']:
        print(f"\n{doc_type}文档一级标题示例:")
        for heading in patterns['primary_headings'][:2]:
            print(f"    {heading['text']}")
            print(f"    样式: {heading['style']}")
            if heading['runs']:
                run = heading['runs'][0]
                print(f"    字体: {run['font_name']}, 字号: {run['font_size']}, 加粗: {run['bold']}")
    
    if patterns['secondary_headings']:
        print(f"\n{doc_type}文档二级标题示例:")
        for heading in patterns['secondary_headings'][:2]:
            print(f"    {heading['text']}")
            print(f"    样式: {heading['style']}")
            if heading['runs']:
                run = heading['runs'][0]
                print(f"    字体: {run['font_name']}, 字号: {run['font_size']}, 加粗: {run['bold']}")
    
    if patterns['content_paragraphs']:
        print(f"\n{doc_type}文档内容段落示例:")
        for para in patterns['content_paragraphs'][:2]:
            print(f"    {para['text']}")
            print(f"    样式: {para['style']}")
            if para['runs']:
                run = para['runs'][0]
                print(f"    字体: {run['font_name']}, 字号: {run['font_size']}, 加粗: {run['bold']}")
    
    return patterns

def compare_patterns(template_patterns, generated_patterns):
    """对比格式模式"""
    print("格式一致性检查:")
    
    # 检查一级标题格式
    if template_patterns['primary_headings'] and generated_patterns['primary_headings']:
        template_heading = template_patterns['primary_headings'][0]
        generated_heading = generated_patterns['primary_headings'][0]
        
        print(f"\n一级标题格式对比:")
        print(f"  模板: 样式={template_heading['style']}, 字体={template_heading['runs'][0]['font_name'] if template_heading['runs'] else 'None'}")
        print(f"  生成: 样式={generated_heading['style']}, 字体={generated_heading['runs'][0]['font_name'] if generated_heading['runs'] else 'None'}")
        
        # 检查格式是否一致
        template_font = template_heading['runs'][0]['font_name'] if template_heading['runs'] else None
        generated_font = generated_heading['runs'][0]['font_name'] if generated_heading['runs'] else None
        
        if template_font == generated_font:
            print("  ✓ 一级标题字体格式一致")
        else:
            print("  ✗ 一级标题字体格式不一致")
    
    # 检查二级标题格式
    if template_patterns['secondary_headings'] and generated_patterns['secondary_headings']:
        template_heading = template_patterns['secondary_headings'][0]
        generated_heading = generated_patterns['secondary_headings'][0]
        
        print(f"\n二级标题格式对比:")
        print(f"  模板: 样式={template_heading['style']}, 字体={template_heading['runs'][0]['font_name'] if template_heading['runs'] else 'None'}")
        print(f"  生成: 样式={generated_heading['style']}, 字体={generated_heading['runs'][0]['font_name'] if generated_heading['runs'] else 'None'}")
        
        template_font = template_heading['runs'][0]['font_name'] if template_heading['runs'] else None
        generated_font = generated_heading['runs'][0]['font_name'] if generated_heading['runs'] else None
        
        if template_font == generated_font:
            print("  ✓ 二级标题字体格式一致")
        else:
            print("  ✗ 二级标题字体格式不一致")
    
    # 检查内容段落格式
    if template_patterns['content_paragraphs'] and generated_patterns['content_paragraphs']:
        template_para = template_patterns['content_paragraphs'][0]
        generated_para = generated_patterns['content_paragraphs'][0]
        
        print(f"\n内容段落格式对比:")
        print(f"  模板: 样式={template_para['style']}, 字体={template_para['runs'][0]['font_name'] if template_para['runs'] else 'None'}")
        print(f"  生成: 样式={generated_para['style']}, 字体={generated_para['runs'][0]['font_name'] if generated_para['runs'] else 'None'}")
        
        template_font = template_para['runs'][0]['font_name'] if template_para['runs'] else None
        generated_font = generated_para['runs'][0]['font_name'] if generated_para['runs'] else None
        
        if template_font == generated_font:
            print("  ✓ 内容段落字体格式一致")
        else:
            print("  ✗ 内容段落字体格式不一致")

if __name__ == "__main__":
    compare_document_formats('体检报告.docx', '生成的报告_格式优化版.docx')
