import pandas as pd
import docx
import re
import requests
import json
import os
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# ==============================================================================
# 调用 DeepSeek 大语言模型 API
# ==============================================================================
def call_deepseek_llm(prompt):
    """
    Calls the DeepSeek LLM API and returns the generated text.
    """
    api_key = "sk-c832dfb5606a472da69a2eb261291ca7" 
    api_url = "https://api.deepseek.com/chat/completions"

    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {api_key}"
    }

    payload = {
        "model": "deepseek-chat",
        "messages": [
            {"role": "user", "content": prompt}
        ],
        "temperature": 0.7,
        "stream": False
    }

    print("-----------PROMPT SENT TO DEEPSEEK LLM-----------")
    print(prompt)
    print("-------------------------------------------------\n")

    try:
        response = requests.post(api_url, headers=headers, data=json.dumps(payload), timeout=60)
        response.raise_for_status()

        result = response.json()
        generated_text = result['choices'][0]['message']['content']
        return generated_text.strip()
    except requests.exceptions.RequestException as e:
        print(f"An error occurred while calling the DeepSeek API: {e}")
        return f"// Error: API call failed. Content could not be generated for this section. //"
    except (KeyError, IndexError) as e:
        print(f"Error parsing the DeepSeek API response: {e}")
        print(f"Received response: {response.text}")
        return f"// Error: The API response format was incorrect. //"

# ==============================================================================
# 最终优化版本 - 完全匹配模板格式
# ==============================================================================

def load_context_files(docx_path, xlsx_path):
    """Loads the DOCX template report and the prepared XLSX data."""
    try:
        doc = docx.Document(docx_path)
        full_text = [para.text for para in doc.paragraphs]
        context_text = '\n'.join(full_text)
        
        df = pd.read_excel(xlsx_path)
        return context_text, df
    except FileNotFoundError as e:
        print(f"Error: Could not find the file {e.filename}")
        return None, None
    except Exception as e:
        print(f"An error occurred while reading the files: {e}")
        return None, None

def generate_report_from_data(context_text, data_df, output_docx_path):
    """
    Generates a new, styled DOCX report based on the provided data.
    完全匹配模板文档的格式结构：
    - 一级标题：Heading 2样式，宋体，16pt，加粗
    - 二级标题：Normal样式，Times New Roman，12pt，不加粗
    - 内容段落：Normal样式，Times New Roman，12pt，结论部分加粗，数据部分不加粗
    """
    new_doc = docx.Document()
    
    # 设置文档默认样式以匹配模板
    # Normal样式：Times New Roman，12pt
    normal_style = new_doc.styles['Normal']
    normal_style.font.name = 'Times New Roman'
    normal_style.font.size = Pt(12)
    
    # Heading 2样式：宋体，16pt，加粗
    heading2_style = new_doc.styles['Heading 2']
    heading2_style.font.name = '宋体'
    heading2_style.font.size = Pt(16)
    heading2_style.font.bold = True

    # --- OPTIMIZED PROMPT TEMPLATE ---
    prompt_template = """
你是一名专业的城市规划报告撰写专家。
你的任务是：根据我提供的"相关数据"，为"{section_name}"维度生成一段**单段落**的分析报告。

**输出风格要求：**
1.  **直接切入主题**：段落的**第一句话**必须是核心结论或总结性发现。
2.  **数据驱动**：在段落中，你需要解读"相关数据"中的具体数值，并与往年数据（2020年，2021年）进行对比，可以计算增减或百分比变化。
3.  **专业、简洁**：语言风格要专业、精炼，避免冗长的叙述。
4.  **参考范例的"语气"**：下面的"报告范例"展示了我们报告中使用的专业术语和分析语气，请模仿这种**语气**，但**不要**模仿它的段落格式。

---
【报告范例 - {section_name} (仅供参考语气和术语)】
{example_text}

---
【相关数据 - {section_name}】
{relevant_data}

---
请现在为"{section_name}"撰写一段符合上述所有要求的、简洁的单段落分析报告。
"""
    
    primary_counter = 1
    # Group data by the primary dimension ('一级') to structure the report
    for primary_dimension, group in data_df.groupby('一级'):
        print(f"\nProcessing Primary Dimension: {primary_dimension}...")
        
        # 添加一级标题 - 使用Heading 2样式，完全匹配模板格式
        heading = new_doc.add_heading(f'{primary_counter}、{primary_dimension}', level=2)
        # 确保使用样式字体（宋体，16pt，加粗）
        for run in heading.runs:
            run.font.name = '宋体'
            run.font.size = Pt(16)
            run.font.bold = True
        
        primary_counter += 1
        
        unique_sections = sorted(group['二级'].unique())
        secondary_counter = 1

        for section in unique_sections:
            print(f"  Generating analysis for: {section}...")

            # --- Prepare Prompt Components ---
            pattern = re.compile(
                r"^(?:[（(]\d+[)）]\s*)?" + re.escape(section) + r"([\s\S]*?)(?=\n(?:[（(]\d+[)）]\s*)?\w{2,}\n|$)",
                re.MULTILINE
            )
            match = pattern.search(context_text)
            
            if not match:
                print(f"  Warning: Could not find an example text block for '{section}' in the template DOCX. Skipping.")
                continue
            
            example_section_text = match.group(0).strip()
            
            section_data = group[group['二级'] == section]
            if section_data.empty:
                print(f"  Warning: No data found for '{section}'. Skipping.")
                continue

            data_str = section_data[['指标项', '2020年', '2021年', '2024指标']].to_string(index=False)

            final_prompt = prompt_template.format(
                section_name=section,
                example_text=example_section_text,
                relevant_data=data_str
            )
            
            generated_text = call_deepseek_llm(final_prompt)
            
            # --- 添加二级标题 - 匹配模板格式 ---
            # 检查是否是带括号的二级标题格式
            if re.match(r'^（\d+）', section):
                # 已经是正确格式，直接使用
                secondary_title = section
            else:
                # 添加括号格式
                secondary_title = f'（{secondary_counter}）{section}'
            
            # 创建二级标题段落 - 使用Normal样式，Times New Roman，12pt，不加粗
            title_para = new_doc.add_paragraph()
            title_run = title_para.add_run(secondary_title)
            title_run.font.name = 'Times New Roman'
            title_run.font.size = Pt(12)
            title_run.font.bold = False
            
            # --- 添加内容段落 - 匹配模板格式 ---
            content_para = new_doc.add_paragraph()
            
            # 将生成的内容分为两部分：结论部分（加粗）和数据部分（不加粗）
            # 查找第一个句号的位置
            first_period = generated_text.find('。')
            if first_period != -1:
                conclusion_part = generated_text[:first_period + 1]
                data_part = generated_text[first_period + 1:]
                
                # 添加结论部分（加粗，Times New Roman，12pt）
                conclusion_run = content_para.add_run(conclusion_part)
                conclusion_run.font.name = 'Times New Roman'
                conclusion_run.font.size = Pt(12)
                conclusion_run.font.bold = True
                
                # 添加数据部分（不加粗，Times New Roman，12pt）
                if data_part.strip():
                    data_run = content_para.add_run(data_part)
                    data_run.font.name = 'Times New Roman'
                    data_run.font.size = Pt(12)
                    data_run.font.bold = False
            else:
                # 如果没有句号，整个内容都加粗
                content_run = content_para.add_run(generated_text)
                content_run.font.name = 'Times New Roman'
                content_run.font.size = Pt(12)
                content_run.font.bold = True
            
            secondary_counter += 1

    # --- Save the Final Report ---
    try:
        new_doc.save(output_docx_path)
        print(f"\nReport generation complete! Saved to: {output_docx_path}")
    except Exception as e:
        print(f"Error saving the file '{output_docx_path}': {e}")

# --- Main Program Entry ---
if __name__ == "__main__":
    # Define file paths
    CONTEXT_DOCX_PATH = '体检报告.docx'
    PREPARED_DATA_PATH = '体检数据_已准备v2.xlsx' 
    OUTPUT_DOCX_PATH = '生成的报告_最终优化版.docx'

    print("Step 1: Loading template report and prepared data...")
    context_text, data_df = load_context_files(CONTEXT_DOCX_PATH, PREPARED_DATA_PATH)

    if context_text and data_df is not None:
        print("Step 2: Files loaded successfully. Generating new report with template-matched formatting...")
        generate_report_from_data(context_text, data_df, OUTPUT_DOCX_PATH)
    else:
        print("Script terminated due to file loading failure.")
