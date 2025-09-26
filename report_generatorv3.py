import pandas as pd
import docx
import re
import requests
import json
import os
from docx.shared import Pt, RGBColor

# ==============================================================================
# 调用 DeepSeek 大语言模型 API
# (This function is unchanged from your original script)
# ==============================================================================
def call_deepseek_llm(prompt):
    """
    Calls the DeepSeek LLM API and returns the generated text.
    """
    # IMPORTANT: Replace with your actual DeepSeek API key.
    # It is recommended to use environment variables for security.
    # api_key = os.getenv('DEEPSEEK_API_KEY', 'sk-your-key-here')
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
# Core Script Logic (Optimized with Font Styling)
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
    """
    new_doc = docx.Document()
    new_doc.add_heading('年度体检评估报告（AI生成）', 0)

    # --- OPTIMIZED PROMPT TEMPLATE ---
    prompt_template = """
你是一名专业的城市规划报告撰写专家。
你的任务是：根据我提供的“相关数据”，为“{section_name}”维度生成一段**单段落**的分析报告。

**输出风格要求：**
1.  **直接切入主题**：段落的**第一句话**必须是核心结论或总结性发现。
2.  **数据驱动**：在段落中，你需要解读“相关数据”中的具体数值，并与往年数据（2020年，2021年）进行对比，可以计算增减或百分比变化。
3.  **专业、简洁**：语言风格要专业、精炼，避免冗长的叙述。
4.  **参考范例的“语气”**：下面的“报告范例”展示了我们报告中使用的专业术语和分析语气，请模仿这种**语气**，但**不要**模仿它的段落格式。

---
【报告范例 - {section_name} (仅供参考语气和术语)】
{example_text}

---
【相关数据 - {section_name}】
{relevant_data}

---
请现在为“{section_name}”撰写一段符合上述所有要求的、简洁的单段落分析报告。
"""
    
    primary_counter = 1
    # Group data by the primary dimension ('一级') to structure the report
    for primary_dimension, group in data_df.groupby('一级'):
        print(f"\nProcessing Primary Dimension: {primary_dimension}...")
        
        # Add and style the primary heading
        heading = new_doc.add_heading(f'{primary_counter}、{primary_dimension}', level=1)
        run = heading.runs[0]
        font = run.font
        font.name = '方正仿宋_GB2312'
        font.bold = True
        font.size = Pt(16)  # 三号 is 16pt
        font.color.rgb = RGBColor(0, 0, 0)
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
            
            # --- MODIFIED: Add content with specific font styling ---
            p = new_doc.add_paragraph()
            
            # Style the bolded secondary heading
            heading_run = p.add_run(f'({secondary_counter}) {section}')
            heading_font = heading_run.font
            heading_font.name = '仿宋_GB2312'
            heading_font.size = Pt(15)  # 小三 is 15pt
            heading_font.bold = True
            heading_font.color.rgb = RGBColor(0, 0, 0)

            # Style the AI-generated body text
            text_run = p.add_run(f' {generated_text}')
            text_font = text_run.font
            text_font.name = '仿宋_GB2312'
            text_font.size = Pt(15)  # 小三 is 15pt
            text_font.bold = False
            text_font.color.rgb = RGBColor(0, 0, 0)
            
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
    OUTPUT_DOCX_PATH = '生成的报告_最终版.docx' # Changed output filename

    print("Step 1: Loading template report and prepared data...")
    context_text, data_df = load_context_files(CONTEXT_DOCX_PATH, PREPARED_DATA_PATH)

    if context_text and data_df is not None:
        print("Step 2: Files loaded successfully. Generating new report with specified styling...")
        generate_report_from_data(context_text, data_df, OUTPUT_DOCX_PATH)
    else:
        print("Script terminated due to file loading failure.")

