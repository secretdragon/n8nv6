import pandas as pd
import docx
import re
import requests
import json
import os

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
# Core Script Logic
# ==============================================================================

def load_context_files(docx_path, xlsx_path):
    """Loads the DOCX template report and the prepared XLSX data."""
    try:
        # Load the Word document template
        doc = docx.Document(docx_path)
        full_text = [para.text for para in doc.paragraphs]
        context_text = '\n'.join(full_text)
        
        # Load the prepared Excel data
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
    Generates a new DOCX report based on the provided data, using the
    context_text as a style guide.
    """
    new_doc = docx.Document()
    new_doc.add_heading('年度体检评估报告（AI生成）', 0)

    # --- This is the core prompt template ---
    # It instructs the model to mimic the style of the example text
    # while analyzing the provided data table.
    prompt_template = """
你是一名专业的城市规划报告撰写专家。
你的任务是：严格模仿我提供的“报告范例”的风格、语气和结构，根据“相关数据”，为“{section_name}”维度生成一段新的分析报告。

---
【报告范例 - {section_name}】
{example_text}

---
【相关数据 - {section_name}】
{relevant_data}

---
请严格按照范例的风格，为“{section_name}”撰写新的报告段落。请在报告中对数据进行解读，例如提及具体数值、与往年（2020年， 2021年）进行对比（如计算增减百分比），并像范例一样得出简要结论。
"""

    # Group data by the primary dimension ('一级') to structure the report
    for primary_dimension, group in data_df.groupby('一级'):
        print(f"\nProcessing Primary Dimension: {primary_dimension}...")
        new_doc.add_heading(f'{primary_dimension}维度', level=1)
        
        unique_sections = group['二级'].unique()

        for section in unique_sections:
            print(f"  Generating analysis for: {section}...")

            # --- Prepare Prompt Components ---

            # 1. Extract the example text for the current section from the template DOCX
            # This regex looks for a line starting with the section name (with an optional "(d)" prefix)
            # and captures everything until the next similar-looking line or the end of the text.
            pattern = re.compile(
                r"^(?:[（(]\d+[)）]\s*)?" + re.escape(section) + r"([\s\S]*?)(?=\n(?:[（(]\d+[)）]\s*)?\w{2,}\n|$)",
                re.MULTILINE
            )
            match = pattern.search(context_text)
            
            if not match:
                print(f"  Warning: Could not find an example text block for '{section}' in the template DOCX. Skipping.")
                continue
            
            example_section_text = match.group(0).strip()
            
            # 2. Get the relevant data for the current section
            section_data = group[group['二级'] == section]
            if section_data.empty:
                print(f"  Warning: No data found for '{section}'. Skipping.")
                continue

            # Format the data into a string for the prompt
            data_str = section_data[['指标项', '2020年', '2021年', '2024指标']].to_string(index=False)

            # 3. Assemble the final prompt
            final_prompt = prompt_template.format(
                section_name=section,
                example_text=example_section_text,
                relevant_data=data_str
            )
            
            # 4. Call the LLM to generate the analysis
            generated_text = call_deepseek_llm(final_prompt)
            
            # 5. Add the generated content to the new document
            new_doc.add_paragraph(generated_text)
            new_doc.add_paragraph()  # Add a blank line for spacing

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
    PREPARED_DATA_PATH = '体检数据_已准备.xlsx' # Input from the first script
    OUTPUT_DOCX_PATH = '生成的报告.docx'

    print("Step 1: Loading template report and prepared data...")
    context_text, data_df = load_context_files(CONTEXT_DOCX_PATH, PREPARED_DATA_PATH)

    if context_text and data_df is not None:
        print("Step 2: Files loaded successfully. Generating new report based on data...")
        generate_report_from_data(context_text, data_df, OUTPUT_DOCX_PATH)
    else:
        print("Script terminated due to file loading failure.")