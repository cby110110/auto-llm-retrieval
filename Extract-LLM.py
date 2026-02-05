# -*- coding: utf-8 -*-
import os
import base64
import json
import re
import fitz  # PyMuPDF
import pandas as pd
from datetime import datetime
from openai import OpenAI

# ================= 1. 配置信息 =================
# 请替换为您的 Key
SILICON_FLOW_API_KEY = "sk-rrzeqwapijuaymczoiiwmjxgkfzwszgubjjaxsxszdmauymh"
MODEL_NAME = "Qwen/Qwen2.5-VL-72B-Instruct"  # 建议用 72B 效果更好，或者继续用 32B

# ================= 2. 移植过来的权威标准映射表 =================
# 这里的 Key 是我们 Excel 的表头，绝对不能变！
STD_MAPPING_DB = {
    # 0 号基础信息我们单独处理，这里放具体的检验大类
    1: {
        "NAME": "血液分析",
        "FIELDS": [
            "白细胞(WBC)", "红细胞(RBC)", "血红蛋白(HGB)", "红细胞压积(HCT)",
            "平均红细胞体积(MCV)", "平均血红蛋白量(MCH)", "平均血红蛋白浓度(MCHC)",
            "血小板(PLT)", "中性粒细胞百分比(NE%)", "淋巴细胞百分比(LY%)",
            "中性粒细胞(NE#)", "淋巴细胞(LY#)"
            # ... 您可以按需把旧代码里剩下的全补齐 ...
        ]
    },
    2: {
        "NAME": "肝肾功能_电解质",
        "FIELDS": [
            "总胆红素(TBIL)", "肌酐(Cr)", "尿素(Urea)", "谷丙转氨酶(ALT)",
            "谷草转氨酶(AST)", "尿酸(UA)", "钾(K)", "钠(Na)", "氯(Cl)",
            "血清葡萄糖(GLU)"
            # ... 您可以按需补齐 ...
        ]
    },
    3: {
        "NAME": "尿液分析",
        "FIELDS": [
            "pH(pH)", "亚硝酸(NIT)", "葡萄糖(GLU)", "维C(Vc)", "尿比重(SG)",
            "隐血(BLD)", "蛋白质(PRO)", "胆红素(BIL)", "尿胆原(URO)",
            "酮体(KET)", "白细胞酯酶(WBC)", "微白蛋白(MA)"
        ]
    }
}


# ================= 3. 核心功能函数 =================

def generate_dynamic_prompt(category_code):
    """
    🔥 核心创新点：根据类别代码，动态生成“填空题”模板 🔥
    """
    if category_code not in STD_MAPPING_DB:
        print("❌ 错误的类别代码")
        return None

    config = STD_MAPPING_DB[category_code]
    category_name = config["NAME"]
    fields = config["FIELDS"]

    # 构建一个全为 null 的 JSON 模板
    json_template = {
        "基础信息": {
            "姓名": "null",
            "报告日期": "null (格式: YYYY-MM-DD)"
        },
        category_name: {field: "null" for field in fields}
    }

    prompt = f"""
【任务】你是一个医疗数据结构化助手。请从图片中提取【{category_name}】的相关数据。
【严格约束】
1. **必须提取**图片头部的“姓名”和“报告日期”（或采样时间）。
2. 下面我给出了一个 JSON 模板，请你**严格按照模板的 Key** 进行填空。
3. 图片中有的数据填入对应的 Value，没有的保持 null。
4. **严禁修改 Key 的名称**，严禁添加模板中不存在的 Key。
5. 只要 JSON，不要 Markdown。

【JSON 模板】
{json.dumps(json_template, ensure_ascii=False, indent=2)}
"""
    return prompt


def extract_with_llm(file_path, category_code):
    """调用大模型进行提取"""
    prompt = generate_dynamic_prompt(category_code)
    if not prompt: return []

    doc = fitz.open(file_path)
    client = OpenAI(api_key=SILICON_FLOW_API_KEY, base_url="https://api.siliconflow.cn/v1")

    extracted_pages = []

    for page_num, page in enumerate(doc):
        print(f"   正在处理第 {page_num + 1} 页...")
        # 转图片
        pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
        img_data = base64.b64encode(pix.tobytes("png")).decode('utf-8')

        try:
            response = client.chat.completions.create(
                model=MODEL_NAME,
                messages=[
                    {"role": "user", "content": [
                        {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{img_data}"}},
                        {"type": "text", "text": prompt}
                    ]}
                ],
                temperature=0.01,
            )

            content = response.choices[0].message.content
            # 清洗 markdown
            content = re.sub(r'```json|```', '', content).strip()

            data = json.loads(content)

            # 补救日期（如果模型没读出来，尝试读文件名）
            base_info = data.get("基础信息", {})
            if base_info.get("报告日期") in ["null", None]:
                # 假设文件名是 "张威_20231226.pdf"
                date_match = re.search(r'202\d{5}', file_path)
                if date_match:
                    base_info["报告日期"] = date_match.group(0)

            extracted_pages.append(data)

        except Exception as e:
            print(f"⚠️ 解析错误: {e}")

    return extracted_pages


def save_to_excel(all_data, category_code, output_file="科研数据库.xlsx"):
    """
    将提取结果追加到 Excel 中
    """
    if not all_data: return

    # 准备扁平化数据
    rows = []
    category_name = STD_MAPPING_DB[category_code]["NAME"]

    for page_data in all_data:
        base_info = page_data.get("基础信息", {})
        lab_data = page_data.get(category_name, {})

        # 每一个指标生成一行数据（纵表格式，最适合科研筛选）
        for key, value in lab_data.items():
            if value and str(value).lower() not in ["null", "none"]:
                rows.append({
                    "姓名": base_info.get("姓名"),
                    "报告日期": base_info.get("报告日期"),
                    "检查大类": category_name,
                    "指标名称": key,  # 这里就是标准的 "白细胞(WBC)"
                    "结果数值": value,
                    "原始文件": os.path.basename(output_file)
                })

    if not rows:
        print("⚠️ 本次没有提取到有效数据，跳过写入。")
        return

    df_new = pd.DataFrame(rows)

    # 追加模式写入
    if os.path.exists(output_file):
        try:
            df_old = pd.read_excel(output_file)
            df_final = pd.concat([df_old, df_new], ignore_index=True)
        except:
            df_final = df_new
    else:
        df_final = df_new

    df_final.to_excel(output_file, index=False)
    print(f"✅ 数据已自动存入 Excel: {output_file}")


# ================= 4. 主程序入口 =================

if __name__ == "__main__":
    # ================== 批量处理配置 ==================
    # 1. 把您的 PDF 全都丢进这个文件夹
    INPUT_FOLDER = "pdf-store"

    # 2. 结果存到这个 Excel
    OUTPUT_EXCEL = "口腔-实验室检验单数据库.xlsx"

    # 3. 设定这次要跑的类别 (1:血液 / 2:生化 / 3:尿液)
    # 注意：建议分批跑，先把尿液的全跑完，再跑血液的
    CURRENT_CATEGORY = 1
    # ================================================

    if not os.path.exists(INPUT_FOLDER):
        os.makedirs(INPUT_FOLDER)
        print(f"❌ 文件夹 '{INPUT_FOLDER}' 不存在，已为您自动创建。请把 PDF 放进去再运行！")
    else:
        # 获取所有 PDF 文件
        files = [f for f in os.listdir(INPUT_FOLDER) if f.lower().endswith('.pdf')]
        print(f"📂 扫描到 {len(files)} 个文件，准备开始批量提取...")

        success_count = 0

        for idx, filename in enumerate(files):
            file_path = os.path.join(INPUT_FOLDER, filename)
            print(f"\n[{idx + 1}/{len(files)}] 正在处理: {filename} ...")

            try:
                # 1. 大模型提取
                # 注意：这里我们传入文件名作为 fallback 日期
                extracted_data = extract_with_llm(file_path, CURRENT_CATEGORY)

                # 2. 存入 Excel
                if extracted_data:
                    save_to_excel(extracted_data, CURRENT_CATEGORY, output_file=OUTPUT_EXCEL)
                    success_count += 1
                else:
                    print(f"⚠️ {filename} 未提取到有效数据")

            except Exception as e:
                print(f"❌ 处理 {filename} 时崩溃: {e}")
                # 报错不中断，继续跑下一个
                continue

        print("\n" + "=" * 50)
        print(f"🎉 批量任务结束！")
        print(f"✅ 成功入库: {success_count} 个文件")
        print(f"📊 数据已保存至: {os.path.abspath(OUTPUT_EXCEL)}")
        print("=" * 50)