"""
finetune_data_process.py
=========================
微调数据处理模块。

功能：
    读取用户上传的 Excel 文件（.xlsx），逐 Sheet 解析茶评数据，
    通过 DeepSeek 将关键词/短语还原为连贯描述，
    然后将每条数据组装为 ShareGPT 格式的微调训练样本。

输出格式（每条数据）：
    {
      "messages": [
        {"role": "system", "content": "<系统提示词>"},
        {"role": "user",   "content": "<用户提示词（含茶评文本）>"},
        {"role": "assistant", "content": "<JSON格式的评分结果>"}
      ]
    }

单元格映射与 basic_case_process / supplementary_case_process 完全一致。
"""

import os
import json
import time
from typing import List, Dict, Optional
from io import BytesIO

import streamlit as st
from openpyxl import load_workbook
from openai import OpenAI


# ==========================================
# DeepSeek 文本还原
# ==========================================

_REFINE_SYSTEM_PROMPT = (
    "任务：把用户给出的【可能是茶评的关键词或关键语句】倒推为【更完整连贯的原茶饮描述】。"
    "要求："
    "1) 输出仅一段连贯的语句，不要分点，不要标题。"
    "2) 保留所有原始信息，不要编造其他任何信息。"
    "3) 语言自然、连贯、完整。"
    "4) 不要出现'根据/倒推/茶评'等提示语。"
)


def _get_deepseek_client() -> Optional[OpenAI]:
    """获取 DeepSeek 客户端"""
    api_key = os.getenv("DEEPSEEK_API_KEY") or st.secrets.get("DEEPSEEK_API_KEY", "")
    if not api_key:
        return None
    return OpenAI(api_key=api_key, base_url="https://api.deepseek.com")


def _refine_text(raw_text: str, client: Optional[OpenAI]) -> str:
    """调用 DeepSeek 将关键词/短语还原为连贯描述。API 不可用时返回原文。"""
    if not client or not raw_text.strip():
        return raw_text.strip()
    try:
        resp = client.chat.completions.create(
            model="deepseek-chat",
            temperature=0,
            messages=[
                {"role": "system", "content": _REFINE_SYSTEM_PROMPT},
                {"role": "user", "content": raw_text}
            ]
        )
        result = resp.choices[0].message.content.strip()
        return result if result else raw_text.strip()
    except Exception as e:
        print(f"[WARN] DeepSeek 文本还原失败，使用原始文本: {e}")
        return raw_text.strip()


# ==========================================
# 单元格安全读取
# ==========================================

def _cell(ws, coord: str, default="") -> str:
    val = ws[coord].value
    if val is None:
        return default
    return str(val).strip()


def _cell_int(ws, coord: str, default: int = 0) -> int:
    val = ws[coord].value
    if val is None:
        return default
    try:
        return int(float(val))
    except (ValueError, TypeError):
        return default


# ==========================================
# Sheet 解析（提取原始数据）
# ==========================================

_FACTORS = [
    ("优雅性", 4),
    ("辨识度", 5),
    ("协调性", 6),
    ("饱和度", 7),
    ("持久性", 8),
    ("苦涩度", 9),
]


def _parse_sheet_raw(ws, client: Optional[OpenAI]) -> Optional[Dict]:
    """
    解析单个 Sheet，返回包含 text / master_comment / scores 的原始数据 Dict。
    内容为空时返回 None。
    """
    # 1. 组装 raw_text（B1 + C4~C9）
    raw_parts = [_cell(ws, "B1")]
    for _, row_num in _FACTORS:
        raw_parts.append(_cell(ws, f"C{row_num}"))
    raw_text = "，".join([p for p in raw_parts if p])

    if not raw_text.strip():
        return None

    # 2. DeepSeek 文本还原
    text = _refine_text(raw_text, client)

    # 3. 总评
    master_comment = _cell(ws, "B2")

    # 4. 六因子评分
    scores = {}
    for factor_name, row_num in _FACTORS:
        scores[factor_name] = {
            "score": _cell_int(ws, f"B{row_num}"),
            "comment": _cell(ws, f"C{row_num}"),
            "suggestion": _cell(ws, f"D{row_num}"),
        }

    return {
        "text": text,
        "master_comment": master_comment,
        "scores": scores,
    }


# ==========================================
# ShareGPT 格式组装
# ==========================================

def _build_sharegpt_entry(case_data: Dict, sys_prompt: str, user_tpl: str) -> Dict:
    """
    将一条判例数据组装为 ShareGPT 微调格式。

    参数:
        case_data : 包含 text / master_comment / scores 的 Dict
        sys_prompt: 系统提示词
        user_tpl  : 用户提示词模板（含占位符）

    返回:
        {"messages": [{"role": "system", ...}, {"role": "user", ...}, {"role": "assistant", ...}]}
    """
    text = case_data["text"]

    # 用户提示词：填入待评分文本，RAG / 判例占位符留空
    user_content = (user_tpl
                    .replace("{product_desc}", text)
                    .replace("{context_text}", "")
                    .replace("{basic_case_text}", "")
                    .replace("{case_text}", ""))

    # 助手回复：JSON 格式的评分结果
    assistant_content = json.dumps(
        {
            "master_comment": case_data["master_comment"],
            "scores": case_data["scores"]
        },
        ensure_ascii=False
    )

    return {
        "messages": [
            {"role": "system", "content": sys_prompt},
            {"role": "user", "content": user_content},
            {"role": "assistant", "content": assistant_content}
        ]
    }


# ==========================================
# 公开接口
# ==========================================

def finetune_data_process(uploaded_file) -> List[Dict]:
    """
    处理上传的 Excel 文件，返回 ShareGPT 格式的微调数据列表。

    每条数据可直接以 JSON 行写入 .jsonl 微调文件。

    参数:
        uploaded_file: Streamlit UploadedFile 对象（.xlsx / .xls）

    返回:
        List[Dict] — 每个 Dict 为一条 ShareGPT 训练样本。
        解析失败时返回空列表。
    """
    # --- 读取 Excel ---
    try:
        uploaded_file.seek(0)
        wb = load_workbook(BytesIO(uploaded_file.read()), data_only=True)
    except Exception as e:
        print(f"[ERROR] 无法读取 Excel 文件: {e}")
        st.error(f"文件读取失败: {e}")
        return []

    # --- 获取 Prompt 配置 ---
    prompt_cfg = st.session_state.get("prompt_config", {})
    sys_prompt = prompt_cfg.get("system_template", "")
    user_tpl = prompt_cfg.get("user_template", "")

    if not sys_prompt:
        st.warning("⚠️ 系统提示词为空，微调数据中 system 字段将为空字符串。")
    if not user_tpl:
        st.warning("⚠️ 用户提示词模板为空，微调数据中 user 字段将仅包含茶评文本。")

    # --- 初始化 DeepSeek ---
    client = _get_deepseek_client()
    if not client:
        st.warning("⚠️ 未配置 DeepSeek API Key，将使用原始关键词拼接作为训练文本。")

    # --- 逐 Sheet 解析并组装 ---
    entries = []
    total_sheets = len(wb.sheetnames)

    for idx, sheet_name in enumerate(wb.sheetnames, 1):
        ws = wb[sheet_name]
        try:
            case_data = _parse_sheet_raw(ws, client)
            if case_data:
                entry = _build_sharegpt_entry(case_data, sys_prompt, user_tpl)
                entries.append(entry)
                print(f"[INFO] Sheet [{idx}/{total_sheets}] '{sheet_name}' → 微调样本生成成功")
            else:
                print(f"[WARN] Sheet [{idx}/{total_sheets}] '{sheet_name}' → 内容为空，跳过")
        except Exception as e:
            print(f"[ERROR] Sheet [{idx}/{total_sheets}] '{sheet_name}' → 处理失败: {e}")
            continue

    print(f"[INFO] 微调数据处理完成: {len(entries)}/{total_sheets} 条成功")
    return entries
