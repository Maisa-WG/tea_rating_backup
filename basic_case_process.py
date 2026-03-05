"""
basic_case_process.py
=====================
批量导入基础判例的处理模块。

功能：
    读取用户上传的 Excel 文件（.xlsx），逐 Sheet 解析茶评数据，
    通过 DeepSeek 将关键词/短语还原为连贯的茶饮描述，
    最终返回符合 app 判例格式的 List[Dict]。

单元格映射（每个 Sheet 对应一条判例）：
    B1                       → 茶品基本信息（与 C4~C9 合并后作为 raw_text）
    C4, C5, C6, C7, C8, C9  → 各因子评语（同时参与 raw_text 合并）
    B2                       → 宗师总评 (master_comment)
    B4 / C4 / D4             → 优雅性  score / comment / suggestion
    B5 / C5 / D5             → 辨识度  score / comment / suggestion
    B6 / C6 / D6             → 协调性  score / comment / suggestion
    B7 / C7 / D7             → 饱和度  score / comment / suggestion
    B8 / C8 / D8             → 持久性  score / comment / suggestion
    B9 / C9 / D9             → 苦涩度  score / comment / suggestion
"""

import os
import time
from typing import List, Dict, Optional
from io import BytesIO

import streamlit as st
from openpyxl import load_workbook
from openai import OpenAI


# ==========================================
# DeepSeek 文本还原
# ==========================================

# raw_text → 连贯茶评描述 的系统提示词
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
    """
    调用 DeepSeek 将关键词/短语还原为连贯描述。
    如果 API 不可用则返回原始文本。
    """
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
    """安全读取单元格，返回字符串"""
    val = ws[coord].value
    if val is None:
        return default
    return str(val).strip()


def _cell_int(ws, coord: str, default: int = 0) -> int:
    """安全读取单元格，返回整数（用于分数）"""
    val = ws[coord].value
    if val is None:
        return default
    try:
        return int(float(val))
    except (ValueError, TypeError):
        return default


# ==========================================
# Sheet 解析
# ==========================================

# 六因子名称与对应行号
_FACTORS = [
    ("优雅性", 4),
    ("辨识度", 5),
    ("协调性", 6),
    ("饱和度", 7),
    ("持久性", 8),
    ("苦涩度", 9),
]


def _parse_sheet(ws, client: Optional[OpenAI]) -> Optional[Dict]:
    """
    解析单个 Sheet，返回一条判例 Dict。
    如果 Sheet 内容为空或无效则返回 None。
    """
    # --- 1. 组装 raw_text ---
    raw_parts = [_cell(ws, "B1")]
    for _, row_num in _FACTORS:
        raw_parts.append(_cell(ws, f"C{row_num}"))
    # 过滤空字符串后用逗号合并
    raw_text = "，".join([p for p in raw_parts if p])

    if not raw_text.strip():
        return None  # 空 Sheet，跳过

    # --- 2. DeepSeek 文本还原 ---
    text = _refine_text(raw_text, client)

    # --- 3. 总评 ---
    master_comment = _cell(ws, "B2")

    # --- 4. 六因子评分 ---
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
        "tags": "批量导入",
        "created_at": time.strftime("%Y-%m-%d"),
    }


# ==========================================
# 公开接口
# ==========================================

def basic_case_process(uploaded_file) -> List[Dict]:
    """
    处理上传的 Excel 文件，返回基础判例列表。

    参数:
        uploaded_file: Streamlit UploadedFile 对象（.xlsx / .xls）

    返回:
        List[Dict] — 每个 Dict 为一条判例，格式与 app 中 basic_cases 一致。
        解析失败时返回空列表。
    """
    try:
        # 读取 Excel
        uploaded_file.seek(0)
        wb = load_workbook(BytesIO(uploaded_file.read()), data_only=True)
    except Exception as e:
        print(f"[ERROR] 无法读取 Excel 文件: {e}")
        st.error(f"文件读取失败: {e}")
        return []

    # 初始化 DeepSeek 客户端
    client = _get_deepseek_client()
    if not client:
        st.warning("⚠️ 未配置 DeepSeek API Key，将使用原始关键词拼接作为判例文本。")

    cases = []
    total_sheets = len(wb.sheetnames)

    for idx, sheet_name in enumerate(wb.sheetnames, 1):
        ws = wb[sheet_name]
        try:
            case = _parse_sheet(ws, client)
            if case:
                cases.append(case)
                print(f"[INFO] Sheet [{idx}/{total_sheets}] '{sheet_name}' → 解析成功")
            else:
                print(f"[WARN] Sheet [{idx}/{total_sheets}] '{sheet_name}' → 内容为空，跳过")
        except Exception as e:
            print(f"[ERROR] Sheet [{idx}/{total_sheets}] '{sheet_name}' → 解析失败: {e}")
            continue

    print(f"[INFO] 基础判例批量导入完成: {len(cases)}/{total_sheets} 条成功")
    return cases
