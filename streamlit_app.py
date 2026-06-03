
# 附件8："阅读之星"课堂小组评选_评分器_AI版.py
# -------------------------------------------------------------
# 阅读之星 · 课堂小组评选评分器（集成多模型AI同学）
# - 直接在 VS Code 里运行；若未通过 streamlit run 启动，会自动重启为 streamlit run
# - 指标自由选 / 逐项是否归一（Min–Max）
# - 榜单展示 + CSV/Excel 下载 + Plotly 水平条形图
# - 🤖 AI同学：支持 DeepSeek、豆包、智谱（已移除旧模型）
# - 🎓 AI同学：让AI扮演学生生成评选方案
# - 📋 方案生成：一键生成JSON方案，并自动校验公式字母
# 依赖：pip install streamlit pandas numpy openpyxl plotly openai xlrd
# -------------------------------------------------------------

import os, sys
import re
import json
import time
import html
from typing import List, Dict, Any, Optional, Tuple

# --- 自启动：若不是 streamlit run 环境，则自动以 streamlit 方式重启自己 ---
if not any("streamlit" in (arg or "") for arg in sys.argv) and os.environ.get("STREAMLIT_AUTO_STARTED") != "1":
    script_path = os.path.abspath(__file__)
    env = os.environ.copy()
    env["STREAMLIT_AUTO_STARTED"] = "1"
    import subprocess
    subprocess.run([sys.executable, "-m", "streamlit", "run", script_path], env=env)
    sys.exit()

import numpy as np
import pandas as pd
import streamlit as st
from io import BytesIO
import plotly.graph_objects as go

st.set_page_config(page_title="阅读之星 · 课堂小组评选评分器", layout="wide")

# ====== 数据字典映射 ======
# 基于附件3："阅读之星"评选调查问卷_数据字典.xlsx
DATA_DICTIONARY = {
    "ID": {"name": "学生编号", "type": "整数", "range": "1–100", "description": "学生的唯一标识编号", "required": True},
    "Name": {"name": "学生姓名", "type": "文本", "range": "≤50字", "description": "学生的真实姓名", "required": True},
    "Gender": {"name": "性别", "type": "枚举", "range": "男 / 女", "description": "学生的性别", "required": True},
    "Age": {"name": "年龄", "type": "整数", "range": "10–16", "description": "学生的实际年龄", "required": True},
    "BooksRead": {"name": "阅读书籍数量", "type": "整数", "range": "0–200", "description": "学生在评选期间阅读的书籍总数量（数量）", "required": True},
    "ReadingTime": {"name": "阅读时长", "type": "整数", "range": "0–1000", "description": "学生的总阅读时长，单位为小时（数量）", "required": True},
    "Category_choices": {"name": "阅读类别选择", "type": "枚举", "range": "文学, 科普, 历史, 哲学, 社科, 传记, 语言学习, 艺术, 其他", "description": "学生具体选择的阅读类别（广度/均衡）", "required": True},
    "MultiLang": {"name": "涵盖不同语言版本", "type": "枚举", "range": "是 / 否", "description": "是否涵盖不同语言版本（广度/均衡）", "required": True},
    "Notes": {"name": "撰写读书笔记", "type": "枚举", "range": "是 / 否", "description": "是否有读书笔记或思维导图（深度/均衡）", "required": True},
    "ReportsScore": {"name": "读书报告/心得体会评分", "type": "整数", "range": "0–10", "description": "读书报告/心得评分（深度/均衡）", "required": True},
    "Sharing": {"name": "参与分享", "type": "枚举", "range": "是 / 否", "description": "是否参与过读书分享（深度/均衡）", "required": True},
    "Questions": {"name": "提出问题", "type": "枚举", "range": "是 / 否", "description": "是否能结合阅读提出问题（深度/均衡）", "required": True},
    "Weight_Quantity": {"name": "数量权重", "type": "整数", "range": "0–100", "description": "权重：数量", "required": True},
    "Weight_Breadth": {"name": "广度权重", "type": "整数", "range": "0–100", "description": "权重：广度", "required": True},
    "Weight_Depth": {"name": "深度权重", "type": "整数", "range": "0–100", "description": "权重：深度", "required": True},
    "Self_Strength": {"name": "个人优势", "type": "文本", "range": "≤2000字", "description": "自我优势描述", "required": True},
    "Self_Weakness": {"name": "改进方向", "type": "文本", "range": "≤2000字", "description": "自我改进方向", "required": True},
    "NewIndicators": {"name": "指标设想", "type": "文本", "range": "≤2000字", "description": "新指标设想", "required": True},
    "WantModeling": {"name": "建模思维", "type": "枚举", "range": "是 / 否", "description": "是否愿意尝试建模思维", "required": True},
    "ModelIdea": {"name": "建模思路", "type": "文本", "range": "≤3000字", "description": "建模思路（若选是）", "required": False}
}

def get_indicator_description(indicator_name: str) -> str:
    """获取指标的详细说明"""
    if indicator_name in DATA_DICTIONARY:
        info = DATA_DICTIONARY[indicator_name]
        return f"{info['name']}（{info['description']}，数据类型：{info['type']}，取值范围：{info['range']}）"
    return indicator_name

def format_data_dictionary_for_ai() -> str:
    """为AI格式化数据字典信息"""
    formatted = "【数据字典说明】\n"
    formatted += "以下是各个指标的详细含义，请在评分时参考：\n\n"
    
    for field, info in DATA_DICTIONARY.items():
        formatted += f"• {field} ({info['name']})：{info['description']}\n"
        formatted += f"  - 数据类型：{info['type']}\n"
        formatted += f"  - 取值范围：{info['range']}\n"
        formatted += f"  - 是否必填：{'是' if info['required'] else '否'}\n\n"
    
    return formatted

# ====== 多模型配置 ======
# 注意：API Key 不写在代码里。部署到 Streamlit Cloud 时，请放在 App 的 Secrets 中。
# 推荐只配置一个通用 Key：ARK_API_KEY = "你的火山引擎ARK API Key"
# 如需给不同模型使用不同 Key，也可以分别配置：DEEPSEEK_API_KEY / DOUBAO_API_KEY / ZHIPU_API_KEY。
MODEL_CONFIGS = {
    "DeepSeek": {
        "api_base": "https://ark.cn-beijing.volces.com/api/v3",
        "model_id": "ep-20260604052500-vhmdg",
        "secret_keys": ["DEEPSEEK_API_KEY", "ARK_API_KEY"],
        "type": "openai_compatible"
    },
    "豆包": {
        "api_base": "https://ark.cn-beijing.volces.com/api/v3",
        "model_id": "ep-20260603184540-xpsh5",
        "secret_keys": ["DOUBAO_API_KEY", "ARK_API_KEY"],
        "type": "openai_compatible"
    },
    "智谱": {
        "api_base": "https://ark.cn-beijing.volces.com/api/v3",
        "model_id": "ep-20260603184742-pdwmt",
        "secret_keys": ["ZHIPU_API_KEY", "ARK_API_KEY"],
        "type": "openai_compatible"
    }
}

# OpenAI SDK
try:
    from openai import OpenAI
    _HAS_OPENAI = True
except Exception:
    _HAS_OPENAI = False

# --------------------- Custom CSS ---------------------
st.markdown("""
<style>
h1, .stTitle {
  color: #2563eb;
  font-weight: 700;
  text-shadow: 2px 2px 4px rgba(37, 99, 235, 0.2);
  font-size: 3rem;
  margin-bottom: 0.6rem;
}
h1:hover, .stTitle:hover { color: #1d4ed8; transition: all 0.2s ease; }
h2, h3 { color: #1f2937; }
.block {
  padding: 1rem 1.2rem;
  border: 1px solid #e5e7eb;
  border-radius: 12px;
  background: #ffffffaa;
}
.badge {
  display:inline-block; padding: 0.3rem 0.7rem; border-radius: 999px;
  background:#eef2ff; color:#4338ca; font-size:1rem; margin-left:0.6rem;
}
[data-testid="stDataFrame"] div[role="grid"] { border-radius: 10px; }
section[data-testid="stSidebar"] h2 { color:#2563eb !important; }
.ai-student-card {
  border: 2px solid #10b981;
  border-radius: 12px;
  padding: 1rem;
  margin: 0.5rem 0;
  background: linear-gradient(135deg, #ecfdf5 0%, #f0fdf4 100%);
}
.scheme-card {
  border: 2px solid #3b82f6;
  border-radius: 12px;
  padding: 1rem;
  margin: 0.5rem 0;
  background: linear-gradient(135deg, #eff6ff 0%, #f0f9ff 100%);
}
</style>
""", unsafe_allow_html=True)

st.title("📚 阅读之星 · 课堂小组评选评分器")
st.caption("自由选指标 → 设定系数 → 逐项是否标准化（值/最大值） → 一键算分与排名 → 🎓AI同学生成方案")

# ------------------------- Helper functions -------------------------
YN_MAP = {"是":1,"否":0,"Yes":1,"No":0,"YES":1,"NO":0,"Y":1,"N":0,1:1,0:0,True:1,False:0}

def load_data(uploaded, local_path):
    if uploaded is not None:
        if uploaded.name.lower().endswith((".xlsx",".xls")):
            df = pd.read_excel(uploaded)
        else:
            df = pd.read_csv(uploaded)
        return df
    if local_path:
        if local_path.lower().endswith((".xlsx",".xls")):
            return pd.read_excel(local_path)
        else:
            return pd.read_csv(local_path)
    return None

def to_numeric_col(s: pd.Series):
    if s.dtype == object:
        m = s.map(YN_MAP)
        if m.notna().any():
            return m.fillna(0).astype(float)
    return pd.to_numeric(s, errors="coerce")

def _gen_letters(n: int):
    letters = []
    alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    for i in range(n):
        x = i
        s = ""
        x += 1
        while x > 0:
            x -= 1
            s = alphabet[x % 26] + s
            x //= 26
        letters.append(s)
    return letters

def max_standardize_series(s: pd.Series):
    x = pd.to_numeric(s, errors="coerce").fillna(0.0).astype(float)
    hi = x.max()
    if pd.isna(hi) or hi <= 0:
        return pd.Series(0.0, index=x.index)
    return x / hi

def excel_bytes(df: pd.DataFrame, sheet="Ranking"):
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet)
    return buf.getvalue()

def read_secret_value(keys: List[str]) -> Tuple[str, str]:
    """按顺序从环境变量和 Streamlit Secrets 读取密钥，避免代码中出现明文 API Key。"""
    for key in keys:
        value = os.getenv(key, "")
        if value:
            return str(value), f"环境变量 {key}"

    try:
        for key in keys:
            value = st.secrets.get(key, "")
            if value:
                return str(value), f"Streamlit Secrets：{key}"
    except Exception:
        # 本地未创建 .streamlit/secrets.toml 时会进入这里；这是正常情况。
        pass

    return "", ""


def get_api_key_for_model(model_name: str) -> Tuple[str, str]:
    config = MODEL_CONFIGS.get(model_name, {})
    return read_secret_value(config.get("secret_keys", []))


def format_coefficient(value: Any, digits: int = 3) -> str:
    """把系数格式化为适合展示在公式里的字符串，如 0.300 -> 0.3。"""
    try:
        number = float(value)
    except Exception:
        number = 0.0
    if not np.isfinite(number):
        number = 0.0
    text = f"{number:.{digits}f}".rstrip("0").rstrip(".")
    return text if text else "0"


def coerce_bool_value(value: Any, default: bool = True) -> bool:
    """兼容模型返回的 true/false、是/否、1/0 等写法。"""
    if isinstance(value, bool):
        return value
    if value is None:
        return default
    text = str(value).strip().lower()
    if text in {"true", "1", "yes", "y", "是", "需要", "标准化"}:
        return True
    if text in {"false", "0", "no", "n", "否", "不需要", "不标准化"}:
        return False
    return default


def get_display_name(indicator_name: str) -> str:
    """获取用于页面和 AI 提示词的中文展示名。"""
    mapping = globals().get("chinese_label_map", {})
    if indicator_name in mapping:
        return mapping[indicator_name]
    if indicator_name in DATA_DICTIONARY:
        return DATA_DICTIONARY[indicator_name]["name"]
    return str(indicator_name)


def clean_indicator_text(text: Any) -> str:
    """清理模型可能返回的 A.指标、指标（A）等混合格式。"""
    text = str(text or "").strip()
    text = re.sub(r"^[-*\s]*[A-Z]{1,3}\s*[：:.)、\-]\s*", "", text)
    text = re.sub(r"[（(]\s*[A-Z]{1,3}\s*[）)]\s*$", "", text)
    text = text.replace("指标名称", "").replace("name", "").strip(" ：:")
    return text.strip()


def normalize_indicator_name(raw_name: Any, available_indicators: List[str]) -> Optional[str]:
    """把模型返回的指标名归一为页面展示名；无法匹配则返回 None。"""
    text = clean_indicator_text(raw_name)
    if not text:
        return None

    lookup: Dict[str, str] = {}
    for col in available_indicators:
        raw = str(col)
        display = get_display_name(raw)
        lookup[raw] = display
        lookup[display] = display

    if text in lookup:
        return lookup[text]

    # 兼容模型返回“BooksNum（阅读书籍数量）”或“阅读书籍数量 BooksNum”的情况。
    for col in available_indicators:
        raw = str(col)
        display = get_display_name(raw)
        if raw and raw in text:
            return display
        if display and display in text:
            return display

    return None


def build_formula_from_indicators(indicators: List[Dict[str, Any]], include_score: bool = True) -> str:
    """根据指标列表强制重建公式，确保字母与指标一一对应。"""
    if not indicators:
        return "Score = 0" if include_score else "0"
    formula_parts = []
    letters = _gen_letters(len(indicators))
    for idx, ind in enumerate(indicators):
        letter = str(ind.get("letter") or letters[idx]).strip().upper()
        coefficient = format_coefficient(ind.get("coefficient", 0))
        formula_parts.append(f"{coefficient}×{letter}")
    formula = " + ".join(formula_parts)
    return f"Score = {formula}" if include_score else formula


def formula_letters_match(formula: str, expected_letters: List[str]) -> bool:
    """检查公式中出现的变量字母是否与预期指标字母完全一致。"""
    if not formula:
        return False
    tokens = re.findall(r"\b[A-Z]{1,3}\b", str(formula).upper())
    tokens = [t for t in tokens if t not in {"SCORE", "IF", "AND", "OR"}]
    return tokens == expected_letters


def is_likely_identifier_or_text_col(col: str) -> bool:
    """AI同学生成方案时，默认排除姓名、班级、学号和长文本反思类字段。"""
    raw = str(col).strip().lower()
    display = get_display_name(str(col))
    blocked_words = ["姓名", "昵称", "学生编号", "学号", "编号", "班级", "性别", "个人优势", "改进方向", "指标设想", "建模思路"]
    if raw in {"id", "name", "studentid", "class", "gender"}:
        return True
    return any(word in display for word in blocked_words)


def get_ai_candidate_indicators(all_columns: List[str], selected_columns: List[str], id_columns: List[str]) -> List[str]:
    """AI同学优先基于当前勾选指标生成方案；若当前勾选为空，再退回到可计算字段。"""
    base = selected_columns if selected_columns else all_columns
    candidates = [c for c in base if c not in id_columns and not is_likely_identifier_or_text_col(c)]
    if candidates:
        return candidates
    return [c for c in all_columns if c not in id_columns and not is_likely_identifier_or_text_col(c)] or list(all_columns)


def normalize_ai_student_scheme(
    scheme: Dict[str, Any],
    available_indicators: List[str],
    class_size: int,
    model_name: str,
) -> Dict[str, Any]:
    """校验并修复 AI 同学返回的方案，尤其保证指标字母与公式一致。"""
    if not isinstance(scheme, dict):
        scheme = {}

    raw_indicators = scheme.get("indicators", [])
    if not isinstance(raw_indicators, list):
        raw_indicators = []

    normalized: List[Dict[str, Any]] = []
    seen = set()
    for item in raw_indicators:
        if isinstance(item, str):
            item = {"name": item}
        if not isinstance(item, dict):
            continue

        raw_name = item.get("name") or item.get("指标") or item.get("indicator")
        name = normalize_indicator_name(raw_name, available_indicators)
        if not name or name in seen:
            continue

        try:
            coefficient = float(item.get("coefficient", item.get("系数", 0)))
        except Exception:
            coefficient = 0.0
        if not np.isfinite(coefficient) or coefficient < 0:
            coefficient = 0.0

        normalized.append({
            "name": name,
            "standardized": coerce_bool_value(item.get("standardized", item.get("是否标准化", True)), default=True),
            "coefficient": coefficient,
        })
        seen.add(name)
        if len(normalized) >= 6:
            break

    # 如果模型返回的指标太少或名称无法匹配，则用当前可选指标补足，保证页面可展示、公式可计算。
    fallback_names = []
    for col in available_indicators:
        display = get_display_name(str(col))
        if display not in seen and not is_likely_identifier_or_text_col(str(col)):
            fallback_names.append(display)

    while len(normalized) < min(3, len(available_indicators)) and fallback_names:
        name = fallback_names.pop(0)
        normalized.append({
            "name": name,
            "standardized": True,
            "coefficient": round(1 / max(3, min(4, len(available_indicators))), 3),
        })
        seen.add(name)

    letters = _gen_letters(len(normalized))
    for idx, ind in enumerate(normalized):
        ind["letter"] = letters[idx]
        ind["coefficient"] = float(ind.get("coefficient", 0) or 0)

    expected_letters = [ind["letter"] for ind in normalized]
    original_formula = str(scheme.get("formula", "") or "").strip()
    original_formula_ok = formula_letters_match(original_formula, expected_letters)
    rebuilt_formula = build_formula_from_indicators(normalized, include_score=True)

    scheme["scheme_name"] = str(scheme.get("scheme_name") or f"{model_name}阅读星光方案")
    scheme["description"] = str(scheme.get("description") or "这个方案从阅读数量、阅读投入和阅读思考等角度综合评价同学们的阅读表现。")
    scheme["class_size"] = int(class_size)
    scheme["scoring_mode"] = "单一系数求和"
    scheme["indicators"] = normalized
    scheme["total_indicators"] = len(normalized)
    scheme["standardized_count"] = sum(1 for ind in normalized if ind.get("standardized"))
    scheme["original_formula"] = original_formula
    scheme["formula"] = rebuilt_formula
    scheme["formula_status"] = "模型原公式字母匹配；已按统一格式展示。" if original_formula_ok else "模型原公式字母不完全匹配或缺失；已由程序按指标顺序自动重建。"
    return scheme

# ---------- 生成方案JSON ----------
def generate_scheme_json(edited_df: pd.DataFrame, class_size: int) -> Dict[str, Any]:
    indicators = []
    letters = _gen_letters(len(edited_df))
    for idx, (_, row) in enumerate(edited_df.iterrows()):
        indicators.append({
            "name": str(row["指标"]),
            "letter": str(row.get("字母", letters[idx]) or letters[idx]),
            "standardized": bool(row["是否标准化"]),
            "coefficient": float(row.get("系数 k", 0) or 0)
        })
    scheme = {
        "scheme_name": "当前配置方案",
        "class_size": class_size,
        "scoring_mode": "单一系数求和",
        "indicators": indicators,
        "total_indicators": len(indicators),
        "standardized_count": sum(1 for ind in indicators if ind["standardized"]),
        "description": f"使用单一系数求和，标准化规则为值/最大值，共{len(indicators)}个指标，其中{sum(1 for ind in indicators if ind['standardized'])}个进行标准化处理",
        "formula": build_formula_from_indicators(indicators, include_score=True),
        "formula_status": "由当前指标表自动生成，字母与指标一一对应。"
    }
    return scheme

# ---------- Rubric与AI Prompt构建 ----------

def build_ai_student_prompt(available_indicators: List[str], class_size: int) -> str:
    """构造AI同学生成方案的提示。重点约束：指标字母与公式必须一致。"""
    data_dict_info = format_data_dictionary_for_ai()

    indicator_lines = []
    for idx, indicator in enumerate(available_indicators, start=1):
        display_name = get_display_name(str(indicator))
        desc = get_indicator_description(str(indicator))
        indicator_lines.append(
            f"{idx}. 展示名称：{display_name} | 数据列：{indicator} | 含义：{desc}"
        )

    return f"""你是一名认真、有创意的初中学生，正在参与“阅读之星”课堂小组评选方案设计。
你的任务是从候选指标中设计一个公平、易懂、可操作的评分方案。

{data_dict_info}

【候选指标清单】
只能从下面这些指标中选择。返回 JSON 时，indicators[].name 必须复制“展示名称”，不要自己改名、缩写或新增指标。
{chr(10).join(indicator_lines)}

班级人数：{class_size}人

【必须遵守的规则】
1. 从候选指标中选择 3–6 个指标。
2. 每个指标都要设置 standardized，true 表示该指标按“当前值 ÷ 该指标最大值”标准化；false 表示直接使用原始数值。
3. 每个指标都要设置 coefficient，使用非负数字；采用“单一系数求和”，系数和不强制等于 1。
4. 选中指标后，必须按 indicators 数组顺序分配公式变量字母：第1个指标是 A，第2个指标是 B，第3个指标是 C，第4个指标是 D，以此类推。
5. indicators 数组中的每个对象都必须包含 letter 字段，并且 letter 必须严格等于上面分配的字母。
6. formula 必须只使用 indicators 中出现的字母，不能出现未定义字母，不能漏掉已定义字母。
7. 如果选择 4 个指标，则 indicators 的 letter 必须是 A、B、C、D，formula 也必须只包含 A、B、C、D。
8. 公式格式必须写成：Score = 系数×字母 + 系数×字母，例如：Score = 0.3×A + 0.25×B + 0.25×C + 0.2×D。
9. 不要把候选指标清单前面的序号当成公式字母。
10. 只返回合法 JSON，不要使用 Markdown 代码块，不要输出解释性前后缀。

【方案名称要求】
- 要有创意和艺术性，不要使用“方案1”“我的方案”这种普通名称。
- 可以结合阅读特点，如“书香”“星辰”“阶梯”“翅膀”“灯塔”等词汇。
- 说明文字要像初中生写的，真诚、生动、简单易懂。

请严格返回下面结构的 JSON：
{{
  "scheme_name": "有创意的方案名称",
  "description": "方案描述和理由",
  "class_size": {class_size},
  "scoring_mode": "单一系数求和",
  "indicators": [
    {{
      "name": "必须复制候选指标的展示名称",
      "letter": "A",
      "standardized": true,
      "coefficient": 0.3
    }},
    {{
      "name": "必须复制候选指标的展示名称",
      "letter": "B",
      "standardized": true,
      "coefficient": 0.25
    }},
    {{
      "name": "必须复制候选指标的展示名称",
      "letter": "C",
      "standardized": false,
      "coefficient": 0.2
    }}
  ],
  "total_indicators": 3,
  "standardized_count": 2,
  "formula": "Score = 0.3×A + 0.25×B + 0.2×C"
}}

再次检查：indicators 里定义了哪些字母，formula 就只能使用这些字母，且必须全部使用。"""

# ---------- 多模型AI调用 ----------
def extract_json_from_text(content: str) -> Dict[str, Any]:
    """从模型输出中提取 JSON，兼容 ```json 代码块或少量前后缀。"""
    content = (content or "").strip()
    content = re.sub(r"^```(?:json)?\s*", "", content, flags=re.IGNORECASE)
    content = re.sub(r"\s*```$", "", content)
    try:
        return json.loads(content)
    except Exception:
        pass

    match = re.search(r"\{.*\}", content, flags=re.S)
    if match:
        return json.loads(match.group(0))
    raise ValueError(f"未找到合法 JSON：{content[:200]}")


def call_ai_model(model_name: str, prompt: str, custom_config: Dict = None) -> Dict[str, Any]:
    """调用指定的AI模型。API Key 仅从 Streamlit Secrets / 环境变量读取。"""
    config = custom_config or MODEL_CONFIGS.get(model_name, {})

    if not config.get("api_key") or not config.get("model_id"):
        return generate_mock_response(prompt, model_name, error="未检测到 API Key 或模型 ID，已使用模拟方案。")

    if not _HAS_OPENAI:
        return generate_mock_response(prompt, model_name, error="未安装 openai 包，已使用模拟方案。")

    try:
        if config["type"] == "openai_compatible":
            client = OpenAI(
                api_key=config["api_key"],
                base_url=config["api_base"]
            )

            response = client.chat.completions.create(
                model=config["model_id"],
                messages=[
                    {
                        "role": "system",
                        "content": "你必须返回合法 JSON。不要使用 Markdown，不要输出 JSON 以外的任何内容。公式中的字母必须与 indicators[].letter 完全一致。"
                    },
                    {"role": "user", "content": prompt}
                ],
                temperature=0.45,
                max_tokens=2000
            )

            content = response.choices[0].message.content
            return extract_json_from_text(content)

        return generate_mock_response(prompt, model_name, error=f"暂不支持的模型类型：{config.get('type')}")

    except Exception as e:
        return generate_mock_response(prompt, model_name, error=f"模型调用失败：{e}")


def _extract_class_size_from_prompt(prompt: str, default: int = 30) -> int:
    match = re.search(r"班级人数[：:]\s*(\d+)\s*人", prompt or "")
    if match:
        try:
            return int(match.group(1))
        except Exception:
            pass
    return default


def generate_mock_response(prompt: str, model_name: str, error: str = None) -> Dict[str, Any]:
    """API 未配置或调用失败时的兜底方案，方便课堂演示不中断。"""
    class_size = _extract_class_size_from_prompt(prompt)
    creative_names = {
        "DeepSeek": "书香星辰·智慧阅读计划",
        "豆包": "阅读翅膀·成长阶梯方案",
        "智谱": "灯塔书海·思考成长方案",
    }
    scheme_name = creative_names.get(model_name, f"{model_name}智慧阅读方案")

    indicators_config = [
        {"name": "阅读书籍数量", "letter": "A", "standardized": True, "coefficient": 0.30},
        {"name": "总阅读页数", "letter": "B", "standardized": True, "coefficient": 0.25},
        {"name": "平均每周阅读时长（分钟）", "letter": "C", "standardized": True, "coefficient": 0.25},
        {"name": "是否有做读书笔记或思维导图", "letter": "D", "standardized": False, "coefficient": 0.20},
    ]

    description = (
        "我觉得阅读就像一场慢慢点亮星空的旅行。这个方案既看阅读数量，也看投入时间和思考痕迹，"
        "不是只奖励读得快的同学，也鼓励认真记录、愿意思考的人。标准化以后，不同类型的数据可以放在一起比较，"
        "每个人的努力都更容易被公平地看见。"
    )
    if error:
        description += f"（提示：{error}）"

    return {
        "scheme_name": scheme_name,
        "description": description,
        "class_size": class_size,
        "scoring_mode": "单一系数求和",
        "indicators": indicators_config,
        "total_indicators": len(indicators_config),
        "standardized_count": sum(1 for item in indicators_config if item["standardized"]),
        "formula": build_formula_from_indicators(indicators_config, include_score=True),
    }

# ------------------------- Data input -------------------------
st.sidebar.header("① 数据来源")
default_path = ""
local_path = st.sidebar.text_input("本地Excel/CSV路径（可留空；部署到网上时建议通过上传文件使用）", value=default_path)
uploaded = st.sidebar.file_uploader("或上传Excel/CSV", type=["xlsx","xls","csv"])
df = load_data(uploaded, local_path)

if df is None:
    st.info("请在左侧上传 Excel/CSV，或在本地运行时填写文件路径。部署到网上后，其他电脑通常使用上传文件的方式导入数据。")
    st.stop()

st.success(f"已载入数据：{len(df)} 行 × {len(df.columns)} 列")

# 定义中文列名映射（提前定义以便在预览数据时使用）
chinese_label_map = {
    "BooksNum": "阅读书籍数量",
    "PagesNum": "总阅读页数",
    "WeeklyTime": "平均每周阅读时长（分钟）",
    "CategoryNum": "涉及的主要阅读类别数",
    "HasNonfiction": "是否包含非文学类书籍",
    "Multilingual": "阅读是否涵盖不同语言或版本",
    "HasNotes": "是否有做读书笔记或思维导图",
    "ReportsScore": "本学期读书报告/心得体会评分",
    "HasSharing": "是否参与过读书分享或课堂汇报",
    "ApplyReading": "是否能结合阅读与生活/学科提出问题",
    "BooksRead": "阅读书籍数量",
    "ReadingTime": "阅读时长",
    "Category_choices": "阅读类别选择",
    "MultiLang": "涵盖不同语言版本",
    "Notes": "撰写读书笔记",
    "ReportsNum": "读书报告数量",
    "Sharing": "参与分享",
    "Questions": "提出问题"
}

with st.expander("🔎 预览数据（前10行）", expanded=False):
    # 创建中文列名映射的预览数据
    preview_df = df.head(10).copy()
    chinese_columns = {}
    for col in preview_df.columns:
        chinese_columns[col] = chinese_label_map.get(col, col)
    preview_df = preview_df.rename(columns=chinese_columns)
    st.dataframe(preview_df, use_container_width=True, height=280)

# 识别"姓名/班级/学号"列
candidate_name_cols = [c for c in df.columns if str(c).strip() in ["姓名","学生姓名","Name","昵称"]]
candidate_class_cols = [c for c in df.columns if "班" in str(c) or str(c).strip().lower() in ["class","班级"]]
candidate_id_cols = [c for c in df.columns if str(c).strip() in ["学号","StudentID","ID","编号"]]

name_col = st.sidebar.selectbox("姓名列（可选）", options=["（不使用）"] + df.columns.tolist(), index=(df.columns.tolist().index(candidate_name_cols[0]) + 1) if candidate_name_cols else 0, format_func=lambda x: chinese_label_map.get(x, x))
class_col = st.sidebar.selectbox("班级列（可选）", options=["（不使用）"] + df.columns.tolist(), index=(df.columns.tolist().index(candidate_class_cols[0]) + 1) if candidate_class_cols else 0, format_func=lambda x: chinese_label_map.get(x, x))
id_col = st.sidebar.selectbox("学号列（可选）", options=["（不使用）"] + df.columns.tolist(), index=(df.columns.tolist().index(candidate_id_cols[0]) + 1) if candidate_id_cols else 0, format_func=lambda x: chinese_label_map.get(x, x))

id_cols = []
if name_col != "（不使用）": id_cols.append(name_col)
if class_col != "（不使用）": id_cols.append(class_col)
if id_col != "（不使用）": id_cols.append(id_col)

# ------------------------- Indicator selection -------------------------
st.sidebar.header("② 选择指标")
suggested = [
    "阅读书籍数量","书籍数量","本学期完成的阅读书籍数量","BooksNum",
    "总阅读页数","PagesNum",
    "平均每周阅读时长（分钟）","每周阅读时长","WeeklyTime",
    "涉及的主要阅读类别数","CategoryNum",
    "是否包含非文学类书籍","非文学类","HasNonfiction",
    "阅读是否涵盖不同语言或版本","多语种/版本","Multilingual",
    "是否有做读书笔记或思维导图","有笔记/导图","HasNotes",
    "本学期读书报告/心得体会评分","读书报告评分","ReportsScore",
    "是否参与过读书分享或课堂汇报","有分享/汇报","HasSharing",
    "是否能结合阅读与生活/学科提出问题","能提出问题/应用","ApplyReading"
]
present = [c for c in suggested if c in df.columns]
defaults = present[:6] if present else df.columns.tolist()[:6]

# 预置方案已移除，不再处理加载默认值

selected = st.multiselect(
    "在数据表中勾选要纳入计算的指标（可多选）",
    options=df.columns.tolist(),
    default=st.session_state.get('selected_indicators', defaults),
    key='selected_indicators',
    format_func=lambda x: chinese_label_map.get(x, x)
)
# 预置方案已移除，不使用预置排名
if not selected:
    st.warning("请至少选择1个指标。")
    st.stop()

# 配置表
st.markdown("### ⚙️ 指标设置")
st.caption("每个指标可选择是否标准化（值/最大值），并设置计算系数。")

if st.session_state.pop('apply_scheme_config', False) and hasattr(st.session_state, 'current_scheme') and st.session_state.current_scheme.get('indicators'):
    scheme_inds = st.session_state.current_scheme['indicators']
    display_selected = []
    std_list, coef_list = [], []
    display_to_col = {}
    for ind in scheme_inds:
        disp = ind.get('name', '')
        match = next((col for col in df.columns.tolist() if chinese_label_map.get(col, col) == disp), None)
        if match:
            display_selected.append(disp)
            std_list.append(bool(ind.get('standardized', False)))
            coef_list.append(float(ind.get('coefficient', 0) or 0))
            display_to_col[disp] = match
    if not display_selected:
        display_selected = [chinese_label_map.get(c, c) for c in selected]
        std_list = [False]*len(display_selected)
        coef_list = [0.5]*len(display_selected)
        display_to_col = {d: c for d, c in zip(display_selected, selected)}
else:
    display_selected = [chinese_label_map.get(c, c) for c in selected]
    std_list = [False]*len(display_selected)
    coef_list = [0.5]*len(display_selected)
    display_to_col = {d: c for d, c in zip(display_selected, selected)}

st.session_state.ind_display_to_col = display_to_col
letters = _gen_letters(len(display_selected))
st.session_state.ind_letter_map = {d: letters[i] for i, d in enumerate(display_selected)}

config_df = pd.DataFrame({
    "指标": display_selected,
    "字母": letters,
    "是否标准化": std_list,
    "系数 k": coef_list,
})
edited = st.data_editor(
    config_df,
    column_config={
        "是否标准化": st.column_config.CheckboxColumn(),
        "系数 k": st.column_config.NumberColumn(min_value=0.0, step=0.01, format="%.3f"),
    },
    hide_index=True,
    use_container_width=True,
    disabled=["指标", "字母"]
)

# ------------------------- Scoring options -------------------------
st.sidebar.markdown("---")
topk = st.sidebar.number_input("显示Top N", min_value=5, max_value=200, value=20, step=5)

# ------------------------- Build matrix -------------------------
work = pd.DataFrame(index=df.index)
if id_cols: work[id_cols] = df[id_cols]

val_cols = []
standardized_count = 0
for ind in edited["指标"].tolist():
    orig_col = st.session_state.ind_display_to_col.get(ind, ind)
    v = to_numeric_col(df[orig_col])
    do_std = bool(edited.loc[edited["指标"]==ind, "是否标准化"].values[0])
    if do_std:
        v_use = max_standardize_series(v)
        colname = f"{ind} (std)"
        standardized_count += 1
    else:
        v_use = v.fillna(0)
        colname = f"{ind} (raw)"
    work[colname] = v_use
    val_cols.append((ind, colname))

# ------------------------- Score compute -------------------------
scores = pd.Series(0.0, index=work.index)
for ind, col in val_cols:
    k = float(edited.loc[edited["指标"]==ind, "系数 k"].values[0])
    scores += k * work[col]
work["Score"] = scores
rank_df = work.copy()
rank_df["Rank"] = rank_df["Score"].rank(ascending=False, method="min").astype(int)
ordered_cols = (id_cols if id_cols else []) + [c for _, c in val_cols] + ["Score","Rank"]
rank_df = rank_df[ordered_cols].sort_values(["Rank","Score"], ascending=[True, False]).reset_index(drop=True)
rank_df.index = range(1, len(rank_df) + 1)

# ------------------------- Summary cards -------------------------
c1, c2, c3, c4 = st.columns(4)
with c1:
    st.markdown(f'<div class="block"><b>参与人数</b><br><span style="font-size:1.4rem">{len(df)}</span></div>', unsafe_allow_html=True)
with c2:
    st.markdown(f'<div class="block"><b>纳入指标</b><br><span style="font-size:1.4rem">{len(selected)}</span> <span class="badge">其中标准化 {standardized_count}</span></div>', unsafe_allow_html=True)
with c3:
    st.markdown(f'<div class="block"><b>标准化规则</b><br><span style="font-size:1.1rem">值/最大值</span></div>', unsafe_allow_html=True)
with c4:
    if len(rank_df)>0:
        top_name = rank_df.iloc[0][id_cols[0]] if id_cols else f"第{int(rank_df.iloc[0]['Rank'])}名"
    else:
        top_name = "-"
    st.markdown(f'<div class="block"><b>当前冠军</b><br><span style="font-size:1.8rem">{top_name}</span></div>', unsafe_allow_html=True)

rank_display_df = rank_df.copy()
rename_map = {"Score": "综合得分", "Rank": "名次", "Name": "姓名", "StudentID": "学号", "ID": "学号", "class": "班级", "Class": "班级"}

# 添加指标列的中文映射（处理标准化和未标准化的列）
for ind, col in val_cols:
    if col.endswith(" (std)"):
        chinese_name = ind + " (已标准化)"
        rename_map[col] = chinese_name
    elif col.endswith(" (raw)"):
        chinese_name = ind + " (原始值)"
        rename_map[col] = chinese_name

rank_display_df = rank_display_df.rename(columns={k: v for k, v in rename_map.items() if k in rank_display_df.columns})
st.markdown("## 🏆 排行榜（可滚动查看）")
st.dataframe(rank_display_df.head(int(topk)), use_container_width=True, height=420)

# 美观的排行榜图表（水平条形图）
if id_cols and len(rank_df) > 0:
    st.markdown("### 📊 排行榜可视化")
    chart_count = min(15, int(topk), len(rank_df))
    chart_data = rank_df.head(chart_count).copy().iloc[::-1].reset_index(drop=True)

    # 关键修复：不再把姓名只交给 Plotly 的 y 轴自动刻度。
    # Plotly 在字号较大或高度不足时会自动抽样刻度，导致只显示 1、3、5、7、9。
    # 这里使用“数值型 y 轴 + 左侧逐行 annotation 标签”，每个学生名次都是独立文本，默认状态也不会被抽样隐藏。
    scale = st.slider("图表缩放比例", min_value=0.8, max_value=1.8, value=1.0, step=0.1)
    title_font_px = int(28 * scale)
    axis_title_font_px = int(17 * scale)
    tick_font_px = int(15 * scale)
    label_font_px = int(16 * scale)
    value_font_px = int(16 * scale)
    row_height_px = int(54 * scale)
    chart_height_px = max(760, chart_count * row_height_px + int(170 * scale))

    y_positions = list(range(chart_count))
    chart_labels = []
    hover_labels = []
    for _, row in chart_data.iterrows():
        name_text = str(row[id_cols[0]])
        rank_text = f"第{int(row['Rank'])}名"
        label = f"{rank_text}｜{name_text}"
        chart_labels.append(label)
        hover_labels.append(html.escape(label))

    max_label_len = max((len(label) for label in chart_labels), default=8)
    left_margin_px = min(max(190, max_label_len * 13), 420)

    colors = []
    for i in range(len(chart_data)):
        if i == len(chart_data) - 1:
            colors.append('#FFD700')
        elif i >= len(chart_data) - 3:
            colors.append('#FFA500')
        elif i >= len(chart_data) - 5:
            colors.append('#87CEEB')
        else:
            colors.append('#B0C4DE')

    score_max = float(chart_data['Score'].max()) if len(chart_data) else 0.0
    score_min = float(chart_data['Score'].min()) if len(chart_data) else 0.0
    score_span = max(score_max - score_min, abs(score_max), 1.0)
    x_left = min(0.0, score_min) - score_span * 0.02
    x_right = score_max + score_span * 0.18

    fig = go.Figure()
    fig.add_trace(go.Bar(
        y=y_positions,
        x=chart_data['Score'],
        orientation='h',
        marker=dict(color=colors, line=dict(color='rgba(50, 50, 50, 0.8)', width=1)),
        text=[f"{score:.2f}" for score in chart_data['Score']],
        textposition='outside',
        textfont=dict(size=value_font_px, color='black'),
        customdata=hover_labels,
        cliponaxis=False,
        hovertemplate='<b>%{customdata}</b><br>得分: %{x:.2f}<extra></extra>'
    ))

    # 左侧逐行姓名/名次标签：用 annotation 而不是 y 轴刻度，避免被 Plotly 自动省略。
    for y, label in zip(y_positions, chart_labels):
        fig.add_annotation(
            x=-0.012,
            y=y,
            xref='paper',
            yref='y',
            text=html.escape(label),
            showarrow=False,
            xanchor='right',
            yanchor='middle',
            align='right',
            font=dict(size=label_font_px, color='#111827')
        )

    fig.update_layout(
        title=dict(
            text=f"🏆 阅读之星排行榜 Top {chart_count}",
            font=dict(size=title_font_px, color='#2E86AB', family='Arial Black'),
            x=0.5
        ),
        xaxis=dict(
            title="综合得分",
            title_font=dict(size=axis_title_font_px, family='Arial Black'),
            tickfont=dict(size=tick_font_px),
            gridcolor='rgba(128,128,128,0.2)',
            showgrid=True,
            range=[x_left, x_right],
            zeroline=False
        ),
        yaxis=dict(
            tickmode='array',
            tickvals=y_positions,
            ticktext=[""] * chart_count,
            showticklabels=False,
            range=[-0.7, chart_count - 0.3],
            showgrid=False,
            fixedrange=False
        ),
        plot_bgcolor='rgba(0,0,0,0)',
        paper_bgcolor='rgba(0,0,0,0)',
        height=chart_height_px,
        margin=dict(l=left_margin_px, r=125, t=90, b=70),
        showlegend=False,
        bargap=0.24,
        uniformtext_minsize=max(10, int(12 * scale)),
        uniformtext_mode='show'
    )
    fig.update_xaxes(showgrid=True, gridwidth=1, gridcolor='rgba(128, 128, 128, 0.2)')
    st.caption("已固定显示 Top 15 每一位同学的标签；不需要放大也不会只显示奇数/偶数名次。")
    st.plotly_chart(fig, use_container_width=True, config={"scrollZoom": True, "displayModeBar": True})

# ------------------------- Download buttons -------------------------
st.markdown("### ⬇️ 导出")
st.download_button("下载排名（CSV）", data=rank_df.to_csv(index=False).encode("utf-8"),
                   file_name="reading_star_ranking.csv", mime="text/csv")
st.download_button("下载排名（Excel）", data=excel_bytes(rank_df, sheet="Ranking"),
                   file_name="reading_star_ranking.xlsx",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ------------------------- ④ AI模型配置 -------------------------
st.sidebar.header("③ AI同学模型配置")

available_models = ["DeepSeek", "豆包", "智谱"]
# 使用全新的 widget key，避免浏览器/Streamlit 沿用旧版本里的模型选择状态。
selected_models = st.sidebar.multiselect(
    "选择要使用的AI同学",
    available_models,
    default=available_models,
    key="ai_student_models_deepseek_doubao_zhipu_final",
)

st.sidebar.caption("API Key 不在页面填写，统一从 Streamlit Secrets / 环境变量读取。模型 ID 已固定预置在代码里。")

model_configs = {}
for model in selected_models:
    base_config = MODEL_CONFIGS[model]
    api_key, key_source = get_api_key_for_model(model)
    model_id = base_config["model_id"]
    with st.sidebar.expander(f"配置 {model}", expanded=False):
        st.markdown("**模型 ID：**")
        st.code(model_id, language="text")
        if api_key:
            st.success(f"已读取 API Key：{key_source}")
        else:
            st.warning("未检测到 API Key。部署时请在 Secrets 中配置 ARK_API_KEY，或配置该模型专用 Key。")
            st.caption("可用 Key 名称：" + " / ".join(base_config.get("secret_keys", [])))

    model_configs[model] = {
        **base_config,
        "api_key": api_key,
        "model_id": model_id,
    }


# ------------------------- 📋 方案生成与管理 -------------------------
st.markdown("---")
st.markdown("## 📋 方案生成与管理")

col1, col2 = st.columns([1, 1])

with col1:
    st.markdown('<div class="scheme-card">', unsafe_allow_html=True)
    st.markdown("### 🎯 当前方案")
    scheme_custom_name = st.text_input("方案名称", value=st.session_state.get("scheme_custom_name", "当前配置方案"))
    
    if st.button("📄 生成当前方案配置", type="primary"):
        current_scheme = generate_scheme_json(edited, len(df))
        current_scheme["scheme_name"] = scheme_custom_name or "当前配置方案"
        st.session_state.current_scheme = current_scheme
        st.session_state.scheme_custom_name = current_scheme["scheme_name"]
        st.success("方案配置已生成！")
    
    if hasattr(st.session_state, 'current_scheme'):
        cs = st.session_state.current_scheme
        inds = cs.get("indicators", [])
        st.markdown(f"**方案名称：** {cs.get('scheme_name','未命名')}")
        if inds:
            disp_list = []
            for i in inds:
                disp = chinese_label_map.get(i.get('name',''), i.get('name',''))
                letter = i.get('letter') or st.session_state.get('ind_letter_map', {}).get(disp, '')
                disp_list.append(f"{disp}{f'（{letter}）' if letter else ''}")
            st.markdown("**指标选择：** " + ", ".join(disp_list))
        else:
            st.markdown("**指标选择：** 未选择")
        st.markdown("**各指标系数：** ")
        for i in inds:
            disp = chinese_label_map.get(i.get('name',''), i.get('name',''))
            letter = i.get('letter') or st.session_state.get('ind_letter_map', {}).get(disp, '')
            prefix = f"{disp}{f'（{letter}）' if letter else ''}"
            st.markdown(f"- {prefix}: 系数 = {i.get('coefficient',0):.3f}")
        st.markdown("**最终计算公式：** " + cs.get("formula", build_formula_from_indicators(inds, include_score=True)))
        if cs.get("formula_status"):
            st.caption(cs.get("formula_status"))
    st.markdown('</div>', unsafe_allow_html=True)

with col2:
    st.markdown('<div class="ai-student-card">', unsafe_allow_html=True)
    st.markdown("### 🎓 AI同学方案生成")
    
    if st.button("🤖 让AI同学生成方案", type="secondary"):
        if selected_models:
            st.session_state.ai_schemes = []
            ai_available_indicators = get_ai_candidate_indicators(df.columns.tolist(), selected, id_cols)
            st.caption("AI同学将基于当前已勾选的可计算指标生成方案，并自动校验公式字母。")
            
            for model in selected_models:
                with st.spinner(f"正在让{model}同学思考方案..."):
                    prompt = build_ai_student_prompt(ai_available_indicators, len(df))
                    raw_scheme = call_ai_model(model, prompt, model_configs.get(model))
                    scheme = normalize_ai_student_scheme(raw_scheme, ai_available_indicators, len(df), model)
                    scheme["model_source"] = model
                    st.session_state.ai_schemes.append(scheme)
                    time.sleep(0.2)  # 避免请求过快
            
            st.success(f"已生成 {len(st.session_state.ai_schemes)} 个AI同学方案，并完成公式字母校验！")
        else:
            st.warning("请先选择至少一个AI模型")
    
    if hasattr(st.session_state, 'ai_schemes') and st.session_state.ai_schemes:
        for i, scheme in enumerate(st.session_state.ai_schemes):
            with st.expander(f"📝 {scheme.get('model_source', 'AI')}同学的方案"):
                # 方案基本信息
                st.markdown(f"**方案名称：** {scheme.get('scheme_name', '未命名')}")
                
                # 方案描述
                if scheme.get('description'):
                    st.markdown(f"**方案说明：** {scheme.get('description')}")
                
                # 指标信息
                indicators = scheme.get('indicators', [])
                if indicators:
                    ind_names = []
                    for j, ind in enumerate(indicators):
                        ind_name = ind.get('name', '')
                        letter = str(ind.get('letter') or _gen_letters(len(indicators))[j]).upper()
                        disp = chinese_label_map.get(ind_name, ind_name)
                        ind_names.append(f"{disp}（{letter}）")
                    
                    st.markdown("**指标选择：** " + ", ".join(ind_names))
                    
                    st.markdown("**各指标系数：**")
                    for j, ind in enumerate(indicators):
                        ind_name = ind.get('name', '')
                        letter = str(ind.get('letter') or _gen_letters(len(indicators))[j]).upper()
                        disp = chinese_label_map.get(ind_name, ind_name)
                        k = float(ind.get('coefficient', 0) or 0)
                        std_text = "标准化" if ind.get('standardized') else "原始值"
                        st.markdown(f"- {disp}（{letter}）: 系数 = {k:.3f}，{std_text}")
                
                # 计分公式：始终使用程序校验后的公式，保证字母与指标完全一致
                formula = scheme.get('formula') or build_formula_from_indicators(indicators, include_score=True)
                st.markdown(f"**最终计算公式：** {formula}")
                if scheme.get('formula_status'):
                    st.caption("公式校验：" + scheme.get('formula_status'))
                if scheme.get('original_formula') and scheme.get('original_formula') != formula:
                    st.caption("模型原公式：" + scheme.get('original_formula'))
    
    st.markdown('</div>', unsafe_allow_html=True)

# 手动输入方案
manual_schemes = []

st.markdown("---")

# 显示使用说明
with st.expander("📖 使用说明", expanded=False):
    st.markdown("""
    ### 功能说明
    
    1. **数据导入**：支持Excel和CSV格式的问卷数据
    2. **指标配置**：自由选择指标，设置是否标准化（值/最大值）与系数
    3. **方案展示**：以文本方式展示方案名称、指标选择（含字母标识）、系数与字母公式
    4. **AI同学**：DeepSeek、豆包、智谱三个模型扮演学生生成创意方案（文本展示）
    
    ### 注意事项
    
    - 算法保持与原版一致，采用单一系数求和，标准化为值/最大值
    - 若 Secrets 中未配置 API Key，AI同学将使用模拟数据，课堂演示不会中断
    - 图表支持缩放，适配后排观看的大字号
    - AI同学公式会由程序自动校验并重建，确保 A/B/C/D 等字母与指标逐一匹配
    """)
