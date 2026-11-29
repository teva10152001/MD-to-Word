"""
===============================================================================
Markdown 轉 Word 數理化學專業排版工具｜Eva女神教學（Streamlit + Pandoc + SymPy 版）
===============================================================================
【GitHub 佈署至 Streamlit Community Cloud 必備檔案】
1. app.py           -> 本程式主檔
2. requirements.txt -> 依附件內容：
                       streamlit
                       sympy
3. packages.txt     -> 依附件內容（Streamlit Cloud 會自動安裝系統版 Pandoc）：
                       pandoc

【本機測試方式】
1. 安裝 Pandoc：https://pandoc.org/installing.html
2. 安裝套件：pip install -r requirements.txt
3. 啟動網頁：streamlit run app.py
===============================================================================
"""

import os
import re
import shutil
import subprocess
import tempfile
from collections import Counter
from datetime import datetime
from typing import Optional, Tuple

import streamlit as st

try:
    import sympy as sp
    from sympy.parsing.sympy_parser import (
        convert_xor,
        implicit_multiplication_application,
        parse_expr,
        standard_transformations,
    )
    SYMPY_AVAILABLE = True
    SYMPY_VERSION = getattr(sp, "__version__", "已安裝")
except Exception:
    sp = None
    SYMPY_AVAILABLE = False
    SYMPY_VERSION = "未安裝"

# =============================================================================
# 1. 頁面設定與馬卡龍柔和視覺樣式
# =============================================================================
st.set_page_config(
    page_title="Markdown 轉 Word 工具（支援數學・化學公式）｜Eva女神教學",
    page_icon="📝",
    layout="wide",
    initial_sidebar_state="collapsed",
)

CUSTOM_CSS = """
<style>
  /* 整體柔和馬卡龍背景 */
  .stApp {
    background: linear-gradient(135deg, #f0f9ff 0%, #fff1f2 48%, #ecfdf5 100%);
    font-family: "Inter", "Noto Sans TC", "Microsoft JhengHei", sans-serif;
  }

  /* 頂部標題卡片 */
  .hero-header {
    background: rgba(255, 255, 255, 0.92);
    border: 1px solid #e0f2fe;
    border-radius: 18px;
    padding: 16px 22px;
    margin-bottom: 16px;
    box-shadow: 0 2px 10px rgba(15, 23, 42, 0.04);
  }
  .hero-title-row {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 10px;
  }
  .hero-title {
    font-size: 1.45rem;
    font-weight: 700;
    color: #0f172a;
    margin: 0;
  }
  .eva-badge {
    display: inline-block;
    padding: 3px 11px;
    border-radius: 999px;
    font-size: 0.78rem;
    font-weight: 700;
    background-color: #ffe4e6;
    color: #be123c;
    border: 1px solid #fecdd3;
  }
  .hero-subtitle {
    font-size: 0.86rem;
    color: #64748b;
    margin: 6px 0 0 0;
  }

  /* 雙欄卡片標題（藍色底線裝飾） */
  .card-title {
    display: inline-block;
    font-size: 1.05rem;
    font-weight: 700;
    color: #1e293b;
    padding-bottom: 4px;
    border-bottom: 3px solid #0284c7;
    margin-bottom: 10px;
  }

  /* 預覽區模擬 Word 紙張外框 */
  .word-paper {
    background-color: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 14px;
    padding: 22px 26px;
    min-height: 480px;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
    color: #1e293b;
    line-height: 1.75;
  }

  /* 複雜公式 [公式] 標籤樣式 */
  .formula-block {
    margin: 10px 0;
    padding: 10px 14px;
    background-color: #f0fdfa;
    border-left: 4px solid #0f766e;
    border-radius: 8px;
    font-family: "Cambria Math", "Times New Roman", "Microsoft JhengHei", serif;
  }
  .formula-inline {
    background-color: #f0fdfa;
    padding: 2px 6px;
    border-radius: 4px;
    font-family: "Cambria Math", "Times New Roman", "Microsoft JhengHei", serif;
  }
  .formula-tag {
    color: #0f766e;
    font-weight: 700;
  }

  /* 底部狀態列與檢核徽章 */
  .status-bar {
    background: rgba(255, 255, 255, 0.95);
    border: 1px solid #e0f2fe;
    border-radius: 16px;
    padding: 12px 18px;
    margin-top: 14px;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    font-size: 0.9rem;
    color: #334155;
  }
  .badge-ok {
    display: inline-flex;
    align-items: center;
    gap: 8px;
    padding: 4px 12px;
    border-radius: 999px;
    background-color: #ecfdf5;
    border: 1px solid #a7f3d0;
    color: #065f46;
    font-weight: 600;
  }
  .badge-warn {
    display: inline-flex;
    align-items: center;
    gap: 8px;
    padding: 4px 12px;
    border-radius: 999px;
    background-color: #fffbeb;
    border: 1px solid #fcd34d;
    color: #92400e;
    font-weight: 600;
  }
  .footer-note {
    text-align: center;
    font-size: 0.85rem;
    color: #64748b;
    margin-top: 18px;
    padding-top: 10px;
    border-top: 1px solid #e0f2fe;
  }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# =============================================================================
# 2. 內建教學範例（數學算式講義 & 化學酸鹼平衡講義）
# =============================================================================
MATH_SAMPLE = r"""# 高中數學核心公式與方程式綜合練習

本講義專為 **Microsoft Word 原生方程式編輯器** 設計，透過 **Pandoc** 轉換為 `.docx` 後，以下所有行內算式與獨立公式皆會轉為可雙擊編輯的 **Word 原生方程式物件（OMML）**。

> **Eva女神教學提醒**：點擊右側藍色按鈕「**⬇️ 下載 Word (.docx・Pandoc 原生方程式)**」，開啟 Word 後直接點選任何公式，上方即會顯示「方程式」工具列，可自由修改分子、分母、根號與上下標！

---

## 一、一元二次方程式與公式解

設一元二次方程式為 $ax^2 + bx + c = 0$（其中 $a \neq 0$）：

1. **十字交乘法範例**：解方程式 $x^2 - 5x + 6 = 0$，可因式分解為 $(x - 2)(x - 3) = 0$，得兩根 $x_1 = 2$ 或 $x_2 = 3$。
2. **判別式性質**：令 $\Delta = b^2 - 4ac$，當 $\Delta > 0$ 有兩相異實根；$\Delta = 0$ 有重根；$\Delta < 0$ 無實數解。
3. **一元二次方程式公式解**（分式與根號複合結構）：

$$x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}$$

4. **根與係數關係（韋達定理）**：若兩根為 $\alpha, \beta$，則 $\alpha + \beta = -\frac{b}{a}$ 且 $\alpha \times \beta = \frac{c}{a}$。

---

## 二、分式、根式與指數律化簡

- **分母有理化**：$\frac{1}{\sqrt{3} - \sqrt{2}} = \sqrt{3} + \sqrt{2}$
- **高次方根與分數指數**：$\sqrt[3]{8} = 2$，且 $a^{\frac{m}{n}} = \sqrt[n]{a^m}$（其中 $a > 0$）
- **雙重根號化簡**：

$$\sqrt{5 + 2\sqrt{6}} = \sqrt{3} + \sqrt{2}$$

---

## 三、數列級數總和與微積分定積分

1. **自然數平方和公式**（總和符號 $\sum$ 與分式）：

$$\sum_{k=1}^{n} k^2 = \frac{n(n + 1)(2n + 1)}{6}$$

2. **多項式定積分計算**（積分符號 $\int$ 與上下限）：

$$\int_{0}^{1} (3x^2 + 2x)\,dx = 2$$

3. **三角函數恆等式與圓面積**：$\sin^2\theta + \cos^2\theta = 1$，半徑為 $r$ 的圓面積 $A = \pi r^2$。

### 常見數學公式速查表

| 主題單元 | 公式名稱 | 標準數學方程式 | 備註條件 |
| :--- | :--- | :---: | :--- |
| 代數運算 | 平方差公式 | $a^2 - b^2 = (a + b)(a - b)$ | $a, b \in \mathbb{R}$ |
| 幾何距離 | 兩點距離公式 | $d = \sqrt{(x_2 - x_1)^2 + (y_2 - y_1)^2}$ | 平面直角座標 |
| 數列級數 | 等比級數和 | $S_n = \frac{a_1(1 - r^n)}{1 - r}$ | 公比 $r \neq 1$ |
| 機率統計 | 算術平均數 | $\mu = \frac{1}{n}\sum_{i=1}^{n} x_i$ | 樣本數 $n \geq 1$ |
"""

CHEM_SAMPLE = r"""# 水溶液酸鹼平衡與化學計量講義

本範例展示 **化學反應式、離子電荷上下標** 與 **平衡常數分式** 透過 Pandoc 轉換至 Word 方程式編輯器的效果。

---

## 一、水的自偶解離（$25^\circ\text{C}$）

1. 反應式：$2\text{H}_2\text{O} \rightleftharpoons \text{H}_3\text{O}^+ + \text{OH}^-$
2. 離子積常數：$K_w = [\text{H}^+] \times [\text{OH}^-] = 1.0 \times 10^{-14}$
3. 常見離子：硫酸根 $\text{SO}_4^{2-}$、碳酸氫根 $\text{HCO}_3^-$，中性時 $[\text{H}^+] = 1.0 \times 10^{-7}\text{ M}$ 且 $\text{pH} = 7.0$。

## 二、平衡常數與緩衝溶液公式

$$K_c = \frac{[\text{C}]^c [\text{D}]^d}{[\text{A}]^a [\text{B}]^b}$$

$$\text{pH} = \text{p}K_a + \log\left(\frac{[\text{A}^-]}{[\text{HA}]}\right)$$
"""

# =============================================================================
# 3. Unicode 上下標與 LaTeX 智慧分流引擎（供純文字排版與統計檢核）
# =============================================================================
SUPERSCRIPT_MAP = {
    "0": "⁰", "1": "¹", "2": "²", "3": "³", "4": "⁴",
    "5": "⁵", "6": "⁶", "7": "⁷", "8": "⁸", "9": "⁹",
    "+": "⁺", "-": "⁻", "−": "⁻", "=": "⁼", "(": "⁽", ")": "⁾",
    "n": "ⁿ", "i": "ⁱ", "a": "ᵃ", "b": "ᵇ", "c": "ᶜ", "d": "ᵈ",
    "e": "ᵉ", "f": "ᶠ", "g": "ᵍ", "h": "ʰ", "j": "ʲ", "k": "ᵏ",
    "l": "ˡ", "m": "ᵐ", "o": "ᵒ", "p": "ᵖ", "r": "ʳ", "s": "ˢ",
    "t": "ᵗ", "u": "ᵘ", "v": "ᵛ", "w": "ʷ", "x": "ˣ", "y": "ʸ", "z": "ᶻ",
    "°": "°",
}

SUBSCRIPT_MAP = {
    "0": "₀", "1": "₁", "2": "₂", "3": "₃", "4": "₄",
    "5": "₅", "6": "₆", "7": "₇", "8": "₈", "9": "₉",
    "+": "₊", "-": "₋", "−": "₋", "=": "₌", "(": "₍", ")": "₎",
    "a": "ₐ", "e": "ₑ", "h": "ₕ", "i": "ᵢ", "j": "ⱼ", "k": "ₖ",
    "l": "ₗ", "m": "ₘ", "n": "ₙ", "o": "ₒ", "p": "ₚ", "r": "ᵣ",
    "s": "ₛ", "t": "ₜ", "u": "ᵤ", "v": "ᵥ", "x": "ₓ",
}

UNICODE_DIGIT_NORMALIZE = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹₀₁₂₃₄₅₆₇₈₉", "01234567890123456789")

LATEX_SYMBOLS = [
    (r"\rightleftharpoons", "⇌"), (r"\leftrightarrow", "↔"), (r"\Leftrightarrow", "⇔"),
    (r"\longrightarrow", "→"), (r"\longleftarrow", "←"), (r"\rightarrow", "→"),
    (r"\leftarrow", "←"), (r"\Rightarrow", "⇒"), (r"\Leftarrow", "⇐"),
    (r"\uparrow", "↑"), (r"\downarrow", "↓"), (r"\to", "→"),
    (r"\times", "×"), (r"\div", "÷"), (r"\pm", "±"), (r"\mp", "∓"),
    (r"\cdot", "·"), (r"\ast", "∗"), (r"\leq", "≤"), (r"\le", "≤"),
    (r"\geq", "≥"), (r"\ge", "≥"), (r"\neq", "≠"), (r"\ne", "≠"),
    (r"\approx", "≈"), (r"\equiv", "≡"), (r"\propto", "∝"), (r"\sim", "∼"),
    (r"\infty", "∞"), (r"\degree", "°"), (r"\circ", "°"),
    (r"\partial", "∂"), (r"\nabla", "∇"), (r"\forall", "∀"), (r"\exists", "∃"),
    (r"\in", "∈"), (r"\notin", "∉"), (r"\subset", "⊂"), (r"\subseteq", "⊆"),
    (r"\cup", "∪"), (r"\cap", "∩"),
    (r"\mathbb{R}", "ℝ"), (r"\mathbb{Z}", "ℤ"), (r"\mathbb{N}", "ℕ"),
    (r"\mathbb{Q}", "ℚ"), (r"\mathbb{C}", "ℂ"),
    (r"\therefore", "∴"), (r"\because", "∵"), (r"\angle", "∠"),
    (r"\perp", "⊥"), (r"\parallel", "∥"), (r"\triangle", "△"),
    (r"\alpha", "α"), (r"\beta", "β"), (r"\gamma", "γ"), (r"\Gamma", "Γ"),
    (r"\delta", "δ"), (r"\Delta", "Δ"), (r"\varepsilon", "ε"), (r"\epsilon", "ε"),
    (r"\zeta", "ζ"), (r"\eta", "η"), (r"\theta", "θ"), (r"\Theta", "Θ"),
    (r"\iota", "ι"), (r"\kappa", "κ"), (r"\lambda", "λ"), (r"\Lambda", "Λ"),
    (r"\mu", "μ"), (r"\nu", "ν"), (r"\xi", "ξ"), (r"\Xi", "Ξ"),
    (r"\pi", "π"), (r"\Pi", "Π"), (r"\rho", "ρ"), (r"\sigma", "σ"),
    (r"\Sigma", "Σ"), (r"\tau", "τ"), (r"\upsilon", "υ"), (r"\varphi", "φ"),
    (r"\phi", "φ"), (r"\Phi", "Φ"), (r"\chi", "χ"), (r"\psi", "ψ"),
    (r"\Psi", "Ψ"), (r"\omega", "ω"), (r"\Omega", "Ω"),
    (r"\log", "log"), (r"\ln", "ln"), (r"\sin", "sin"), (r"\cos", "cos"),
    (r"\tan", "tan"), (r"\cot", "cot"), (r"\sec", "sec"), (r"\csc", "csc"),
    (r"\exp", "exp"), (r"\max", "max"), (r"\min", "min"),
]

COMPLEX_CMD_RE = re.compile(
    r"\\(frac|dfrac|tfrac|cfrac|int|iint|iiint|oint|sum|prod|lim|limsup|liminf|"
    r"begin|end|matrix|pmatrix|bmatrix|vmatrix|cases|binom|overset|underset|"
    r"stackrel|overbrace|underbrace|overline|underline|vec|hat|bar|tilde|dot|ddot)\b"
)


def is_complex_latex(latex: str) -> bool:
    """判斷 LaTeX 是否屬於需要結構化呈現的複雜公式（分式、積分、總和、高次方根等）。"""
    if COMPLEX_CMD_RE.search(latex):
        return True
    if re.search(r"\\(left|right)(?![a-zA-Z])", latex):
        return True
    if re.search(r"\\sqrt\s*\[", latex):
        return True
    if len(re.findall(r"\\sqrt", latex)) > 1:
        return True

    stripped = re.sub(r"\\(?:text|mathrm|mathbf|rm|ce)\{([^{}]*)\}", r"\1", latex)
    depth = 0
    max_depth = 0
    for idx, ch in enumerate(stripped):
        prev_ch = stripped[idx - 1] if idx > 0 else ""
        if ch == "{" and prev_ch != "\\":
            depth += 1
            max_depth = max(max_depth, depth)
        elif ch == "}" and prev_ch != "\\":
            depth = max(0, depth - 1)
    return max_depth >= 2


def to_unicode_script(content: str, script_type: str) -> str:
    """將上下標內容轉為 Unicode 上下標字元（供純文字排版）。"""
    mapping = SUPERSCRIPT_MAP if script_type == "sup" else SUBSCRIPT_MAP
    trimmed = content.strip()
    if not trimmed:
        return ""
    if script_type == "sup" and trimmed in ("°", r"\circ"):
        return "°"

    converted = []
    for ch in trimmed:
        if ch == " ":
            continue
        if ch in mapping:
            converted.append(mapping[ch])
        else:
            return f"^({trimmed})" if script_type == "sup" else f"_({trimmed})"
    return "".join(converted)


def convert_simple_latex_to_unicode(raw_latex: str) -> str:
    """將簡單數學與化學 LaTeX 轉為易讀的 Unicode 純文字表示法。"""
    out = raw_latex.strip()
    out = re.sub(r"\\[,;:!]", " ", out)
    out = re.sub(r"\\q?quad\b", "  ", out)

    prev = None
    while out != prev:
        prev = out
        out = re.sub(r"\\(?:text|mathrm|mathbf|textbf|rm|ce)\s*\{([^{}]*)\}", r"\1", out)

    out = re.sub(r"\^\s*\{\s*\\circ\s*\}", "°", out)
    out = re.sub(r"\^\s*\\circ\b", "°", out)

    def _sqrt_repl(match: re.Match) -> str:
        inner = match.group(1).strip()
        return f"√{inner}" if re.fullmatch(r"[a-zA-Z0-9.]+", inner) else f"√({inner})"

    out = re.sub(r"\\sqrt\s*\{([^{}]*)\}", _sqrt_repl, out)
    out = re.sub(r"\\sqrt\s+([a-zA-Z0-9])", r"√\1", out)

    for cmd, sym in LATEX_SYMBOLS:
        out = re.sub(re.escape(cmd) + r"(?![a-zA-Z])", sym, out)

    out = out.replace(r"\%", "%").replace(r"\$", "$").replace(r"\&", "&")

    # 解析上下標 ^ 與 _
    result = []
    i = 0
    n = len(out)
    while i < n:
        ch = out[i]
        if ch in ("^", "_") and i + 1 < n:
            s_type = "sup" if ch == "^" else "sub"
            next_i = i + 1
            while next_i < n and out[next_i] == " ":
                next_i += 1
            content = ""
            if next_i < n and out[next_i] == "{":
                depth = 1
                j = next_i + 1
                while j < n and depth > 0:
                    if out[j] == "{":
                        depth += 1
                    elif out[j] == "}":
                        depth -= 1
                    if depth > 0:
                        content += out[j]
                    j += 1
                i = j
            elif next_i < n:
                content = out[next_i]
                i = next_i + 1
            else:
                result.append(ch)
                i += 1
                continue

            if s_type == "sup" and content.strip() == "°":
                result.append("°")
            else:
                result.append(to_unicode_script(content.replace("{", "").replace("}", ""), s_type))
        elif ch in ("{", "}"):
            i += 1
        else:
            result.append(ch)
            i += 1

    return re.sub(r"\s{2,}", " ", "".join(result)).strip()


def analyze_and_convert_plain(markdown_text: str) -> dict:
    """
    分析 Markdown 中的簡單／進階公式數量，同時產出乾淨純文字排版（含 Unicode 上下標與 [公式] 標示），
    並執行數字完整性 100% 檢核。
    """
    stats = {
        "char_count": len(markdown_text),
        "simple_math": 0,
        "complex_math": 0,
    }

    if not markdown_text.strip():
        return {
            "plain": "",
            "split_markdown": "",
            "stats": stats,
            "integrity": {"intact": True, "total": 0, "missing": 0},
        }

    text = markdown_text.replace("\r\n", "\n").replace("\r", "\n")
    code_store = []

    # 先保護圍欄程式碼區塊
    def _save_code(match: re.Match) -> str:
        idx = len(code_store)
        code_store.append(match.group(0))
        return f"@@CODEBLOCK_{idx}@@"

    text = re.sub(r"```[\s\S]*?```", _save_code, text)

    # 轉換數學式（區塊與行內）
    def _replace_math(expr: str, is_block: bool, for_md_preview: bool) -> str:
        clean_expr = re.sub(r"\s*\n\s*", " ", expr).strip()
        if is_complex_latex(clean_expr):
            if not for_md_preview:
                stats["complex_math"] += 1
            if for_md_preview:
                if is_block:
                    return f'\n<div class="formula-block"><span class="formula-tag">[公式] </span>{clean_expr}</div>\n'
                return f'<span class="formula-inline"><span class="formula-tag">[公式] </span>{clean_expr}</span>'
            return f"[公式] {clean_expr}"
        else:
            if not for_md_preview:
                stats["simple_math"] += 1
            uni = convert_simple_latex_to_unicode(clean_expr)
            return f"\n{uni}\n" if is_block else uni

    def _run_math_pass(src: str, for_md_preview: bool) -> str:
        out = re.sub(r"\$\$([\s\S]+?)\$\$", lambda m: _replace_math(m.group(1), True, for_md_preview), src)
        out = re.sub(r"\\\[([\s\S]+?)\\\]", lambda m: _replace_math(m.group(1), True, for_md_preview), out)
        out = re.sub(r"\\\((.+?)\\\)", lambda m: _replace_math(m.group(1), False, for_md_preview), out)

        def _inline_dollar(m: re.Match) -> str:
            prefix, expr = m.group(1), m.group(2)
            if re.match(r"^\d[\d,.]*\s*[\u4e00-\u9fff]", expr):
                return m.group(0)
            return prefix + _replace_math(expr, False, for_md_preview)

        out = re.sub(r"(^|[^\\])\$(?!\s)([^$\n]+?)(?<!\s)\$", _inline_dollar, out)
        return out

    plain_work = _run_math_pass(text, for_md_preview=False)
    split_md_work = _run_math_pass(text, for_md_preview=True)

    # 還原程式碼區塊
    for idx, code in enumerate(code_store):
        plain_work = plain_work.replace(f"@@CODEBLOCK_{idx}@@", code.strip("`"))
        split_md_work = split_md_work.replace(f"@@CODEBLOCK_{idx}@@", code)

    # 清理純文字中的多餘 Markdown 符號（保留層級與所有數字）
    plain_lines = []
    for line in plain_work.split("\n"):
        stripped = line.strip()
        if re.fullmatch(r"(-{3,}|\*{3,}|_{3,})", stripped):
            plain_lines.append("────────────────────────────────")
            continue
        h_match = re.match(r"^(#{1,6})\s+(.+?)\s*#*$", stripped)
        if h_match:
            lvl = len(h_match.group(1))
            title = h_match.group(2)
            plain_lines.append(f"【{title}】" if lvl == 1 else title)
            continue
        if re.match(r"^\s*>\s?", line):
            line = "｜" + re.sub(r"^\s*>\s?", "", line)
        # 去除粗體、斜體、刪除線、行內反引號
        line = re.sub(r"\*\*\*([^*]+)\*\*\*", r"\1", line)
        line = re.sub(r"\*\*([^*]+)\*\*", r"\1", line)
        line = re.sub(r"\*([^*]+)\*", r"\1", line)
        line = re.sub(r"~~([^~]+)~~", r"\1", line)
        line = re.sub(r"`([^`\n]+)`", r"\1", line)
        plain_lines.append(line)

    plain_text = "\n".join(plain_lines)

    # 數字完整性檢核（將 Unicode 上下標數字標準化為 0-9 後比對多重集合）
    src_nums = re.findall(r"\d+", markdown_text.translate(UNICODE_DIGIT_NORMALIZE))
    out_nums = re.findall(r"\d+", plain_text.translate(UNICODE_DIGIT_NORMALIZE))
    out_counter = Counter(out_nums)
    missing = 0
    for num in src_nums:
        if out_counter[num] > 0:
            out_counter[num] -= 1
        else:
            missing += 1

    return {
        "plain": plain_text,
        "split_markdown": split_md_work,
        "stats": stats,
        "integrity": {
            "intact": missing == 0,
            "total": len(src_nums),
            "missing": missing,
        },
    }


# =============================================================================
# 4. Pandoc 核心轉換引擎（Markdown + LaTeX -> Word 原生 OMML .docx）
# =============================================================================
def get_pandoc_info() -> Tuple[Optional[str], str]:
    """檢查系統是否已安裝 Pandoc，並回傳執行檔路徑與版本資訊。"""
    pandoc_path = shutil.which("pandoc")
    if not pandoc_path:
        return None, "未偵測到 Pandoc"
    try:
        res = subprocess.run(
            [pandoc_path, "--version"],
            capture_output=True,
            text=True,
            check=True,
            timeout=10,
        )
        first_line = res.stdout.splitlines()[0] if res.stdout else "pandoc"
        return pandoc_path, first_line
    except Exception:
        return pandoc_path, "pandoc"


@st.cache_data(show_spinner=False)
def convert_markdown_to_docx_with_pandoc(markdown_text: str) -> Tuple[Optional[bytes], Optional[str]]:
    """
    呼叫 Pandoc 將 Markdown 與 LaTeX 數學式轉換為標準 Word (.docx) 檔案。
    Pandoc 會自動將 $...$ 與 $$...$$ 轉成 Microsoft Word 原生 OMML 方程式編輯器物件。
    使用 st.cache_data 快取轉換結果，避免切換預覽模式時重複呼叫系統指令。
    """
    pandoc_path = shutil.which("pandoc")
    if not pandoc_path:
        return (
            None,
            "找不到系統的 `pandoc` 執行檔！若佈署在 Streamlit Community Cloud，請確認 GitHub 專案根目錄已加入 `packages.txt`（內容僅需一行：`pandoc`）。",
        )

    # 預處理：確保獨立公式 $$...$$ 前後有空行，避免 Pandoc 將其黏在段落內影響置中顯示
    normalized = markdown_text.replace("\r\n", "\n").replace("\r", "\n")
    normalized = re.sub(r"([^\n])\n\$\$", r"\1\n\n$$", normalized)
    normalized = re.sub(r"\$\$\n([^\n])", r"$$\n\n\1", normalized)

    with tempfile.TemporaryDirectory() as tmpdir:
        input_md = os.path.join(tmpdir, "input.md")
        output_docx = os.path.join(tmpdir, "output.docx")

        with open(input_md, "w", encoding="utf-8") as f:
            f.write(normalized)

        # 啟用完整 Markdown + LaTeX 數學式 + GFM 表格 + 刪除線擴充語法
        input_format = (
            "markdown"
            "+tex_math_dollars"
            "+tex_math_single_backslash"
            "+pipe_tables"
            "+strikeout"
            "+fenced_code_blocks"
            "+backtick_code_blocks"
            "+hard_line_breaks"
        )

        cmd = [
            pandoc_path,
            input_md,
            "-f",
            input_format,
            "-t",
            "docx",
            "-o",
            output_docx,
            "--standalone",
            "--metadata",
            "author=Eva女神教學",
        ]

        try:
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=30,
            )
            if proc.returncode != 0:
                err_msg = proc.stderr.strip() or "Pandoc 轉換失敗，請檢查 Markdown 或 LaTeX 語法。"
                return None, f"Pandoc 錯誤：{err_msg}"

            with open(output_docx, "rb") as f:
                return f.read(), None
        except subprocess.TimeoutExpired:
            return None, "Pandoc 轉換逾時，請縮減單次轉換內容量後再試。"
        except Exception as exc:
            return None, f"轉換過程發生未預期錯誤：{exc}"


# =============================================================================
# 4.5 SymPy 數學公式驗算與 LaTeX 產生引擎（整合 requirements.txt 中的 sympy）
# =============================================================================
def compute_with_sympy(expr_input: str, operation: str) -> Tuple[Optional[str], Optional[str]]:
    """
    使用 SymPy 解析數學算式或方程式（支援 ^ 次方與省略乘號如 2x），
    執行化簡、因式分解、展開、解方程式、微分或積分，並回傳標準 LaTeX 字串。
    """
    if not SYMPY_AVAILABLE or sp is None:
        return None, "目前環境未安裝 `sympy`，請確認 `requirements.txt` 已加入 `sympy`。"

    cleaned = expr_input.strip()
    if not cleaned:
        return None, "請先輸入數學算式或方程式，例如：`x^2 - 5x + 6 = 0`。"

    transforms = standard_transformations + (
        implicit_multiplication_application,
        convert_xor,
    )
    x = sp.Symbol("x")
    local_dict = {"x": x, "y": sp.Symbol("y"), "z": sp.Symbol("z"), "pi": sp.pi, "e": sp.E}

    try:
        if "=" in cleaned:
            lhs_str, rhs_str = cleaned.split("=", 1)
            lhs = parse_expr(lhs_str.strip(), local_dict=local_dict, transformations=transforms)
            rhs = parse_expr(rhs_str.strip(), local_dict=local_dict, transformations=transforms)
            eq = sp.Eq(lhs, rhs)
            if operation == "解方程式 (solve)":
                sols = sp.solve(eq, x)
                if not sols:
                    return None, "此方程式對變數 x 無解或無法解析。"
                sol_latex = ",\\; ".join([sp.latex(s) for s in sols])
                return f"{sp.latex(eq)} \\implies x = {sol_latex}", None
            # 其他運算先移項為 lhs - rhs
            expr = lhs - rhs
        else:
            expr = parse_expr(cleaned, local_dict=local_dict, transformations=transforms)

        if operation == "化簡 (simplify)":
            res = sp.simplify(expr)
            return f"{sp.latex(expr)} = {sp.latex(res)}", None
        if operation == "因式分解 (factor)":
            res = sp.factor(expr)
            return f"{sp.latex(expr)} = {sp.latex(res)}", None
        if operation == "多項式展開 (expand)":
            res = sp.expand(expr)
            return f"{sp.latex(expr)} = {sp.latex(res)}", None
        if operation == "解方程式 (solve)":
            sols = sp.solve(sp.Eq(expr, 0), x)
            if not sols:
                return None, "此方程式對變數 x 無解或無法解析。"
            sol_latex = ",\\; ".join([sp.latex(s) for s in sols])
            return f"{sp.latex(expr)} = 0 \\implies x = {sol_latex}", None
        if operation == "對 x 微分 (diff)":
            res = sp.diff(expr, x)
            return f"\\frac{{d}}{{dx}}\\left({sp.latex(expr)}\\right) = {sp.latex(res)}", None
        if operation == "對 x 不定積分 (integrate)":
            res = sp.integrate(expr, x)
            return f"\\int \\left({sp.latex(expr)}\\right)\\,dx = {sp.latex(res)} + C", None

        return sp.latex(expr), None
    except Exception as exc:
        return None, f"SymPy 解析失敗，請檢查語法是否正確（詳情：{exc}）"


# =============================================================================
# 5. Session State 初始化與按鈕回呼函式
# =============================================================================
if "md_input" not in st.session_state:
    st.session_state.md_input = MATH_SAMPLE

if "last_uploaded_key" not in st.session_state:
    st.session_state.last_uploaded_key = None

if "sympy_generated_latex" not in st.session_state:
    st.session_state.sympy_generated_latex = ""


def load_math_sample():
    st.session_state.md_input = MATH_SAMPLE


def load_chem_sample():
    st.session_state.md_input = CHEM_SAMPLE


def clear_content():
    st.session_state.md_input = ""


def insert_sympy_latex_to_editor():
    """將 SymPy 產生的 LaTeX 獨立公式插入左側 Markdown 輸入區尾端。"""
    latex_str = st.session_state.get("sympy_generated_latex", "").strip()
    if latex_str:
        prefix = "\n\n" if st.session_state.md_input.strip() else ""
        st.session_state.md_input = f"{st.session_state.md_input}{prefix}$${latex_str}$$\n"


# =============================================================================
# 6. 介面渲染：頂部標題列與快捷操作按鈕
# =============================================================================
pandoc_exec, pandoc_ver = get_pandoc_info()

st.markdown(
    f"""
    <div class="hero-header">
      <div class="hero-title-row">
        <span style="font-size:1.6rem;">📝</span>
        <h1 class="hero-title">Markdown 轉 Word 工具（支援數學・化學公式）</h1>
        <span class="eva-badge">Eva女神教學</span>
        <span style="margin-left:auto;font-size:0.78rem;color:#0f766e;background:#f0fdfa;border:1px solid #99f6e4;padding:3px 10px;border-radius:999px;">
          引擎狀態：{pandoc_ver} ｜ SymPy {SYMPY_VERSION}
        </span>
      </div>
      <p class="hero-subtitle">
        透過 Pandoc 將 LaTeX 公式直接轉為 Microsoft Word 原生方程式編輯器（OMML），內建 SymPy 數學驗算與數字 100% 完整性檢核
      </p>
    </div>
    """,
    unsafe_allow_html=True,
)

# 頂部操作按鈕列
top_c1, top_c2, top_c3, top_c4 = st.columns([2.4, 1.3, 1.2, 1.0])

with top_c1:
    uploaded_file = st.file_uploader(
        "📂 上傳或拖曳 .md / .txt 檔案",
        type=["md", "txt", "markdown"],
        label_visibility="collapsed",
        help="支援 UTF-8 編碼的 .md 與 .txt 檔案",
    )
    if uploaded_file is not None:
        file_key = f"{uploaded_file.name}_{uploaded_file.size}"
        if st.session_state.last_uploaded_key != file_key:
            try:
                content = uploaded_file.getvalue().decode("utf-8")
            except UnicodeDecodeError:
                content = uploaded_file.getvalue().decode("utf-8-sig", errors="replace")
            st.session_state.md_input = content
            st.session_state.last_uploaded_key = file_key
            st.toast(f"已載入檔案：{uploaded_file.name}", icon="📄")

with top_c2:
    st.button("✨ 載入數學算式範例", on_click=load_math_sample, use_container_width=True)

with top_c3:
    st.button("🧪 載入化學範例", on_click=load_chem_sample, use_container_width=True)

with top_c4:
    st.button("🗑️ 清空內容", on_click=clear_content, use_container_width=True)

# 若系統尚未安裝 Pandoc，於上方顯示友善佈署提醒
if not pandoc_exec:
    st.warning(
        "⚠️ 目前執行環境尚未偵測到 `pandoc`。\n\n"
        "- 若您佈署於 **Streamlit Community Cloud**，請在 GitHub 專案根目錄新增 `packages.txt`，內容僅需一行：`pandoc`。\n"
        "- 若在 **本機電腦** 執行，請先安裝 Pandoc（https://pandoc.org/installing.html）後重啟終端機。"
    )

# SymPy 數學公式驗算與 LaTeX 產生器（可展開使用）
with st.expander("🧮 SymPy 數學公式驗算與 LaTeX 產生器（輸入算式即可自動計算並插入 Markdown）", expanded=False):
    sp_c1, sp_c2, sp_c3 = st.columns([2.2, 1.3, 1.1])
    with sp_c1:
        sympy_expr = st.text_input(
            "輸入算式或方程式（支援 ^ 與省略乘號）",
            value="x^2 - 5x + 6 = 0",
            help="範例：x^2 - 5x + 6 = 0、(x + 2)^3、3x^2 + 2x",
        )
    with sp_c2:
        sympy_op = st.selectbox(
            "選擇運算方式",
            options=[
                "解方程式 (solve)",
                "因式分解 (factor)",
                "多項式展開 (expand)",
                "化簡 (simplify)",
                "對 x 微分 (diff)",
                "對 x 不定積分 (integrate)",
            ],
        )
    with sp_c3:
        st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
        run_sympy = st.button("⚡ 計算並產生 LaTeX", use_container_width=True)

    if run_sympy:
        latex_res, err_res = compute_with_sympy(sympy_expr, sympy_op)
        if err_res:
            st.error(err_res)
            st.session_state.sympy_generated_latex = ""
        elif latex_res:
            st.session_state.sympy_generated_latex = latex_res

    if st.session_state.sympy_generated_latex:
        res_c1, res_c2 = st.columns([2.6, 1.0])
        with res_c1:
            st.latex(st.session_state.sympy_generated_latex)
            st.code(f"$${st.session_state.sympy_generated_latex}$$", language="latex")
        with res_c2:
            st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)
            st.button(
                "➕ 插入到左側 Markdown",
                on_click=insert_sympy_latex_to_editor,
                type="primary",
                use_container_width=True,
            )

# =============================================================================
# 7. 主體左右雙欄配置：左側 Markdown 輸入｜右側即時預覽與 Pandoc 下載
# =============================================================================
left_col, right_col = st.columns(2, gap="large")

with left_col:
    st.markdown('<div class="card-title">Markdown 輸入</div>', unsafe_allow_html=True)
    md_content = st.text_area(
        "Markdown 輸入框",
        key="md_input",
        height=560,
        label_visibility="collapsed",
        placeholder="請在此輸入或貼上 Markdown 內容（支援 $行內公式$ 與 $$獨立公式$$），或於上方上傳 .md / .txt 檔案...",
    )

# 即時分析與純文字轉換
analysis = analyze_and_convert_plain(md_content)

with right_col:
    header_r1, header_r2 = st.columns([1.1, 1.5])
    with header_r1:
        st.markdown('<div class="card-title">即時預覽</div>', unsafe_allow_html=True)
    with header_r2:
        preview_mode = st.radio(
            "預覽模式",
            options=["方程式編輯器預覽", "文字分流預覽"],
            horizontal=True,
            label_visibility="collapsed",
        )

    # Word 下載與純文字匯出按鈕列
    dl_c1, dl_c2 = st.columns([1.6, 1.0])
    today_str = datetime.now().strftime("%Y-%m-%d")

    with dl_c1:
        if md_content.strip():
            docx_bytes, docx_err = convert_markdown_to_docx_with_pandoc(md_content)
            if docx_bytes:
                st.download_button(
                    label="⬇️ 下載 Word (.docx・Pandoc 原生方程式)",
                    data=docx_bytes,
                    file_name=f"Eva女神教學_數學方程式講義_{today_str}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    use_container_width=True,
                )
            else:
                st.button(
                    "⬇️ 下載 Word (.docx・Pandoc 原生方程式)",
                    disabled=True,
                    use_container_width=True,
                )
                if docx_err:
                    st.error(docx_err)
        else:
            st.button(
                "⬇️ 下載 Word (.docx・Pandoc 原生方程式)",
                disabled=True,
                use_container_width=True,
            )

    with dl_c2:
        st.download_button(
            label="📝 下載純文字排版 (.txt)",
            data=analysis["plain"].encode("utf-8"),
            file_name=f"Eva女神教學_純文字排版_{today_str}.txt",
            mime="text/plain; charset=utf-8",
            disabled=not bool(md_content.strip()),
            use_container_width=True,
        )

    # 模擬 Word 紙張預覽區
    with st.container(border=True, height=500):
        if not md_content.strip():
            st.info("尚未輸入內容，請在左側貼上 Markdown 或點擊上方「✨ 載入數學算式範例」。")
        elif preview_mode == "方程式編輯器預覽":
            # Streamlit 原生支援 KaTeX 渲染 Markdown 與 LaTeX ($...$ 與 $$...$$)
            st.markdown(md_content)
        else:
            st.markdown(analysis["split_markdown"], unsafe_allow_html=True)

    # 可展開的純文字一鍵複製區（方便直接複製到任何編輯器）
    with st.expander("📋 查看並一鍵複製純文字排版（含 Unicode 上下標）"):
        st.code(analysis["plain"] or "（無內容）", language="text")

# =============================================================================
# 8. 底部狀態列與數字完整性檢核
# =============================================================================
stats = analysis["stats"]
integrity = analysis["integrity"]

if integrity["intact"]:
    badge_html = (
        f'<span class="badge-ok">🟢 數字完整性檢核：100% 保留（共 {integrity["total"]} 組數字）</span>'
    )
else:
    badge_html = (
        f'<span class="badge-warn">🟡 數字完整性檢核：偵測到 {integrity["missing"]} 組差異（共 {integrity["total"]} 組）</span>'
    )

st.markdown(
    f"""
    <div class="status-bar">
      <div>
        原文字符數：<strong>{stats["char_count"]:,}</strong> &nbsp;｜&nbsp;
        行內／簡單方程式：<strong style="color:#0f766e;">{stats["simple_math"]}</strong> 個 &nbsp;｜&nbsp;
        進階結構方程式：<strong style="color:#0284c7;">{stats["complex_math"]}</strong> 個
      </div>
      <div>{badge_html}</div>
    </div>
    <div class="footer-note">
      製作與教學應用：<strong>Eva女神教學</strong>｜Powered by Streamlit、SymPy &amp; Pandoc 原生 OMML 方程式引擎
    </div>
    """,
    unsafe_allow_html=True,
)