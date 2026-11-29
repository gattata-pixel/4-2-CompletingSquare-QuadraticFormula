import os
import random
import re
import shutil
import subprocess
import tempfile

import streamlit as st
import sympy as sp
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

x = sp.symbols("x")
QUESTION_TYPES = ["平方根概念解方程式", "配成完全平方式", "配方法（二次項係數為1）",
                  "配方法（二次項係數不為1）", "公式解", "判別式判斷解的情形", "判別式求參數"]
m = sp.symbols("m", real=True)
UNIT_TITLE = "配方法與公式解"


def math_inline(value):
    return r"\(" + str(value) + r"\)"


def render_math_markdown(text):
    """僅於網頁呈現時轉成 Streamlit 支援的公式分隔符，不改動 Word 來源。"""
    text = re.sub(r"\\\[(.*?)\\\]", lambda match: "$$" + match.group(1) + "$$",
                  text, flags=re.DOTALL)
    text = re.sub(r"\\\((.*?)\\\)", lambda match: "$" + match.group(1) + "$",
                  text, flags=re.DOTALL)
    st.markdown(text)


def signed_sum(parts):
    """保留原題各項，不讓符號運算先行合併同類項。"""
    result = ""
    for coefficient, suffix in parts:
        if coefficient == 0:
            continue
        magnitude = abs(coefficient)
        term = ("" if magnitude == 1 and suffix else str(magnitude)) + suffix
        if not result:
            result = ("-" if coefficient < 0 else "") + term
        else:
            result += (" - " if coefficient < 0 else " + ") + term
    return result or "0"


def linear(a, b):
    return signed_sum([(a, "x"), (b, "")])


def roots_of(a, b, c):
    """只求實數解；全程使用精確數值，避免浮點誤差。"""
    a, b, c = map(sp.sympify, (a, b, c))
    delta = sp.expand(b*b - 4*a*c)
    if delta < 0:
        return [], delta
    roots = [sp.simplify((-b-sp.sqrt(delta))/(2*a)),
             sp.simplify((-b+sp.sqrt(delta))/(2*a))]
    return list(dict.fromkeys(roots)), delta


def root_answer(roots):
    if not roots:
        return r"\text{無實數解}"
    result = r"\quad\text{或}\quad ".join("x="+sp.latex(r) for r in roots)
    return result + (r"\quad\text{（重根）}" if len(roots) == 1 else "")


def make_question(kind, bound):
    if kind not in QUESTION_TYPES or bound < 2:
        raise ValueError("不支援的題型或數值範圍")
    nz = lambda: random.choice([i for i in range(-bound, bound+1) if i])
    tex = sp.latex
    a, b, c = sp.Integer(nz()), sp.Integer(nz()), sp.Integer(random.randint(-bound,bound))
    prompt = ""
    lines = []
    roots = None
    delta = None
    if kind == "配成完全平方式":
        p = sp.Rational(nz(),random.randint(1,5))
        h = p/2
        expression = x*x + p*x
        latex = tex(expression) + r" + \underline{\qquad} = \left(" + tex(x+h) + r"\right)^2"
        prompt = "在空格填入適當的數，使等式成立："
        answer = h*h
        answer_latex = tex(answer)
        lines = ["取一次項係數的一半，再平方。",
                 math_inline(r"p="+tex(p)+r",\quad \frac{p}{2}="+tex(h)),
                 math_inline(r"\left(\frac{p}{2}\right)^2="+tex(answer)),
                 math_inline(tex(expression)+"+"+tex(answer)+r"=\left("+tex(x+h)+r"\right)^2")]
    elif kind == "判別式求參數":
        # a、k 都取正數，使不等式方向固定且不產生退化方程式。
        a = sp.Integer(random.randint(1,bound))
        k = sp.Integer(random.randint(1,bound))
        condition = random.choice(["有重根", "有兩個相異實數解", "無實數解"])
        expression = a*x*x+b*x+k*m+c
        latex = tex(expression)+"=0"
        threshold = sp.simplify((b*b-4*a*c)/(4*a*k))
        delta = sp.expand(b*b-4*a*(k*m+c))
        op = {"有重根":"=", "有兩個相異實數解":">", "無實數解":"<"}[condition]
        mop = {"有重根":"=", "有兩個相異實數解":"<", "無實數解":">"}[condition]
        prompt = "已知下列關於 "+math_inline("x")+" 的一元二次方程式"+condition+"，求 "+math_inline("m")+" 的值或範圍："
        answer = {"=":sp.Eq, "<":sp.Lt, ">":sp.Gt}[mop](m,threshold)
        answer_latex = "m"+mop+tex(threshold)
        lines = ["依解的情形設定判別式的條件，再解出參數。",
                 math_inline("a="+tex(a)+r",\ b="+tex(b)+r",\ c="+tex(k*m+c)),
                 math_inline(r"\Delta=b^2-4ac="+tex(b*b)+"-4("+tex(a)+r")\left("+tex(k*m+c)+r"\right)="+tex(delta)),
                 math_inline(tex(delta)+op+"0"), math_inline(answer_latex)]
    else:
        if kind == "平方根概念解方程式":
            q = sp.Integer(random.randint(-bound,bound))
            left = a*x+b
            latex = r"\left("+tex(left)+r"\right)^2="+tex(q)
            expression = sp.expand(left**2-q)
            aa, bb, cc = expression.coeff(x,2), expression.coeff(x), expression.subs(x,0)
            roots, delta = roots_of(aa,bb,cc)
            lines = ["在實數範圍內，平方不可能是負數；右邊為正數時須同時考慮正、負平方根。"]
            if q >= 0:
                lines.append(math_inline(tex(left)+(r"=\pm\sqrt{"+tex(q)+"}" if q>0 else "=0")))
            else:
                lines.append("右邊為負數，因此無實數解。")
            prompt = "利用平方根概念，解下列方程式（限實數範圍）："
        else:
            if kind == "配方法（二次項係數為1）":
                a = sp.Integer(1)
            elif kind == "配方法（二次項係數不為1）":
                a = sp.Integer(random.choice([i for i in range(-bound,bound+1) if abs(i)>=2]))
            # 特別抽取一部分重根題；其餘題可出現兩根或無實數解。
            if random.randrange(5) == 0:
                a = abs(a)
                h = sp.Integer(random.randint(-max(1,bound//2), max(1,bound//2)))
                b, c = 2*a*h, a*h*h
            expression = a*x*x+b*x+c
            roots, delta = roots_of(a,b,c)
            latex = tex(expression)+"=0"
            if kind.startswith("配方法"):
                prompt = "利用配方法，解下列方程式（限實數範圍）："
                p, r = b/a, -c/a
                h, q = p/2, sp.simplify(r+(p/2)**2)
                lines = ["先使二次項係數為 1，移項後，等號兩邊同加一次項係數一半的平方。"]
                if a != 1:
                    lines.append("等號兩邊同除以 "+math_inline(tex(a))+"。")
                lines += [math_inline(tex(x*x+p*x)+"="+tex(r)),
                          math_inline(tex(x*x+p*x)+r"+\left("+tex(h)+r"\right)^2="+tex(r)+r"+\left("+tex(h)+r"\right)^2"),
                          math_inline(r"\left("+tex(x+h)+r"\right)^2="+tex(q))]
                if q >= 0:
                    lines.append(math_inline(tex(x+h)+(r"=\pm\sqrt{"+tex(q)+"}" if q>0 else "=0")))
                else:
                    lines.append("平方不可能是負數，因此無實數解。")
            else:
                lines = ["先辨認一般式中的係數，注意負號。",
                         math_inline("a="+tex(a)+r",\ b="+tex(b)+r",\ c="+tex(c)),
                         math_inline(r"\Delta=b^2-4ac=("+tex(b)+")^2-4("+tex(a)+")("+tex(c)+")="+tex(delta))]
                if kind == "公式解":
                    prompt = "利用公式解，解下列方程式（限實數範圍）："
                    if delta >= 0:
                        lines += [math_inline(r"x=\frac{-b\pm\sqrt{b^2-4ac}}{2a}"),
                                  math_inline(r"x=\frac{-("+tex(b)+r")\pm\sqrt{"+tex(delta)+"}}{2("+tex(a)+")}")]
                    else:
                        lines.append("判別式小於 0，因此無實數解，不在實數範圍內開負數的平方根。")
                else:
                    prompt = "利用判別式，判斷下列方程式實數解的情形（不必求根）："
        if kind == "判別式判斷解的情形":
            answer = "有兩個相異實數解" if delta>0 else "有重根（一個實數解）" if delta==0 else "無實數解"
            answer_latex = r"\text{"+answer+"}"
            lines.append(math_inline(r"\Delta"+(">" if delta>0 else "=" if delta==0 else "<")+"0"))
        else:
            answer = tuple(roots)
            answer_latex = root_answer(roots)
        lines.append(math_inline(answer_latex))
    question_text = prompt + math_inline(latex)
    # 方程式解題使用逐行等價變形，不把不同方程式誤串成一條等號鏈。
    return {"kind":kind, "question_text":question_text, "expr_latex":latex,
            "answer_latex":answer_latex, "steps":"\n\n".join(lines),
            "expression":expression, "value":None, "answer":answer,
            "roots":roots, "discriminant":delta}


def generate_questions(n, question_type, max_coefficient):
    """單次試卷避免相同題幹；混合模式輪流覆蓋各類型。"""
    if not 1 <= n <= 50 or max_coefficient < 2:
        raise ValueError("題數須為 1～50，係數上限須至少為 2。")
    if question_type not in ["混合題型"] + QUESTION_TYPES:
        raise ValueError("不支援的題型")
    questions, used = [], set()
    cycle = random.sample(QUESTION_TYPES,len(QUESTION_TYPES))
    for _ in range(n*200):
        if len(questions) >= n:
            break
        kind = cycle[len(questions)%len(cycle)] if question_type == "混合題型" else question_type
        item = make_question(kind,max_coefficient)
        key = item["question_text"]
        if key in used:
            continue
        used.add(key)
        questions.append(item)
    return questions


def build_exam_markdown(items):
    header = "# 配方法與公式解練習\n\n班級：＿＿＿＿＿＿ 姓名：＿＿＿＿＿＿ 座號：＿＿＿＿\n\n"
    return header + "\n\n".join(f"{i}. {item['question_text']}" for i,item in enumerate(items,1)) + "\n"


def build_answer_markdown(items):
    blocks = []
    for i,item in enumerate(items,1):
        blocks.append(f"{i}. {item['question_text']}\n\n   詳解：{item['steps'].replace(chr(10)+chr(10), chr(10)+chr(10)+'   ')}\n\n   答案：{math_inline(item['answer_latex'])}")
    return "# 配方法與公式解練習 — 參考答案與詳解\n\n" + "\n\n".join(blocks) + "\n"


def find_pandoc():
    executable = shutil.which("pandoc")
    if executable:
        return executable
    try:
        import pypandoc
        return pypandoc.get_pandoc_path()
    except (ImportError, OSError):
        return None

def apply_exam_layout(docx_path, header_paras=2, blank_lines=4):
    """
    微調試卷 Word 排版：
    1. 前 header_paras 段（標題 + 班級姓名座號）維持單欄
    2. 題目區改為接續本頁的雙欄排版
    3. 每道題目後方插入 blank_lines 個空行 (Enter)
    """
    doc = Document(docx_path)

    # 1. 在「班級姓名座號」段落結束第一節（單欄）
    if len(doc.paragraphs) > header_paras:
        p_header_end = doc.paragraphs[header_paras - 1]
        pPr = p_header_end._p.get_or_add_pPr()
        sectPr_1 = OxmlElement("w:sectPr")
        cols_1 = OxmlElement("w:cols")
        cols_1.set(qn("w:num"), "1")
        sectPr_1.append(cols_1)
        pPr.append(sectPr_1)

    # 2. 設定第二節（題目區）為「接續本頁」且「雙欄」
    sectPr_2 = doc.sections[-1]._sectPr
    sect_type = sectPr_2.find(qn("w:type"))
    if sect_type is None:
        sect_type = OxmlElement("w:type")
        sectPr_2.append(sect_type)
    sect_type.set(qn("w:val"), "continuous")

    cols_2 = sectPr_2.find(qn("w:cols"))
    if cols_2 is None:
        cols_2 = OxmlElement("w:cols")
        sectPr_2.append(cols_2)
    cols_2.set(qn("w:num"), "2")
    cols_2.set(qn("w:space"), "425")

    # 3. 每道題目後方插入 4 個 Enter（空段落）
    question_paras = list(doc.paragraphs[header_paras:])
    for p in question_paras:
        for _ in range(blank_lines):
            p._p.addnext(OxmlElement("w:p"))

    doc.save(docx_path)


@st.cache_data(show_spinner=False)
def markdown_to_docx(md_text, is_exam=False):
    """寫入暫存檔 → 呼叫 Pandoc →（若為試卷則套用雙欄與空行）→ 讀回 docx 位元組。"""
    executable = find_pandoc()
    if not executable:
        st.error("Word 匯出需要 Pandoc；可安裝 pypandoc_binary 或使用系統 Pandoc。")
        return None
    try:
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "doc.md")
            out = os.path.join(tmp, "doc.docx")

            with open(src, "w", encoding="utf-8") as f:
                f.write(md_text)

            subprocess.run(
                [executable, "--from=markdown+tex_math_single_backslash", src, "-o", out],
                check=True,
                capture_output=True,
                text=True,
            )

            if is_exam:
                apply_exam_layout(out, header_paras=2, blank_lines=4)

            # Word「中等」邊界：上下 1 英吋、左右 0.75 英吋。
            # 在試卷分節完成後套用，確保標題區、雙欄題目區與詳解皆一致。
            from docx.shared import Inches
            doc = Document(out)
            for section in doc.sections:
                section.top_margin = Inches(1)
                section.bottom_margin = Inches(1)
                section.left_margin = Inches(0.75)
                section.right_margin = Inches(0.75)
            doc.save(out)

            with open(out, "rb") as f:
                return f.read()

    except FileNotFoundError:
        st.error("找不到 Pandoc，請確認環境已安裝 Pandoc。")
        return None
    except subprocess.CalledProcessError as e:
        st.error("Word 匯出失敗，請確認 Pandoc 可正常執行後重試。")
        return None



def render_app():
    st.set_page_config(page_title="配方法與公式解出題機", page_icon="🧮", layout="wide")
    st.info(
        "📱 **找不到題目設定？** 手機或窄螢幕請先點網頁左上角的「»」（展開側邊欄）。\n\n"
        "展開後，選擇題目類型、題目數量與數值範圍，再按「🎲 產生題目」。"
        "電腦版若已看到左側「⚙️ 題目設定」，可直接操作。\n\n"
        "💡 調整設定後，請再按一次「產生題目」，才會更新題目；"
        "Word 匯出按鈕位於題目預覽下方。"
    )
    st.title("🧮 配方法與公式解出題機")
    st.write("115 學年度・康軒國中數學第三冊・4-2 配方法與公式解")
    st.caption("已核對教材資料庫。依單元觀念隨機產生原創練習題，非教材原題逐字重製；範圍含平方根解法、完全平方式、配方法、公式解與判別式；不含下一節的情境應用問題，僅討論實數解。")
    st.sidebar.header("⚙️ 題目設定")
    question_type = st.sidebar.selectbox("題目類型", ["混合題型"] + QUESTION_TYPES)
    num_questions = st.sidebar.number_input("題目數量", min_value=5, max_value=50, value=10, step=5)
    max_coefficient = st.sidebar.selectbox("隨機取值範圍上限", [5,9,12,15], index=1)
    st.sidebar.caption("分數配方題的分母取 1～5；重根題由完全平方展開，係數與答案可能超過取值上限。每次試卷避免相同題幹，再次產生時不保證與前一份完全不同。")
    if st.sidebar.button("🎲 產生題目",type="primary",use_container_width=True):
        new_questions = generate_questions(int(num_questions), question_type, int(max_coefficient))
        if len(new_questions) < num_questions:
            st.warning(f"目前產生 {len(new_questions)} 題不重複題目，可調大數值範圍或改用混合題型。")
        st.session_state["quadratic_questions"] = new_questions
        st.session_state["quadratic_exam_md"] = build_exam_markdown(new_questions)
        st.session_state["quadratic_answer_md"] = build_answer_markdown(new_questions)
    if "quadratic_questions" not in st.session_state:
        st.info("請從左側設定題目條件，按下「產生題目」開始使用。")
        return
    items = st.session_state["quadratic_questions"]
    st.subheader("📝 題目預覽")
    if not items:
        st.warning("目前沒有題目，請重新產生。")
        return
    for i,item in enumerate(items,1):
        with st.container(border=True):
            st.markdown(f"**第 {i} 題・{item['kind']}**")
            render_math_markdown(item["question_text"])
            with st.expander("查看答案與解題步驟"):
                st.markdown("**答案：**")
                st.latex(item["answer_latex"])
                render_math_markdown(item["steps"])
    st.divider()
    st.subheader("📄 匯出 Word")
    if not find_pandoc():
        st.warning("目前未安裝 Pandoc，仍可產生及預覽題目；安裝 pypandoc_binary 後即可匯出 Word。")
        return
    col1,col2 = st.columns(2)
    with col1:
        exam_docx = markdown_to_docx(st.session_state["quadratic_exam_md"],is_exam=True)
        if exam_docx:
            st.download_button("匯出 Word 試卷（雙欄）",exam_docx,"配方法與公式解試卷.docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",use_container_width=True)
    with col2:
        answer_docx = markdown_to_docx(st.session_state["quadratic_answer_md"],is_exam=False)
        if answer_docx:
            st.download_button("匯出 Word 答案與詳解",answer_docx,"配方法與公式解答案與詳解.docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",use_container_width=True)


def main():
    render_app()
    st.divider()
    st.caption("© Yuan的康軒國中數學教室")


if __name__ == "__main__":
    main()
