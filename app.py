# -*- coding: utf-8 -*-
# Formula Recognition Tool - Streamlit Web App
# Run: streamlit run app.py

import streamlit as st
import os
import io
from pathlib import Path
from PIL import Image


# ============================================================
#  第一部分：OCR引擎
# ============================================================

def detect_ocr_engine():
    """检测可用的OCR引擎"""
    try:
        import pix2tex
        return "pix2tex"
    except ImportError:
        pass
    try:
        import rapid_latex_ocr
        return "rapid_latex_ocr"
    except ImportError:
        pass
    return None


@st.cache_resource(show_spinner="正在加载AI模型（首次约1-2分钟）...")
def load_pix2tex_model():
    from pix2tex.cli import LatexOCR
    return LatexOCR()


@st.cache_resource(show_spinner="正在加载AI模型...")
def load_rapid_model():
    from rapid_latex_ocr import LatexOCR
    return LatexOCR()


def recognize_with_pix2tex(image):
    model = load_pix2tex_model()
    img = image.convert("RGB")
    latex = model(img)
    return clean_latex(latex)


def recognize_with_rapid(image):
    model = load_rapid_model()
    img = image.convert("RGB")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    result, elapse = model(buf.getvalue())
    return clean_latex(result)


def recognize_formula(image, engine_name):
    if engine_name == "pix2tex":
        return recognize_with_pix2tex(image)
    elif engine_name == "rapid_latex_ocr":
        return recognize_with_rapid(image)
    else:
        raise ImportError("No OCR engine found")


def clean_latex(latex):
    if latex is None:
        return ""
    latex = str(latex).strip()
    for wrapper in ["$$", "$"]:
        if latex.startswith(wrapper) and latex.endswith(wrapper):
            latex = latex[len(wrapper):-len(wrapper)].strip()
    return latex


# ============================================================
#  第二部分：LaTeX 转 Word
# ============================================================

def fix_nary_limits(omml_element):
    """
    修复OMML中n-ary运算符（求和、乘积、积分等）的上下标位置
    将 limLoc 设为 undOvr（上下方）而不是 subSup（右侧）
    """
    from lxml import etree

    OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"

    for nary_pr in omml_element.iter("{" + OMML_NS + "}naryPr"):
        lim_loc = nary_pr.find("{" + OMML_NS + "}limLoc")
        if lim_loc is None:
            lim_loc = etree.SubElement(nary_pr, "{" + OMML_NS + "}limLoc")
        lim_loc.set("{" + OMML_NS + "}val", "undOvr")

    return omml_element


def latex_to_word(latex_formulas, include_source=False):
    """将LaTeX公式列表转换为Word文档字节流"""
    import latex2mathml.converter
    from lxml import etree
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn

    doc = Document()

    style = doc.styles["Normal"]
    style.font.size = Pt(12)
    style.font.name = "Times New Roman"
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "SimSun")

    doc.add_heading("Formula Document", level=1)

    xslt_transform = load_xslt_transform()

    for idx, latex in enumerate(latex_formulas, 1):
        latex = latex.strip()
        if not latex:
            continue

        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        success = False

        # 方案A：OMML可编辑公式
        if xslt_transform is not None:
            try:
                mathml_str = latex2mathml.converter.convert(latex)
                mathml_tree = etree.fromstring(mathml_str.encode("utf-8"))
                omml_tree = xslt_transform(mathml_tree)
                omml_element = omml_tree.getroot()
                omml_element = fix_nary_limits(omml_element)
                para._element.append(omml_element)
                run = para.add_run("    (" + str(idx) + ")")
                run.font.size = Pt(12)
                success = True
            except Exception:
                pass

        # 方案B：图片形式
        if not success:
            try:
                img_bytes = render_latex_to_image(latex)
                if img_bytes:
                    run = para.add_run()
                    run.add_picture(io.BytesIO(img_bytes), width=Inches(4))
                    num_para = doc.add_paragraph()
                    num_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    num_run = num_para.add_run("(" + str(idx) + ")")
                    num_run.font.size = Pt(12)
                    success = True
            except Exception:
                pass

        # 方案C：纯文本
        if not success:
            run = para.add_run("[Formula " + str(idx) + "] " + latex)
            run.font.size = Pt(12)
            run.font.name = "Consolas"

        if include_source:
            src_para = doc.add_paragraph()
            run = src_para.add_run("LaTeX: " + latex)
            run.font.size = Pt(9)
            run.font.name = "Consolas"
            run.font.color.rgb = RGBColor(150, 150, 150)

        if idx < len(latex_formulas):
            doc.add_paragraph("")

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def load_xslt_transform():
    """加载 MML2OMML.xsl"""
    from lxml import etree

    search_paths = []
    current_dir = Path(__file__).parent
    search_paths.append(current_dir / "MML2OMML.xsl")
    search_paths.append(current_dir / "resources" / "MML2OMML.xsl")

    for ver in ["16", "15", "14"]:
        p1 = r"C:\Program Files\Microsoft Office\root\Office" + ver
        p2 = r"C:\Program Files (x86)\Microsoft Office\root\Office" + ver
        p3 = r"C:\Program Files\Microsoft Office\Office" + ver
        search_paths.append(Path(p1) / "MML2OMML.XSL")
        search_paths.append(Path(p2) / "MML2OMML.XSL")
        search_paths.append(Path(p3) / "MML2OMML.XSL")

    for p in search_paths:
        if p.exists():
            try:
                xslt_doc = etree.parse(str(p))
                return etree.XSLT(xslt_doc)
            except Exception:
                continue
    return None


def render_latex_to_image(latex):
    """matplotlib 渲染 LaTeX 为图片"""
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt

        fig, ax = plt.subplots(figsize=(10, 1.5))
        ax.text(
            0.5, 0.5, "$" + latex + "$",
            fontsize=20, ha="center", va="center",
            transform=ax.transAxes,
        )
        ax.axis("off")

        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=200,
                    bbox_inches="tight", facecolor="white")
        plt.close(fig)
        buf.seek(0)
        return buf.getvalue()
    except Exception:
        return None


# ============================================================
#  第三部分：Streamlit 页面
# ============================================================

def main():
    st.set_page_config(
        page_title="Formula to Word",
        page_icon=":pencil2:",
        layout="wide",
    )

    engine_name = detect_ocr_engine()

    st.title("公式截图转 LaTeX 转 Word")
    st.markdown("上传公式截图，AI自动识别LaTeX，导出到Word文档")

    if engine_name:
        st.success("当前OCR引擎: **" + engine_name + "** (已就绪)")
    else:
        st.error(
            "未检测到OCR引擎！请在CMD中安装：\n\n"
            "```\npip install pix2tex -i https://pypi.tuna.tsinghua.edu.cn/simple\n```\n\n"
            "安装后刷新此页面即可。"
        )

    st.markdown("---")

    if "latex_results" not in st.session_state:
        st.session_state.latex_results = []

    # 侧边栏
    with st.sidebar:
        st.header("设置")
        include_source = st.checkbox("在Word中包含LaTeX源代码", value=False)

        st.markdown("---")

        if engine_name:
            st.info("OCR引擎: " + engine_name)
        else:
            st.warning("OCR引擎: 未安装")

        st.markdown("---")
        st.markdown(
            "### 如何使用\n"
            "1. 右侧上传公式截图\n"
            "2. 点击识别按钮\n"
            "3. 检查并编辑结果\n"
            "4. 点击导出Word下载\n"
            "\n"
            "### 截图技巧\n"
            "- 用 `Win + Shift + S` 截图\n"
            "- 只捕获公式区域\n"
            "- 干净的背景效果最好\n"
            "\n"
            "### 支持的格式\n"
            "PNG / JPG / BMP / WebP / TIFF"
        )

    # 主界面
    col_left, col_right = st.columns([1, 1], gap="large")

    with col_left:
        st.header("步骤1：上传公式截图")

        uploaded_files = st.file_uploader(
            "选择公式截图（支持多选）",
            type=["png", "jpg", "jpeg", "bmp", "webp", "tiff"],
            accept_multiple_files=True,
        )

        if uploaded_files:
            st.success("上传了" + str(len(uploaded_files)) + "张图片")

            cols = st.columns(min(len(uploaded_files), 3))
            for i, f in enumerate(uploaded_files):
                with cols[i % 3]:
                    img = Image.open(f)
                    st.image(img, caption=f.name, use_container_width=True)

            st.markdown("---")

            can_recognize = engine_name is not None
            if not can_recognize:
                st.warning("请先安装OCR引擎")

            if st.button(
                "开始识别所有公式",
                type="primary",
                use_container_width=True,
                disabled=not can_recognize,
            ):
                st.session_state.latex_results = []
                progress = st.progress(0, text="准备中...")

                for i, uploaded_file in enumerate(uploaded_files):
                    progress.progress(
                        i / len(uploaded_files),
                        text="识别中 (" + str(i + 1) + "/" + str(len(uploaded_files)) + "): " + uploaded_file.name,
                    )
                    try:
                        img = Image.open(uploaded_file)
                        latex = recognize_formula(img, engine_name)
                        st.session_state.latex_results.append({
                            "filename": uploaded_file.name,
                            "latex": latex,
                            "status": "success",
                        })
                    except Exception as e:
                        st.session_state.latex_results.append({
                            "filename": uploaded_file.name,
                            "latex": "Recognition failed: " + str(e),
                            "status": "error",
                        })

                progress.progress(1.0, text="识别完成！")
                st.rerun()
        else:
            st.info("点击上方上传图片，或拖拽图片到上传框")

    with col_right:
        st.header("步骤2：查看/编辑结果")

        if st.session_state.latex_results:
            edited_formulas = []

            for i, result in enumerate(st.session_state.latex_results):
                if result["status"] == "success":
                    icon = "OK"
                else:
                    icon = "FAIL"

                st.markdown(
                    "**" + icon + " 公式" + str(i + 1) + "** - `" + result["filename"] + "`"
                )

                edited = st.text_area(
                    "LaTeX " + str(i + 1),
                    value=result["latex"],
                    height=70,
                    key="latex_" + str(i),
                    label_visibility="collapsed",
                )
                edited_formulas.append(edited)

                if edited and not edited.startswith("Recognition failed"):
                    try:
                        st.latex(edited)
                    except Exception:
                        st.code(edited, language="latex")

                st.markdown("---")

            # 导出按钮
            st.header("步骤3：导出到 Word")

            valid_formulas = [
                f for f in edited_formulas
                if f.strip() and not f.startswith("Recognition failed")
            ]

            if valid_formulas:
                st.info("共 " + str(len(valid_formulas)) + " 个有效公式，准备导出")

                if st.button("导出为 Word 文档", type="primary", use_container_width=True):
                    with st.spinner("正在生成Word文档..."):
                        try:
                            doc_bytes = latex_to_word(valid_formulas, include_source=include_source)
                            st.download_button(
                                label="点击下载 Word 文件",
                                data=doc_bytes,
                                file_name="formulas.docx",
                                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                use_container_width=True,
                            )
                            st.success("Word文档生成成功！点击上方按钮下载。")
                        except Exception as e:
                            st.error("生成Word文档失败: " + str(e))
            else:
                st.warning("没有可导出的有效公式")
        else:
            st.info("请先在左侧上传图片并点击识别按钮")

    # 手动输入区域
    st.markdown("---")
    st.header("手动输入 LaTeX 公式")

    manual_latex = st.text_area(
        "直接输入LaTeX公式（每行一个）",
        height=120,
        placeholder="例如:\n\\frac{a}{b}\n\\sum_{i=1}^{n} x_i",
    )

    if manual_latex and manual_latex.strip():
        formulas = [line.strip() for line in manual_latex.strip().split("\n") if line.strip()]

        st.markdown("**预览：**")
        for f in formulas:
            try:
                st.latex(f)
            except Exception:
                st.code(f, language="latex")

        if st.button("将手动输入导出为 Word", use_container_width=True):
            with st.spinner("正在生成Word文档..."):
                try:
                    doc_bytes = latex_to_word(formulas, include_source=include_source)
                    st.download_button(
                        label="点击下载 Word 文件",
                        data=doc_bytes,
                        file_name="manual_formulas.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                    )
                    st.success("Word文档生成成功！")
                except Exception as e:
                    st.error("生成失败: " + str(e))


if __name__ == "__main__":
    main()
