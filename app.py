import io
import re
import streamlit as st
from docx import Document
from docx.shared import Cm, Pt
from docx.oxml.ns import qn
from docx.oxml.shared import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH

BASE_OFFSET = 0.75
FORMAT_CONFIG = {
    "L1": {"left": 1.129 + BASE_OFFSET, "first": -1.129, "size": 16, "font": "微軟正黑體"},
    "L2": {"left": 1.693 + BASE_OFFSET, "first": -1.129, "size": 14, "font": "標楷體"},
    "L3": {"left": 2.187 + BASE_OFFSET, "first": -1.129, "size": 14, "font": "標楷體"},
    "L4": {"left": 2.681 + BASE_OFFSET, "first": -1.129, "size": 14, "font": "標楷體"},
    "L5": {"left": 3.175 + BASE_OFFSET, "first": -1.129, "size": 14, "font": "標楷體"},
    "L6": {"left": 3.669 + BASE_OFFSET, "first": -1.129, "size": 14, "font": "標楷體"},
}
SCRIPTURE_GAP = 2.0
SCRIPTURE_SIZE = 12
SCRIPTURE_FONT = "標楷體"

LEVEL_MAP = {
    "大點": "L1",
    "中點": "L2",
    "小點": "L3",
    "英文小點(a)": "L4",
    "中文小小點(一)": "L5",
    "數字小小點(1)": "L6",
    "S": "S",
}

def int_to_chinese(num, upper=False):
    if num <= 0:
        return ""
    digits = (
        ["", "壹", "貳", "叁", "肆", "伍", "陸", "柒", "捌", "玖"]
        if upper
        else ["", "一", "二", "三", "四", "五", "六", "七", "八", "九"]
    )
    ten_char = "拾" if upper else "十"
    if num < 10:
        return digits[num]
    if num < 20:
        return ten_char if num == 10 else f"{ten_char}{digits[num % 10]}"
    if num < 100:
        tens, ones = divmod(num, 10)
        return f"{digits[tens]}{ten_char}" if ones == 0 else f"{digits[tens]}{ten_char}{digits[ones]}"
    return str(num)

def int_to_alpha(num):
    if num <= 0:
        return ""
    result = ""
    while num > 0:
        num, rem = divmod(num - 1, 26)
        result = chr(97 + rem) + result
    return result

def sanitize_filename(name):
    cleaned = re.sub(r'[\\/:*?"<>|]', "_", name.strip())
    cleaned = cleaned.rstrip(". ")
    if not cleaned:
        return "自動排版綱要.docx"
    if cleaned.lower().endswith(".docx"):
        return cleaned
    return f"{cleaned}.docx"

def set_run_font(run, font_name, font_size):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(font_size)

def apply_paragraph_settings(p):
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    pPr = p._element.get_or_add_pPr()
    contextualSpacing = OxmlElement("w:contextualSpacing")
    contextualSpacing.set(qn("w:val"), "1")
    pPr.append(contextualSpacing)
    snapToGrid = OxmlElement("w:snapToGrid")
    snapToGrid.set(qn("w:val"), "0")
    pPr.append(snapToGrid)

def to_fullwidth_punct(text):
    half_punct = ",.?!;:()[]{}'<>"
    full_punct = "，。？！；：（）［］｛｝’《》"
    table = str.maketrans(half_punct, full_punct)
    return text.translate(table)

def get_label(level, count):
    if level == "L1":
        return int_to_chinese(count, upper=True)
    if level == "L2":
        return int_to_chinese(count, upper=False)
    if level == "L3":
        return str(count)
    if level == "L4":
        return int_to_alpha(count)
    if level == "L5":
        return f"({int_to_chinese(count, upper=False)})"
    if level == "L6":
        return f"({count})"
    return ""

def reset_sub_counters(counters, current_level):
    levels = ["L1", "L2", "L3", "L4", "L5", "L6"]
    try:
        start_index = levels.index(current_level) + 1
        for i in range(start_index, len(levels)):
            counters[levels[i]] = 0
    except ValueError:
        pass

def generate_docx(input_text_string):
    doc = Document()
    counters = {"L1": 0, "L2": 0, "L3": 0, "L4": 0, "L5": 0, "L6": 0}
    current_level = "L1"
    warnings = []
    valid_count = 0

    for line_num, line in enumerate(input_text_string.split("\n"), start=1):
        clean_line = line.strip()
        if not clean_line:
            continue

        parts = re.split(r"[:：]", clean_line, maxsplit=1)
        if len(parts) != 2:
            warnings.append(f"第 {line_num} 行缺少標籤分隔「:」，已略過：{clean_line[:25]}")
            continue

        line_type = parts[0].strip().upper()
        text = parts[1].strip()

        if line_type in FORMAT_CONFIG:
            if not text:
                warnings.append(f"第 {line_num} 行（{line_type}）缺少文字內容，已略過。")
                continue

            current_level = line_type
            counters[current_level] += 1
            reset_sub_counters(counters, current_level)
            label = get_label(current_level, counters[current_level])
            formatted_text = to_fullwidth_punct(text)
            config = FORMAT_CONFIG[current_level]

            p = doc.add_paragraph()
            apply_paragraph_settings(p)
            p.paragraph_format.left_indent = Cm(config["left"])
            p.paragraph_format.first_line_indent = Cm(config["first"])
            run = p.add_run(f"{label}\t{formatted_text}")
            set_run_font(run, config["font"], config["size"])
            valid_count += 1

        elif line_type == "S":
            s_parts = re.split(r"[|｜]", text, maxsplit=1)
            if len(s_parts) != 2:
                warnings.append(f"第 {line_num} 行經文缺少分隔「|」，已略過：{clean_line[:25]}")
                continue

            book_raw = s_parts[0].strip()
            scripture_raw = s_parts[1].strip()
            if not book_raw or not scripture_raw:
                warnings.append(f"第 {line_num} 行經文缺少「卷名」或「經文內容」，已略過。")
                continue

            parent_left = FORMAT_CONFIG[current_level]["left"]
            book_name = to_fullwidth_punct(book_raw)
            scripture = to_fullwidth_punct(scripture_raw)

            p = doc.add_paragraph()
            apply_paragraph_settings(p)
            p.paragraph_format.left_indent = Cm(parent_left + SCRIPTURE_GAP)
            p.paragraph_format.first_line_indent = Cm(-SCRIPTURE_GAP)
            run = p.add_run(f"{book_name}\t{scripture}")
            set_run_font(run, SCRIPTURE_FONT, SCRIPTURE_SIZE)
            valid_count += 1

        else:
            warnings.append(f"第 {line_num} 行標籤「{line_type}」無法辨識（僅支援 L1~L6 或 S），已略過。")

    if valid_count == 0:
        return None, warnings, 0

    virtual_file = io.BytesIO()
    doc.save(virtual_file)
    return virtual_file.getvalue(), warnings, valid_count

# 4. Streamlit 網頁介面
def add_more_blocks():
    st.session_state.block_count += 3

def main():
    st.set_page_config(page_title="綱要排版工具", layout="wide")
    st.title("綱要排版工具")

    st.subheader("檔案設定")
    custom_name = st.text_input(
        "要輸出的檔名（不用副檔名）：",
        value="",
        placeholder="ex : 國高特綱要（留白將使用預設檔名）",
    )
    output_filename = sanitize_filename(custom_name)
    st.caption(f"檔名：`{output_filename}`")

    st.markdown("---")
    input_mode = st.radio(
        "輸入方式：",
        ["一段一段打", "純文字 (需用特定指令開頭)"],
        horizontal=True,
    )
    final_input_text = ""

    if "一段一段打" in input_mode:
        st.markdown("**使用方式：** 選擇階層並輸入內容。切換至 `S` 會展開經文輸入框。")

        if "block_count" not in st.session_state:
            st.session_state.block_count = 5

        blocks_data = []
        for i in range(st.session_state.block_count):
            c1, c2 = st.columns([1, 6])

            with c1:
                lvl = st.selectbox(
                    "階層",
                    ["大點", "中點", "小點", "英文小點(a)", "中文小小點(一)", "數字小小點(1)", "S"],
                    key=f"lvl_{i}",
                    label_visibility="collapsed",
                )

            with c2:
                if lvl == "S":
                    sc1, sc2 = st.columns([1, 3])
                    with sc1:
                        book = st.text_input(
                            "卷名",
                            key=f"book_{i}",
                            label_visibility="collapsed",
                            placeholder="卷名 (例: 創2:9)",
                        )
                    with sc2:
                        content = st.text_input(
                            "經文",
                            key=f"scripture_{i}",
                            label_visibility="collapsed",
                            placeholder="經文... 留白自動跳過",
                        )

                    book_clean = book.strip()
                    content_clean = content.strip()
                    if book_clean or content_clean:
                        txt = f"{book_clean}|{content_clean}"
                        if not (book_clean and content_clean):
                            st.caption("請同時填寫「卷名」與「經文內容」，只填一半在生成時會被略過。")
                    else:
                        txt = ""
                else:
                    txt = st.text_input(
                        "內容",
                        key=f"txt_{i}",
                        label_visibility="collapsed",
                        placeholder="輸入內容... 留白自動跳過",
                    )

            blocks_data.append((lvl, txt))

        st.button("新增 3 行", on_click=add_more_blocks)

        formatted_lines = [
            f"{LEVEL_MAP.get(lvl, lvl)}:{txt.strip()}" if txt.strip() else ""
            for lvl, txt in blocks_data
        ]
        final_input_text = "\n".join(formatted_lines)

    else:
        st.markdown("**操作說明：** 直接貼上特殊指令開頭的純文字")
        final_input_text = st.text_area(
            "綱要：",
            height=400,
            placeholder="照以下格式輸入：\nL1:大點內容\nL2:中點內容\nL3:小點內容\n...\nL6:數字小小點內容\nS:創2:9|經文內容",
        )

    st.markdown("---")

    current_signature = (input_mode, final_input_text, output_filename)

    # --- 生成與下載狀態控制 ---
    if st.button("生成 Word 檔"):
        if not final_input_text.strip():
            st.session_state.pop("generated_docx", None)
            st.session_state.pop("generated_signature", None)
            st.session_state.pop("generated_warnings", None)
            st.error("請先輸入內容！")
        else:
            try:
                docx_bytes, warnings, valid_count = generate_docx(final_input_text)
                if valid_count == 0 or docx_bytes is None:
                    st.session_state.pop("generated_docx", None)
                    st.session_state.pop("generated_signature", None)
                    st.session_state.pop("generated_warnings", None)
                    st.error("沒有符合格式的內容可生成，請檢查下方提醒：")
                    for w in warnings:
                        st.warning(w)
                else:
                    st.session_state.generated_docx = docx_bytes
                    st.session_state.generated_filename = output_filename
                    st.session_state.generated_signature = current_signature
                    st.session_state.generated_warnings = warnings
            except Exception as e:
                st.error(f"發生未預期的錯誤：{e}")

    if "generated_docx" in st.session_state:
        if st.session_state.get("generated_signature") == current_signature:
            warnings_to_show = st.session_state.get("generated_warnings", [])
            if warnings_to_show:
                st.warning("已略過部分格式異常的內容：\n\n" + "\n".join(f"- {w}" for w in warnings_to_show))
            st.success("完成！")
            st.download_button(
                label="下載檔案",
                data=st.session_state.generated_docx,
                file_name=st.session_state.generated_filename,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        else:
            st.warning("輸入內容、模式或檔名已變更，請重新生成以取得最新版本")

if __name__ == "__main__":
    main()
