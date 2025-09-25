print("===============================hello sora!===============================")     
import zipfile
import xml.etree.ElementTree as ET
import re
import os


def read_docx_text(file_path):
    """
    读取docx文件的纯文本
    """
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"文件 {file_path} 不存在")

    text_lines = []
    try:
        with zipfile.ZipFile(file_path) as docx:
            xml_content = docx.read("word/document.xml")
            root = ET.fromstring(xml_content)

            ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

            for paragraph in root.findall(".//w:p", ns):
                paragraph_text = []
                for run in paragraph.findall(".//w:r", ns):
                    text_elem = run.find(".//w:t", ns)
                    if text_elem is not None and text_elem.text:
                        paragraph_text.append(text_elem.text)

                if paragraph_text:
                    full_text = "".join(paragraph_text).strip()
                    if full_text:
                        text_lines.append(full_text)

    except Exception as e:
        raise Exception(f"读取Word文档时出错: {str(e)}")

    return "\n".join(text_lines)


def generate_fill_in_questions(start, end):
    """
    构造填空题 (不需要读取文本，只输出空位)
    """
    blanks = [f"空{i}(NULL)" for i in range(start, end + 1)]
    return f"{start}-{end}.【填空题】" + "，".join(blanks)


def clean_question_body(text):
    """
    清理题干中的无关说明（Passage Two、Questions xx to xx ...）
    """
    # 去掉 Passage One/Two/Three 提示
    text = re.sub(r'Passage\s+(One|Two|Three).*', '', text, flags=re.I | re.S)
    # 去掉 Questions xx to xx are based on...
    text = re.sub(r'Questions\s+\d+\s+to\s+\d+.*', '', text, flags=re.I | re.S)
    return text.strip()


def extract_reading_questions(text):
    """
    提取阅读理解部分题目（46-55）
    - 题干替换为真实文本
    - 答案统一用 NULL
    - 自动截断 Part IV 及其后面的内容
    """
    # 如果有 Part IV，先截断
    text = re.split(r'Part\s*IV', text, flags=re.I)[0]

    questions = []

    # 匹配 46-55 题
    q_pattern = re.compile(r'(\d+)\.(.*?)(?=\d+\.[^)]|$)', re.S)
    for match in q_pattern.finditer(text):
        q_num = int(match.group(1))
        if 46 <= q_num <= 55:
            block = match.group(0).strip()

            # 提取题干（题号之后到第一个 A) 之前的内容）
            q_body_match = re.match(rf"{q_num}\.(.*?)(?=A\))", block, re.S)
            if q_body_match:
                q_body = q_body_match.group(1).strip()
            else:
                q_body = f"题干{q_num}"

            q_body = clean_question_body(q_body)

            # 提取选项 A–D
            options = {}
            opt_pattern = re.compile(r'([A-D])\)(.*?)(?=(?:[A-D]\)|$))', re.S)
            for letter, content in opt_pattern.findall(block):
                options[letter] = content.strip()

            questions.append((q_num, q_body, options))

    return questions


def format_all(questions):
    """
    格式化输出：填空题 + 阅读题
    """
    output_lines = ["{{【阅读理解】", ""]

    # 填空题 25–35
    output_lines.append(generate_fill_in_questions(25, 35))
    output_lines.append("")

    # 填空题 36–45
    output_lines.append(generate_fill_in_questions(36, 45))
    output_lines.append("")

    # 阅读题 46–55
    for q_num, q_body, options in questions:
        output_lines.append(f"{q_num}.【单选题】{q_body}(NULL)")
        for letter in ["A", "B", "C", "D"]:
            if letter in options:
                output_lines.append(f"{letter}.{options[letter]}")
            else:
                output_lines.append(f"{letter}.[选项缺失]")
        output_lines.append("")

    output_lines.append("}}")
    return "\n".join(output_lines)


def main():
    try:
        input_file = "test2.docx"   # 你可以改成 input17.docx 等
        print(f"正在读取: {input_file}")

        full_text = read_docx_text(input_file)
        if not full_text.strip():
            print("警告：文档内容为空")
            return

        print("文档读取成功！")

        # 处理阅读理解题
        questions = extract_reading_questions(full_text)
        if not questions:
            print("未能解析出阅读理解题目")
            return

        print(f"成功解析 {len(questions)} 道阅读理解题目")

        # 格式化输出
        formatted_output = format_all(questions)

        output_file = "reading_output_full.txt"
        with open(output_file, "w", encoding="utf-8") as f:
            f.write(formatted_output)

        total = 2 + len(questions)  # 两组填空题 + 阅读题
        print(f"转换完成！共处理 {total} 道题（含填空题 2 组 + 阅读题 {len(questions)} 道）")
        print(f"结果已保存到 {output_file}")

    except Exception as e:
        print(f"处理过程中出现错误: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    main()
