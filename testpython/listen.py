import os
import re
import zipfile
import xml.etree.ElementTree as ET
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


def read_docx_text(file_path):
    """读取docx文件的文本内容"""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"文件 {file_path} 不存在")

    text_lines = []
    try:
        with zipfile.ZipFile(file_path) as docx:
            xml_content = docx.read('word/document.xml')
            root = ET.fromstring(xml_content)
            ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

            for paragraph in root.findall('.//w:p', ns):
                paragraph_text = []
                for run in paragraph.findall('.//w:r', ns):
                    text_elem = run.find('.//w:t', ns)
                    if text_elem is not None and text_elem.text:
                        paragraph_text.append(text_elem.text)

                if paragraph_text:
                    full_text = ''.join(paragraph_text).strip()
                    if full_text:
                        text_lines.append(full_text)

    except Exception as e:
        raise Exception(f"读取Word文档时出错: {str(e)}")

    return '\n'.join(text_lines)


def extract_questions_from_text(text):
    """提取 Part II Listening Comprehension 的所有题目"""
    lines = text.split('\n')
    question_lines = []
    questions_started = False

    for line in lines:
        clean_line = line.strip()
        if not clean_line:
            continue

        if not questions_started and re.search(r'Part\s*[ⅡII2]+\s*.*Listening', clean_line, re.I):
            questions_started = True
            continue

        if questions_started:
            if re.search(r'Part\s*III', clean_line, re.I):
                break
            question_lines.append(clean_line)

    return '\n'.join(question_lines)


def extract_options_safely(text):
    """跨行提取 A-D 选项 + 过滤无效内容"""
    options_dict = {}
    parts = re.split(r'([A-D]\))', text)
    for i in range(1, len(parts), 2):
        letter = parts[i][0]
        content = parts[i+1].strip() if i + 1 < len(parts) else ""
        if content and not re.fullmatch(r'[,\.]|and', content, re.I):
            options_dict[letter] = content
    return options_dict


def process_questions(text):
    """完整提取题干和选项"""
    questions = []
    q_pattern = re.compile(r'(\d+)\.(.*?)(?=\d+\.|$)', re.S)

    for match in q_pattern.finditer(text):
        q_num = match.group(1)
        q_body = match.group(2).strip()

        q_body = re.sub(r'Questions\s+\d+\s+to\s+\d+.*', '', q_body, flags=re.I | re.S)
        q_body = re.sub(r'Then\s+mark.*?Answer\s+Sheet.*', '', q_body, flags=re.I | re.S)
        q_body = re.sub(r'Section\s+[A-Z].*', '', q_body, flags=re.I | re.S)
        q_body = re.sub(r'Directions:.*', '', q_body, flags=re.I | re.S)
        q_body = re.sub(r'\d{4}年.*?第.*?页.*?共.*?页', '', q_body)
        q_body = re.sub(r'第\d+页，共\d+页', '', q_body)

        options = extract_options_safely(q_body)
        questions.append((q_num, options))

    return questions


def format_questions(questions):
    """格式化题目输出"""
    if not questions:
        return "未找到任何题目"

    output_lines = ["{{1.【听力题】", ""]

    for q_num, options in questions:
        output_lines.append(f"{q_num}.【单选题】题干{q_num}(NULL)")
        for letter in ['A', 'B', 'C', 'D']:
            if letter in options:
                output_lines.append(f"{letter}.{options[letter]}")
            else:
                output_lines.append(f"{letter}.[选项缺失]")
        output_lines.append("")

    output_lines.append("}}")
    return "\n".join(output_lines)


def batch_process(folder, progress_var, progress_bar):
    docx_files = [f for f in os.listdir(folder) if f.endswith(".docx")]
    if not docx_files:
        messagebox.showwarning("提示", "选定文件夹下没有找到 docx 文件")
        return

    total = len(docx_files)
    for idx, file in enumerate(docx_files, start=1):
        try:
            file_path = os.path.join(folder, file)
            text = read_docx_text(file_path)
            question_text = extract_questions_from_text(text)
            questions = process_questions(question_text)
            formatted_output = format_questions(questions)

            output_file = os.path.join(folder, file.replace(".docx", ".txt"))
            with open(output_file, 'w', encoding='utf-8') as f:
                f.write(formatted_output)
        except Exception as e:
            messagebox.showerror("错误", f"处理 {file} 时出错：{e}")

        # 更新进度条
        progress_var.set(int(idx / total * 100))
        progress_bar.update()

    messagebox.showinfo("完成", f"已处理 {total} 个文件，结果已保存到原文件夹")


def choose_folder():
    folder = filedialog.askdirectory()
    if folder:
        progress_var.set(0)
        batch_process(folder, progress_var, progress_bar)


# GUI 界面
root = tk.Tk()
root.title("Docx 批量题目提取工具")
root.geometry("400x200")

label = tk.Label(root, text="请选择包含 .docx 文件的文件夹", font=("Arial", 12))
label.pack(pady=20)

choose_btn = tk.Button(root, text="选择文件夹并开始处理", command=choose_folder)
choose_btn.pack(pady=10)

progress_var = tk.IntVar()
progress_bar = ttk.Progressbar(root, maximum=100, variable=progress_var, length=300)
progress_bar.pack(pady=20)

root.mainloop()
