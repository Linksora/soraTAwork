print("===============================hello sora!===============================")

import os
import re
import zipfile
import xml.etree.ElementTree as ET
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


def read_docx_text(file_path):
    """读取docx文件的纯文本"""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"文件 {file_path} 不存在")

    text_lines = []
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
    return "\n".join(text_lines)


def generate_fill_in_questions(start, end):
    """构造填空题"""
    blanks = [f"空{i}(NULL)" for i in range(start, end + 1)]
    return f"{start}-{end}.【填空题】" + "，".join(blanks)


def clean_question_body(text):
    """清理题干说明"""
    text = re.sub(r'Passage\s+(One|Two|Three).*', '', text, flags=re.I | re.S)
    text = re.sub(r'Questions\s+\d+\s+to\s+\d+.*', '', text, flags=re.I | re.S)
    return text.strip()


def extract_reading_questions(text):
    """提取阅读理解 46–55"""
    text = re.split(r'Part\s*IV', text, flags=re.I)[0]  # 截断 Part IV

    questions = []
    q_pattern = re.compile(r'(\d+)\.(.*?)(?=\d+\.[^)]|$)', re.S)
    for match in q_pattern.finditer(text):
        q_num = int(match.group(1))
        if 46 <= q_num <= 55:
            block = match.group(0).strip()

            q_body_match = re.match(rf"{q_num}\.(.*?)(?=A\))", block, re.S)
            if q_body_match:
                q_body = q_body_match.group(1).strip()
            else:
                q_body = f"题干{q_num}"
            q_body = clean_question_body(q_body)

            options = {}
            opt_pattern = re.compile(r'([A-D])\)(.*?)(?=(?:[A-D]\)|$))', re.S)
            for letter, content in opt_pattern.findall(block):
                options[letter] = content.strip()

            questions.append((q_num, q_body, options))
    return questions


def format_all(questions):
    """格式化输出：填空题 + 阅读题"""
    output_lines = ["{{【阅读理解】", ""]

    output_lines.append(generate_fill_in_questions(25, 35))
    output_lines.append("")
    output_lines.append(generate_fill_in_questions(36, 45))
    output_lines.append("")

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


def batch_process(folder, progress_var, progress_bar):
    docx_files = [f for f in os.listdir(folder) if f.endswith(".docx")]
    if not docx_files:
        messagebox.showwarning("提示", "文件夹中没有 docx 文件")
        return

    total = len(docx_files)
    for idx, file in enumerate(docx_files, 1):
        try:
            text = read_docx_text(os.path.join(folder, file))
            questions = extract_reading_questions(text)
            formatted_output = format_all(questions)

            output_file = os.path.join(folder, file.replace(".docx", ".txt"))
            with open(output_file, "w", encoding="utf-8") as f:
                f.write(formatted_output)
        except Exception as e:
            messagebox.showerror("错误", f"处理 {file} 时出错：{e}")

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
root.title("阅读理解批量处理工具")
root.geometry("400x200")

label = tk.Label(root, text="请选择包含 .docx 文件的文件夹", font=("Arial", 12))
label.pack(pady=20)

choose_btn = tk.Button(root, text="选择文件夹并开始处理", command=choose_folder)
choose_btn.pack(pady=10)

progress_var = tk.IntVar()
progress_bar = ttk.Progressbar(root, maximum=100, variable=progress_var, length=300)
progress_bar.pack(pady=20)

root.mainloop()
