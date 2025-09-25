print("===============================hello sora!===============================")     
import zipfile
import xml.etree.ElementTree as ET
import re
import os


def read_docx_text(file_path):
    """
    读取docx文件的文本内容
    """
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"文件 {file_path} 不存在")
    
    text_lines = []
    try:
        with zipfile.ZipFile(file_path) as docx:
            # 读取主要的文档内容
            xml_content = docx.read('word/document.xml')
            root = ET.fromstring(xml_content)
            
            # XML命名空间
            ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
            
            # 提取所有段落文本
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


# def extract_questions_from_text(text):
#     """
#     提取 Part II Listening Comprehension 的所有题目
#     """
#     lines = text.split('\n')
#     question_lines = []
#     questions_started = False
    
#     for line in lines:
#         clean_line = line.strip()
#         if not clean_line:
#             continue
        
#         # 启动条件：宽松匹配 Part II Listening Comprehension
#         if not questions_started and re.search(r'Part\s*II.*Listening', clean_line, re.I):
#             questions_started = True
#             continue
        
#         if questions_started:
#             # 遇到 Part III 停止
#             if re.search(r'Part\s*III', clean_line, re.I):
#                 break
#             question_lines.append(clean_line)
    
#     return '\n'.join(question_lines)
def extract_questions_from_text(text):
    """
    提取 Part II Listening Comprehension 的所有题目
    """
    lines = text.split('\n')
    question_lines = []
    questions_started = False
    
    for line in lines:
        clean_line = line.strip()
        if not clean_line:
            continue
        
        # 启动条件：宽松匹配（兼容 II, Ⅱ, 2）
        if not questions_started and re.search(r'Part\s*[ⅡII2]+\s*.*Listening', clean_line, re.I):
            questions_started = True
            continue
        
        if questions_started:
            # 遇到 Part III 停止
            if re.search(r'Part\s*III', clean_line, re.I):
                break
            question_lines.append(clean_line)
    
    return '\n'.join(question_lines)



def process_questions(text):
    """
    改进版：完整提取题干和选项（跨行处理 + 过滤说明文字 + 去掉页码/页眉）
    """
    questions = []

    # 把所有题块（含多行）提取出来
    q_pattern = re.compile(r'(\d+)\.(.*?)(?=\d+\.|$)', re.S)
    for match in q_pattern.finditer(text):
        q_num = match.group(1)
        q_body = match.group(2).strip()

        # 去掉说明文字
        q_body = re.sub(r'Questions\s+\d+\s+to\s+\d+.*', '', q_body, flags=re.I | re.S)
        q_body = re.sub(r'Then\s+mark.*?Answer\s+Sheet.*', '', q_body, flags=re.I | re.S)

        # 去掉 Section B/C 和 Directions
        q_body = re.sub(r'Section\s+[A-Z].*', '', q_body, flags=re.I | re.S)
        q_body = re.sub(r'Directions:.*', '', q_body, flags=re.I | re.S)

        # 去掉页眉/页脚/年份页码信息
        q_body = re.sub(r'\d{4}年.*?第.*?页.*?共.*?页', '', q_body)
        q_body = re.sub(r'第\d+页，共\d+页', '', q_body)

        options = extract_options_safely(q_body)
        questions.append((q_num, options))

    return questions


def extract_options_safely(text):
    """
    改进版：跨行提取 A-D 选项 + 过滤无效内容
    """
    options_dict = {}
    # 用 split 而不是 findall，确保一行多个选项也能分开
    parts = re.split(r'([A-D]\))', text)
    for i in range(1, len(parts), 2):
        letter = parts[i][0]  # A B C D
        content = parts[i+1].strip() if i + 1 < len(parts) else ""
        # 过滤掉无效内容：纯标点、and 等
        if content and not re.fullmatch(r'[,\.]|and', content, re.I):
            options_dict[letter] = content
    return options_dict


def format_questions(questions):
    """
    格式化题目输出
    """
    if not questions:
        return "未找到任何题目"
    
    output_lines = ["{{1.【听力题】", ""]
    
    for q_num, options in questions:
        # 题干行（答案统一NULL）
        output_lines.append(f"{q_num}.【单选题】题干{q_num}(NULL)")
        
        # 按A、B、C、D顺序输出选项
        for letter in ['A', 'B', 'C', 'D']:
            if letter in options:
                option_text = options[letter]
                output_lines.append(f"{letter}.{option_text}")
            else:
                output_lines.append(f"{letter}.[选项缺失]")
        
        output_lines.append("")
    
    output_lines.append("}}")
    return "\n".join(output_lines)


def main():
    try:
        input_file = "input17.docx"
        print(f"正在读取: {input_file}")
        
        full_text = read_docx_text(input_file)
        if not full_text.strip():
            print("警告：文档内容为空")
            return
        
        print("文档读取成功！")
        
        # 提取题目部分
        question_text = extract_questions_from_text(full_text)
        if not question_text.strip():
            print("未找到题目部分")
            return
        
        # 处理题目
        questions = process_questions(question_text)
        if not questions:
            print("未能解析出题目")
            return
        
        print(f"成功解析 {len(questions)} 个题目")
        
        # 格式化输出
        formatted_output = format_questions(questions)
        
        # 写入文件
        output_file = "output17.txt"
        with open(output_file, 'w', encoding='utf-8') as f:
            f.write(formatted_output)
        
        print(f"转换完成！共处理 {len(questions)} 个题目")
        print(f"结果已保存到 {output_file}")
        
    except Exception as e:
        print(f"处理过程中出现错误: {e}")
        import traceback
        traceback.print_exc()


if __name__ == '__main__':
    main()
