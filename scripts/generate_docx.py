#!/usr/bin/env python3
"""
根据模版格式和撰写好的内容生成 docx 文件。

输入：
  1. 模版文件路径 - 用于获取文档格式和样式
  2. 内容 JSON 文件路径 - 包含各章节的撰写内容
  3. 输出文件路径

内容 JSON 格式：
{
  "sections": [
    {
      "title": "章节标题",
      "level": 1,
      "content": "章节正文内容（Markdown格式）"
    },
    ...
  ]
}
"""

import sys
import json
import re
import copy
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


def load_content(json_path):
    """加载章节内容 JSON 文件。"""
    with open(json_path, 'r', encoding='utf-8') as f:
        return json.load(f)


def find_heading_style(doc, level):
    """
    在文档中查找对应层级的标题样式名称。
    优先使用模版中已存在的样式。
    """
    # 可能的样式名称
    candidates = [
        f'Heading {level}',
        f'heading {level}',
        f'标题 {level}',
        f'标题{level}',
    ]

    for style in doc.styles:
        if style.name in candidates:
            return style.name

    # 兜底：使用默认的 Heading 样式
    return f'Heading {level}'


def find_normal_style(doc):
    """查找正文样式名称。"""
    candidates = ['Normal', 'Body Text', '正文', 'Body', 'normal']
    for style in doc.styles:
        if style.name in candidates:
            return style.name
    return 'Normal'


def parse_markdown_content(content_text):
    """
    将 Markdown 格式的正文内容解析为段落列表。
    每个段落包含类型（paragraph/heading/list_item）和文本内容。

    支持的 Markdown 元素：
    - ## 子标题 -> heading
    - 普通段落 -> paragraph
    - - 或 * 或 1. 列表项 -> list_item
    """
    elements = []
    lines = content_text.split('\n')
    current_paragraph = []

    def flush_paragraph():
        if current_paragraph:
            text = ' '.join(current_paragraph).strip()
            if text:
                elements.append({'type': 'paragraph', 'text': text})
            current_paragraph.clear()

    for line in lines:
        stripped = line.strip()

        if not stripped:
            flush_paragraph()
            continue

        # Markdown 标题
        heading_match = re.match(r'^(#{1,6})\s+(.+)$', stripped)
        if heading_match:
            flush_paragraph()
            level = len(heading_match.group(1))
            elements.append({
                'type': 'heading',
                'level': level,
                'text': heading_match.group(2).strip()
            })
            continue

        # 列表项（无序或有序）
        list_match = re.match(r'^[-*]\s+(.+)$', stripped)
        ordered_match = re.match(r'^\d+[.、]\s*(.+)$', stripped)
        if list_match:
            flush_paragraph()
            elements.append({
                'type': 'list_item',
                'text': list_match.group(1).strip(),
                'ordered': False
            })
            continue
        if ordered_match:
            flush_paragraph()
            elements.append({
                'type': 'list_item',
                'text': ordered_match.group(1).strip(),
                'ordered': True
            })
            continue

        # 普通文本行，累积为段落
        current_paragraph.append(stripped)

    flush_paragraph()
    return elements


def apply_inline_formatting(paragraph, text):
    """
    处理行内 Markdown 格式（粗体、斜体、行内代码）。
    将格式化的文本添加到段落中。
    """
    # 简单的行内格式处理
    # 匹配 **粗体**, *斜体*, `代码`
    pattern = r'(\*\*(.+?)\*\*|\*(.+?)\*|`(.+?)`)'
    parts = re.split(pattern, text)

    i = 0
    while i < len(parts):
        part = parts[i]
        if part is None:
            i += 1
            continue

        if i + 1 < len(parts) and parts[i] and parts[i].startswith('**'):
            # 粗体
            run = paragraph.add_run(parts[i + 1])
            run.bold = True
            i += 3
        elif i + 1 < len(parts) and parts[i] and parts[i].startswith('*') and not parts[i].startswith('**'):
            # 斜体
            run = paragraph.add_run(parts[i + 1] if i + 1 < len(parts) else '')
            run.italic = True
            i += 3
        elif i + 1 < len(parts) and parts[i] and parts[i].startswith('`'):
            # 行内代码
            run = paragraph.add_run(parts[i + 1] if i + 1 < len(parts) else '')
            run.font.name = 'Courier New'
            i += 3
        else:
            if part:
                paragraph.add_run(part)
            i += 1


def generate_docx(template_path, content_data, output_path):
    """
    基于模版生成最终的 docx 文件。

    策略：
    1. 打开模版文件
    2. 清除模版中的占位内容（保留样式定义）
    3. 按章节顺序写入新内容
    """
    doc = Document(template_path)

    # 获取样式信息
    normal_style = find_normal_style(doc)

    # 清除模版中的现有正文内容，保留页眉页脚和样式
    # 保存第一个段落的格式信息作为参考
    body = doc.element.body

    # 移除所有段落和表格（保留 sectPr 等格式元素）
    for child in list(body):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag in ('p', 'tbl'):
            body.remove(child)

    sections = content_data.get('sections', [])

    for section in sections:
        title = section.get('title', '')
        level = section.get('level', 1)
        content = section.get('content', '')

        # 添加章节标题
        heading_style = find_heading_style(doc, level)
        try:
            heading_para = doc.add_paragraph(title, style=heading_style)
        except KeyError:
            # 如果样式不存在，手动创建标题段落
            heading_para = doc.add_paragraph(title)
            run = heading_para.runs[0] if heading_para.runs else heading_para.add_run(title)
            run.bold = True
            size_map = {1: 22, 2: 18, 3: 16, 4: 14, 5: 12}
            run.font.size = Pt(size_map.get(level, 12))

        # 解析并添加章节正文内容
        if content:
            elements = parse_markdown_content(content)
            list_counter = 0

            for elem in elements:
                if elem['type'] == 'heading':
                    # 子标题：模版标题层级 + Markdown 标题层级
                    sub_level = min(level + elem['level'], 9)
                    sub_style = find_heading_style(doc, sub_level)
                    try:
                        doc.add_paragraph(elem['text'], style=sub_style)
                    except KeyError:
                        p = doc.add_paragraph(elem['text'])
                        if p.runs:
                            p.runs[0].bold = True
                    list_counter = 0

                elif elem['type'] == 'list_item':
                    list_counter += 1
                    # 使用 List Bullet 或 List Number 样式
                    if elem.get('ordered', False):
                        try:
                            p = doc.add_paragraph(style='List Number')
                        except KeyError:
                            p = doc.add_paragraph()
                        p.add_run(f'{list_counter}. {elem["text"]}')
                    else:
                        try:
                            p = doc.add_paragraph(style='List Bullet')
                        except KeyError:
                            p = doc.add_paragraph()
                        p.add_run(f'• {elem["text"]}')
                    # 设置缩进
                    p.paragraph_format.left_indent = Cm(1)

                elif elem['type'] == 'paragraph':
                    try:
                        p = doc.add_paragraph(style=normal_style)
                    except KeyError:
                        p = doc.add_paragraph()
                    apply_inline_formatting(p, elem['text'])
                    # 设置首行缩进（中文排版习惯）
                    p.paragraph_format.first_line_indent = Pt(24)
                    list_counter = 0

    # 保存输出文件
    doc.save(output_path)
    return {
        'status': 'success',
        'output_path': output_path,
        'total_sections': len(sections)
    }


def main():
    if len(sys.argv) < 4:
        print(json.dumps({
            'error': '参数不足',
            'usage': 'python3 generate_docx.py <模版文件路径> <内容JSON文件路径> <输出文件路径>'
        }, ensure_ascii=False, indent=2))
        sys.exit(1)

    template_path = sys.argv[1]
    content_path = sys.argv[2]
    output_path = sys.argv[3]

    try:
        content_data = load_content(content_path)
        result = generate_docx(template_path, content_data, output_path)
        print(json.dumps(result, ensure_ascii=False, indent=2))
    except FileNotFoundError as e:
        print(json.dumps({
            'error': f'文件不存在: {str(e)}',
            'suggestion': '请检查模版文件和内容文件的路径是否正确'
        }, ensure_ascii=False, indent=2))
        sys.exit(1)
    except json.JSONDecodeError as e:
        print(json.dumps({
            'error': f'内容 JSON 文件格式错误: {str(e)}',
            'suggestion': '请检查 JSON 文件的格式是否正确'
        }, ensure_ascii=False, indent=2))
        sys.exit(1)
    except Exception as e:
        print(json.dumps({
            'error': f'生成文档时出错: {str(e)}',
            'type': type(e).__name__
        }, ensure_ascii=False, indent=2))
        sys.exit(1)


if __name__ == '__main__':
    main()
