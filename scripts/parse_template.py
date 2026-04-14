#!/usr/bin/env python3
"""
解析 docx 模版文件，提取目录结构和章节写作要求。
输出 JSON 格式的章节信息。
"""

import sys
import json
from docx import Document
from docx.oxml.ns import qn


def extract_sections(doc_path):
    """
    从 docx 模版中提取章节结构。

    识别逻辑：
    1. 通过段落样式名称识别标题层级（Heading 1, Heading 2 等）
    2. 标题之后、下一个标题之前的所有正文内容视为该章节的写作要求/指导
    3. 同时检测中文标题样式（标题 1, 标题 2 等）
    """
    doc = Document(doc_path)
    sections = []
    current_section = None

    # 标题样式名称到层级的映射
    heading_styles = {}
    for i in range(1, 10):
        heading_styles[f'Heading {i}'] = i
        heading_styles[f'heading {i}'] = i
        heading_styles[f'标题 {i}'] = i
        heading_styles[f'标题{i}'] = i
        # 处理可能的 toc 样式
        heading_styles[f'toc {i}'] = None  # toc 样式跳过
        heading_styles[f'TOC {i}'] = None

    for para in doc.paragraphs:
        style_name = para.style.name if para.style else ''
        text = para.text.strip()

        if not text:
            continue

        # 判断是否为标题段落
        level = None

        # 方式1：通过样式名称判断
        for style_key, lvl in heading_styles.items():
            if style_name == style_key:
                level = lvl
                break

        # 方式2：通过 outline level 判断（从段落 XML 中提取）
        if level is None:
            try:
                pPr = para._element.find(qn('w:pPr'))
                if pPr is not None:
                    outlineLvl = pPr.find(qn('w:outlineLvl'))
                    if outlineLvl is not None:
                        ol = int(outlineLvl.get(qn('w:val')))
                        if 0 <= ol <= 8:
                            level = ol + 1
            except Exception:
                pass

        # 方式3：通过样式名称中包含 heading 关键字判断
        if level is None and style_name:
            lower_style = style_name.lower()
            for i in range(1, 10):
                if f'heading {i}' in lower_style or f'标题 {i}' in lower_style or f'标题{i}' in lower_style:
                    level = i
                    break

        if level is not None and level is not False:
            # 保存上一个章节
            if current_section is not None:
                sections.append(current_section)

            current_section = {
                'title': text,
                'level': level,
                'style_name': style_name,
                'requirements': '',
                'content_guide': ''
            }
        else:
            # 正文内容，附加到当前章节的写作要求中
            if current_section is not None:
                if current_section['requirements']:
                    current_section['requirements'] += '\n' + text
                else:
                    current_section['requirements'] = text

    # 保存最后一个章节
    if current_section is not None:
        sections.append(current_section)

    return sections


def extract_styles_info(doc_path):
    """
    提取模版中使用的样式信息，用于后续生成 docx 时保持格式一致。
    """
    doc = Document(doc_path)
    styles_used = set()

    for para in doc.paragraphs:
        if para.style:
            styles_used.add(para.style.name)

    return list(styles_used)


def main():
    if len(sys.argv) < 2:
        print(json.dumps({
            'error': '请提供 docx 模版文件的路径作为参数',
            'usage': 'python3 parse_template.py <模版文件路径>'
        }, ensure_ascii=False, indent=2))
        sys.exit(1)

    doc_path = sys.argv[1]

    try:
        sections = extract_sections(doc_path)
        styles = extract_styles_info(doc_path)

        result = {
            'template_path': doc_path,
            'total_sections': len(sections),
            'styles_used': styles,
            'sections': sections
        }

        print(json.dumps(result, ensure_ascii=False, indent=2))

    except FileNotFoundError:
        print(json.dumps({
            'error': f'文件不存在: {doc_path}',
            'suggestion': '请检查文件路径是否正确'
        }, ensure_ascii=False, indent=2))
        sys.exit(1)
    except Exception as e:
        print(json.dumps({
            'error': f'解析模版时出错: {str(e)}',
            'type': type(e).__name__
        }, ensure_ascii=False, indent=2))
        sys.exit(1)


if __name__ == '__main__':
    main()
