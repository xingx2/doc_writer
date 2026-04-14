#!/usr/bin/env python3
"""
解析参考材料文件，提取文本内容。
支持格式：.docx, .pptx, .pdf, .txt, .md
输出：按来源文件分段标注的结构化文本。

如果内容过长，将写入临时文件并输出文件路径。
"""

import sys
import os
import json
import tempfile
from pathlib import Path


def parse_docx(file_path):
    """解析 docx 文件，提取全部文本内容。"""
    from docx import Document
    doc = Document(file_path)
    paragraphs = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if text:
            style = para.style.name if para.style else 'Normal'
            paragraphs.append({
                'text': text,
                'style': style
            })

    # 同时提取表格内容
    tables_content = []
    for table_idx, table in enumerate(doc.tables):
        rows_data = []
        for row in table.rows:
            row_text = [cell.text.strip() for cell in row.cells]
            rows_data.append(row_text)
        if rows_data:
            tables_content.append({
                'table_index': table_idx,
                'rows': rows_data
            })

    return {
        'paragraphs': paragraphs,
        'tables': tables_content
    }


def parse_pptx(file_path):
    """解析 pptx 文件，按幻灯片提取文本内容。"""
    from pptx import Presentation
    prs = Presentation(file_path)
    slides_content = []

    for slide_idx, slide in enumerate(prs.slides):
        slide_texts = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    text = para.text.strip()
                    if text:
                        slide_texts.append(text)
            if shape.has_table:
                table = shape.table
                for row in table.rows:
                    row_text = [cell.text.strip() for cell in row.cells]
                    slide_texts.append(' | '.join(row_text))

        if slide_texts:
            slides_content.append({
                'slide_number': slide_idx + 1,
                'content': slide_texts
            })

    return {'slides': slides_content}


def parse_text(file_path):
    """解析纯文本文件（.txt, .md）。"""
    encodings = ['utf-8', 'gbk', 'gb2312', 'gb18030', 'latin-1']
    for enc in encodings:
        try:
            with open(file_path, 'r', encoding=enc) as f:
                content = f.read()
            return {'text': content}
        except (UnicodeDecodeError, UnicodeError):
            continue
    raise ValueError(f'无法以支持的编码格式读取文件: {file_path}')


def parse_pdf(file_path):
    """解析 PDF 文件，按页提取文本内容。"""
    import fitz  # PyMuPDF
    doc = fitz.open(file_path)
    pages_content = []

    for page_idx in range(len(doc)):
        page = doc[page_idx]
        text = page.get_text().strip()
        if text:
            pages_content.append({
                'page_number': page_idx + 1,
                'content': text
            })

    doc.close()
    return {'pages': pages_content}


def parse_file(file_path):
    """根据文件扩展名选择合适的解析方式。"""
    ext = Path(file_path).suffix.lower()
    parsers = {
        '.docx': parse_docx,
        '.pptx': parse_pptx,
        '.pdf': parse_pdf,
        '.txt': parse_text,
        '.md': parse_text,
        '.text': parse_text,
    }

    parser = parsers.get(ext)
    if parser is None:
        return {
            'error': f'不支持的文件格式: {ext}',
            'supported_formats': list(parsers.keys())
        }

    return parser(file_path)


def format_output(file_path, parsed_content):
    """将解析结果格式化为可读的文本。"""
    lines = []
    filename = os.path.basename(file_path)
    lines.append(f'===== 来源文件: {filename} =====')
    lines.append(f'文件路径: {file_path}')
    lines.append('')

    if 'error' in parsed_content:
        lines.append(f'[错误] {parsed_content["error"]}')
        lines.append('')
        return '\n'.join(lines)

    if 'paragraphs' in parsed_content:
        # docx 格式
        for para in parsed_content['paragraphs']:
            if 'heading' in para['style'].lower() or '标题' in para['style']:
                lines.append(f'## {para["text"]}')
            else:
                lines.append(para['text'])
            lines.append('')

        if parsed_content.get('tables'):
            lines.append('--- 表格内容 ---')
            for table in parsed_content['tables']:
                lines.append(f'[表格 {table["table_index"] + 1}]')
                for row in table['rows']:
                    lines.append(' | '.join(row))
                lines.append('')

    elif 'pages' in parsed_content:
        # pdf 格式
        for page in parsed_content['pages']:
            lines.append(f'--- 第 {page["page_number"]} 页 ---')
            lines.append(page['content'])
            lines.append('')

    elif 'slides' in parsed_content:
        # pptx 格式
        for slide in parsed_content['slides']:
            lines.append(f'--- 第 {slide["slide_number"]} 页 ---')
            for text in slide['content']:
                lines.append(text)
            lines.append('')

    elif 'text' in parsed_content:
        # 纯文本格式
        lines.append(parsed_content['text'])
        lines.append('')

    lines.append(f'===== 文件结束: {filename} =====')
    lines.append('')
    return '\n'.join(lines)


def scan_directory(dir_path):
    """扫描目录，返回所有支持格式的文件路径。"""
    supported_exts = {'.docx', '.pptx', '.pdf', '.txt', '.md', '.text'}
    files = []
    for root, dirs, filenames in os.walk(dir_path):
        # 跳过隐藏目录
        dirs[:] = [d for d in dirs if not d.startswith('.')]
        for fname in sorted(filenames):
            if fname.startswith('.') or fname.startswith('~$'):
                continue
            if Path(fname).suffix.lower() in supported_exts:
                files.append(os.path.join(root, fname))
    return files


def main():
    if len(sys.argv) < 2:
        print(json.dumps({
            'error': '请提供参考材料的文件路径或目录路径作为参数',
            'usage': 'python3 parse_materials.py <路径1> [路径2] ...'
        }, ensure_ascii=False, indent=2))
        sys.exit(1)

    all_files = []
    for path in sys.argv[1:]:
        if os.path.isdir(path):
            files = scan_directory(path)
            if not files:
                print(f'[警告] 目录 {path} 中未找到支持格式的文件', file=sys.stderr)
            all_files.extend(files)
        elif os.path.isfile(path):
            all_files.append(path)
        else:
            print(f'[警告] 路径不存在: {path}', file=sys.stderr)

    if not all_files:
        print(json.dumps({
            'error': '未找到任何可解析的文件',
            'paths_checked': sys.argv[1:]
        }, ensure_ascii=False, indent=2))
        sys.exit(1)

    # 解析所有文件并格式化输出
    output_parts = []
    output_parts.append(f'共找到 {len(all_files)} 个参考材料文件：')
    for f in all_files:
        output_parts.append(f'  - {f}')
    output_parts.append('')
    output_parts.append('=' * 60)
    output_parts.append('')

    for file_path in all_files:
        try:
            parsed = parse_file(file_path)
            formatted = format_output(file_path, parsed)
            output_parts.append(formatted)
        except Exception as e:
            output_parts.append(f'===== 来源文件: {os.path.basename(file_path)} =====')
            output_parts.append(f'[解析错误] {type(e).__name__}: {str(e)}')
            output_parts.append('')

    full_output = '\n'.join(output_parts)

    # 如果输出内容过长（超过 100KB），写入临时文件
    MAX_STDOUT_SIZE = 100 * 1024
    if len(full_output.encode('utf-8')) > MAX_STDOUT_SIZE:
        tmp_file = tempfile.NamedTemporaryFile(
            mode='w', suffix='_materials.txt', delete=False,
            encoding='utf-8', prefix='doc_writer_'
        )
        tmp_file.write(full_output)
        tmp_file.close()
        print(json.dumps({
            'status': 'content_saved_to_file',
            'message': '参考材料内容已保存到临时文件（内容过长，无法直接输出到标准输出）',
            'file_path': tmp_file.name,
            'total_files': len(all_files),
            'total_size_bytes': len(full_output.encode('utf-8'))
        }, ensure_ascii=False, indent=2))
    else:
        print(full_output)


if __name__ == '__main__':
    main()
