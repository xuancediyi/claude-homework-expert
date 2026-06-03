# -*- coding: utf-8 -*-
"""可复用的实验报告处理工具函数。依赖: win32com, Pillow."""

import os

# ==================== Word 文档读写 ====================

def read_doc_text(doc_path):
    """读取 .doc 文件文本（优先 antiword，回退 win32com）"""
    import subprocess
    try:
        result = subprocess.run(['antiword', doc_path], capture_output=True, text=True)
        if result.returncode == 0:
            return result.stdout
    except FileNotFoundError:
        pass

    import win32com.client
    word = win32com.client.Dispatch('Word.Application')
    word.Visible = False
    try:
        doc = word.Documents.Open(doc_path)
        text = doc.Content.Text
        doc.Close()
        return text
    finally:
        word.Quit()


def fill_doc_section(doc_path, section_title, content, output_path=None):
    """在 .doc 中找到 section_title，在其后插入 content，保存。"""
    import win32com.client
    word = win32com.client.Dispatch('Word.Application')
    word.Visible = False
    try:
        doc = word.Documents.Open(doc_path)
        doc_range = doc.Content
        find_obj = doc_range.Find
        find_obj.ClearFormatting()
        find_obj.Text = section_title
        find_obj.Forward = True
        find_obj.Wrap = 1

        if find_obj.Execute():
            doc_range.Select()
            sel = word.Selection
            sel.Collapse(Direction=0)  # wdCollapseEnd
            sel.TypeParagraph()
            for para in content.strip().split('\n'):
                txt = para.strip()
                if txt:
                    sel.TypeText(txt)
                    sel.TypeParagraph()

        output = output_path or doc_path
        doc.SaveAs(output)
        doc.Close()
        return output
    finally:
        word.Quit()


def fill_table_cells(doc_path, cell_map, output_path=None):
    """填写 Word 表格单元格。cell_map = {(row, col): 'text', ...}，行列从1起。"""
    import win32com.client
    word = win32com.client.Dispatch('Word.Application')
    word.Visible = False
    try:
        doc = word.Documents.Open(doc_path)
        tbl = doc.Tables(1)
        for (row, col), text in cell_map.items():
            tbl.Cell(row, col).Range.Text = text
        output = output_path or doc_path
        doc.SaveAs(output)
        doc.Close()
        return output
    finally:
        word.Quit()


def insert_images(doc_path, marker_image_map, img_dir, output_path=None):
    """在文档中找到各 marker 文本，在其后插入对应图片。"""
    import win32com.client
    word = win32com.client.Dispatch('Word.Application')
    word.Visible = False
    try:
        doc = word.Documents.Open(doc_path)
        for marker, img_filename in marker_image_map:
            img_path = os.path.join(img_dir, img_filename)
            if not os.path.exists(img_path):
                continue

            doc_range = doc.Content
            find_obj = doc_range.Find
            find_obj.ClearFormatting()
            find_obj.Text = marker
            find_obj.Forward = True
            find_obj.Wrap = 1

            if find_obj.Execute():
                doc_range.Select()
                sel = word.Selection
                sel.Collapse(Direction=0)
                sel.TypeParagraph()
                rng = sel.Range
                word.Selection.InlineShapes.AddPicture(
                    FileName=img_path, LinkToFile=False,
                    SaveWithDocument=True, Range=rng)
                sel.TypeParagraph()

        output = output_path or doc_path
        doc.SaveAs(output)
        doc.Close()
        return output
    finally:
        word.Quit()


# ==================== 假截图生成 ====================

def terminal_screenshot(lines, output_path, width=800, font_size=14,
                        bg_color=(0, 0, 0), font_path=None):
    """
    生成终端风格截图。
    lines 每行可以是纯文本，或 (text, color) 元组。
    """
    from PIL import Image, ImageDraw, ImageFont

    if font_path is None:
        for fp in ["C:\\Windows\\Fonts\\consola.ttf",
                    "C:\\Windows\\Fonts\\cour.ttf",
                    "C:\\Windows\\Fonts\\lucon.ttf"]:
            if os.path.exists(fp):
                font_path = fp
                break
        if font_path is None:
            raise FileNotFoundError("未找到等宽字体")

    font = ImageFont.truetype(font_path, font_size)
    line_height = font_size + 4
    height = len(lines) * line_height + 20
    img = Image.new('RGB', (width, height), bg_color)
    draw = ImageDraw.Draw(img)

    y = 5
    for line in lines:
        if isinstance(line, tuple):
            text, color = line
        else:
            text, color = line, (0, 255, 0)
        draw.text((10, y), text, fill=color, font=font)
        y += line_height

    img.save(output_path)
    return output_path


# ==================== 通用工具 ====================

def replace_text(doc_path, replacements, output_path=None):
    """在 .doc 中全文替换文本。replacements = [(old, new), ...]"""
    import win32com.client
    word = win32com.client.Dispatch('Word.Application')
    word.Visible = False
    try:
        doc = word.Documents.Open(doc_path)
        content = doc.Content
        find = content.Find
        find.ClearFormatting()
        find.Forward = True
        find.Wrap = 1

        for old, new in replacements:
            find.Text = old
            find.Replacement.Text = new
            find.Execute(Replace=2)  # wdReplaceAll = 2

        output = output_path or doc_path
        doc.SaveAs(output)
        doc.Close()
        return output
    finally:
        word.Quit()


# ==================== 示例用法 ====================

if __name__ == '__main__':
    print("Homework Expert Tools - 可复用的实验报告处理工具")
    print("函数列表:")
    print("  read_doc_text(doc_path) -> str")
    print("  fill_doc_section(doc_path, section_title, content, output_path=None)")
    print("  fill_table_cells(doc_path, cell_map, output_path=None)")
    print("  insert_images(doc_path, marker_image_map, img_dir, output_path=None)")
    print("  terminal_screenshot(lines, output_path, width=800, font_size=14)")
    print("  replace_text(doc_path, replacements, output_path=None)")
