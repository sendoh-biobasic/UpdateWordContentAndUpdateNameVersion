import os
import re
import copy
import win32com.client as win32
from docx import Document


# -------------------------------
# 📌 Step 1: 先把 .doc 转成 .docx
# -------------------------------
def batch_convert_doc_to_docx(folder):
    """Convert all .doc files in folder to .docx using Word COM (pywin32)."""
    word = win32.gencache.EnsureDispatch('Word.Application')
    word.Visible = False
    word.DisplayAlerts = 0  # 不弹窗

    for filename in os.listdir(folder):
        if filename.lower().endswith(".doc") and not filename.lower().endswith(".docx") and not filename.startswith("~$"):
            doc_path = os.path.join(folder, filename)
            docx_path = os.path.splitext(doc_path)[0] + ".docx"

            try:
                doc = word.Documents.Open(doc_path)
                doc.SaveAs(docx_path, FileFormat=16)  # 16 = wdFormatXMLDocument (.docx)
                doc.Close()
                print(f"✅ Converted: {filename} → {os.path.basename(docx_path)}")
            except Exception as e:
                print(f"❌ Failed to convert {filename}: {e}")

    word.Quit()


# -------------------------------
# 📌 Step 2: 表格替换逻辑
# -------------------------------
def clear_and_copy_table(target_tbl, template_tbl):
    """Clear target table rows and copy rows from template table."""
    for row in list(target_tbl.rows):
        row._tr.getparent().remove(row._tr)

    for row in template_tbl.rows:
        new_row = copy.deepcopy(row._tr)
        target_tbl._tbl.append(new_row)


def replace_specific_tables(target_doc: Document, template_tables: list):
    """Replace 'Equipment #' and 'pH Standards' tables in target_doc with template ones."""
    equipment_template, ph_template = template_tables

    for tbl in target_doc.tables:
        first_cell_text = tbl.cell(0, 0).text.strip().lower()

        if first_cell_text.startswith("equipment"):
            clear_and_copy_table(tbl, equipment_template)
            print("🔄 Replaced Equipment table")

        elif first_cell_text.startswith("ph standards"):
            clear_and_copy_table(tbl, ph_template)
            print("🔄 Replaced pH Standards table")


# -------------------------------
# 📌 Step 3: 页脚替换
# -------------------------------
def set_footer(document: Document, footer_text: str):
    """Replace footer text in all sections (remove old ones first)."""
    for section in document.sections:
        footer = section.footer
        footer.is_linked_to_previous = False

        for para in list(footer.paragraphs):
            p_element = para._element
            p_element.getparent().remove(p_element)

        footer.add_paragraph(footer_text)


# -------------------------------
# 📌 Step 4: 移除空白页
# -------------------------------
def remove_blank_pages(document: Document):
    """Remove only real blank pages without affecting normal spacing."""
    body = document._body._element
    elements = list(body)

    remove_list = []

    for i, el in enumerate(elements):
        if el.tag.endswith("p"):
            texts = [t.text for t in el.iter() if t.text]
            is_empty = not texts or all(t.strip() == "" for t in texts)

            has_page_break = any(
                br.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}type") == "page"
                for br in el.findall(".//w:br", namespaces={"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"})
            )

            if is_empty and i == len(elements) - 1:
                remove_list.append(el)
            elif has_page_break and i == len(elements) - 1:
                remove_list.append(el)
            elif is_empty:
                if i + 1 < len(elements):
                    next_el = elements[i + 1]
                    if next_el.tag.endswith("p"):
                        next_texts = [t.text for t in next_el.iter() if t.text]
                        next_is_empty = not next_texts or all(t.strip() == "" for t in next_texts)
                        if next_is_empty:
                            remove_list.append(el)

    for el in remove_list:
        body.remove(el)


# -------------------------------
# 📌 Step 5: 文件重命名
# -------------------------------
def rename_file(filename):
    """Rename logic for versioning."""
    name, ext = os.path.splitext(filename)

    match = re.search(r'v3\.\d+', name, re.IGNORECASE)
    if match:
        updated_name = re.sub(r'v3\.\d+', 'v4.0', name, flags=re.IGNORECASE)
    elif 'v4.0' not in name.lower():
        updated_name = name + '_v4.0'
    else:
        updated_name = name

    return updated_name + ext


# -------------------------------
# 📌 Step 6: 主流程
# -------------------------------
def update_all_docs(template_path, target_folder, footer_text):
    if not os.path.exists(template_path):
        print(f"❌ Template file not found: {template_path}")
        return

    if not os.path.isdir(target_folder):
        print(f"❌ Invalid folder path: {target_folder}")
        return

    # Step 1: Convert old .doc to .docx
    batch_convert_doc_to_docx(target_folder)

    # Load tables from template (equipment + pH standards)
    template_doc = Document(template_path)
    template_tables = template_doc.tables[:2]

    if len(template_tables) < 2:
        print("❌ Template file must contain at least two tables.")
        return

    # Step 2: Process each .docx file
    for filename in os.listdir(target_folder):
        if filename.lower().endswith(".docx") and not filename.startswith("~$"):
            file_path = os.path.join(target_folder, filename)

            try:
                doc = Document(file_path)

                replace_specific_tables(doc, template_tables)
                set_footer(doc, footer_text)
                remove_blank_pages(doc)

                doc.save(file_path)

                clean_doc = Document(file_path)
                remove_blank_pages(clean_doc)
                clean_doc.save(file_path)

                new_filename = rename_file(filename)
                new_file_path = os.path.join(target_folder, new_filename)

                if new_filename != filename:
                    os.rename(file_path, new_file_path)
                    print(f"✅ Updated and renamed: {filename} → {new_filename}")
                else:
                    print(f"✅ Updated: {filename} (name unchanged)")

            except Exception as e:
                print(f"❌ Error processing {filename}: {e}")


# -------------------------------
# 🔧 用法
# -------------------------------
template_docx = r"C:\Users\User\Desktop\设备update.docx"  # 模板文件 (必须是 .docx)
target_folder = r"C:\Users\User\Desktop\Try"
footer_text = "WI 04 Content 4.0 2025.08.29"

update_all_docs(template_docx, target_folder, footer_text)
