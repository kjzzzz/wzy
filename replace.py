import os
from docx import Document

def replace_text_in_docx(doc_path, old_text, new_text, preserve_runs=True):
    """
    Load a .docx, replace occurrences while trying to preserve formatting.
    If preserve_runs is True (default) replace inside each run so run-level
    formatting is preserved. Occurrences spanning multiple runs may not be found.
    If preserve_runs is False, do a full-paragraph replacement (may lose formatting).
    Returns True if file was modified.
    """
    doc = Document(doc_path)
    changed = False

    def replace_in_paragraph(paragraph):
        nonlocal changed
        if preserve_runs:
            for run in paragraph.runs:
                if old_text in run.text:
                    run.text = run.text.replace(old_text, new_text)
                    changed = True
        else:
            full = paragraph.text
            new_full = full.replace(old_text, new_text)
            if new_full != full:
                # replace paragraph content with single run (may lose varied run formatting)
                # clear existing runs' text
                for run in paragraph.runs:
                    run.text = ''
                if paragraph.runs:
                    paragraph.runs[0].text = new_full
                else:
                    paragraph.add_run(new_full)
                changed = True

    # paragraphs in body
    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph)

    # paragraphs in tables (use table.cells)
    for table in doc.tables:
        for cell in table._cells:
            for paragraph in cell.paragraphs:
                replace_in_paragraph(paragraph)

    # optional: headers/footers could be handled similarly if needed

    if changed:
        doc.save(doc_path)
    return changed

def replace_in_folder(folder, old_text, new_text, recursive=True):
    """
    Replace old_text with new_text in all .docx files in folder.
    If recursive is True, include subfolders.
    Returns (changed_count, total_docx_count).
    """
    changed = []
    if recursive:
        for root, dirs, files in os.walk(folder):
            for name in files:
                if name.lower().endswith('.docx'):
                    path = os.path.join(root, name)
                    try:
                        if replace_text_in_docx(path, old_text, new_text):
                            changed.append(name)
                    except Exception:
                        # ignore problematic files but continue
                        pass
    else:
        for name in os.listdir(folder):
            if name.lower().endswith('.docx'):
                path = os.path.join(folder, name)
                try:
                    if replace_text_in_docx(path, old_text, new_text):
                        changed.append(name)
                except Exception:
                    pass
    return changed

if __name__ == '__main__':
    # keep original behavior when run directly
    replace_text_in_docx(r"C:\Users\Administrator\Desktop\test\6 控股股东或实际控制人承诺书.docx", '身份证', '不好')