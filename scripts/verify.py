# -*- coding: utf-8 -*-
"""Open docx with Word COM, update all fields (SEQ numbers, TOC),
save, and export a PDF next to it for visual verification.

Usage:  python verify.py path/to/doc.docx
"""
import os
import sys

import pythoncom
import win32com.client


def main(docx_path):
    docx_path = os.path.abspath(docx_path)
    pdf_path = os.path.splitext(docx_path)[0] + '.pdf'
    pythoncom.CoInitialize()
    word = win32com.client.DispatchEx('Word.Application')
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc = word.Documents.Open(docx_path, ReadOnly=False,
                                  AddToRecentFiles=False)
        try:
            for story in doc.StoryRanges:
                story.Fields.Update()
            for toc in doc.TablesOfContents:
                toc.Update()
            doc.Repaginate()
            doc.Save()
            doc.ExportAsFixedFormat(pdf_path, 17)  # wdExportFormatPDF
            print('fields updated, pdf ->', pdf_path)
        finally:
            doc.Close(False)
    finally:
        word.Quit()
        pythoncom.CoUninitialize()
    return pdf_path


if __name__ == '__main__':
    main(sys.argv[1])
