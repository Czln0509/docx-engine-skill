# -*- coding: utf-8 -*-
"""Markdown -> CUMCM-formatted docx.

Usage:  python build.py input.md output.docx [--pdf]
"""
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, '..', 'assets', 'template_cumcm.docx')

sys.path.insert(0, HERE)
import postprocess  # noqa: E402


def build(md_path, docx_path, pdf=False):
    md_path = os.path.abspath(md_path)
    docx_path = os.path.abspath(docx_path)
    cmd = [
        'pandoc', md_path,
        '-f', 'markdown+east_asian_line_breaks+tex_math_dollars',
        '-t', 'docx',
        '--reference-doc', TEMPLATE,
        '-o', docx_path,
    ]
    subprocess.run(cmd, check=True)
    print('pandoc: ok ->', docx_path)
    postprocess.main(docx_path)
    if pdf:
        import verify
        verify.main(docx_path)


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if a != '--pdf']
    build(args[0], args[1], pdf='--pdf' in sys.argv)
