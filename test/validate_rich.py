# -*- coding: utf-8 -*-
"""Structural check for generated docx files (run with the bundled Python).

Usage: python validate_rich.py <file.docx> [more.docx ...]
"""
import io
import sys
import zipfile

from docx import Document

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

for path in sys.argv[1:]:
    with zipfile.ZipFile(path) as archive:
        zip_ok = archive.testzip() is None
        parts = archive.namelist()
    document = Document(path)
    section = document.sections[0]
    print(
        '%s: zip_ok=%s paragraphs=%d tables=%d shapes=%d media=%d footer=%r' % (
            path.split('\\')[-1].split('/')[-1],
            zip_ok,
            len(document.paragraphs),
            len(document.tables),
            len(document.inline_shapes),
            len([name for name in parts if name.startswith('word/media/')]),
            ' '.join(p.text for p in section.footer.paragraphs),
        )
    )
    print('  styles:', ', '.join(sorted(s.name for s in document.styles if s.type == 1))[:200])
    print('  first paragraphs:', [p.text[:30] for p in document.paragraphs[:5]])
