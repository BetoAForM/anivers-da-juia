#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from docx import Document
import json

def read_docx(filepath):
    """Read a .docx file and extract all text content"""
    doc = Document(filepath)

    content = {
        'paragraphs': [],
        'tables': []
    }

    # Extract paragraphs
    for para in doc.paragraphs:
        if para.text.strip():
            content['paragraphs'].append(para.text)

    # Extract tables
    for table in doc.tables:
        table_data = []
        for row in table.rows:
            row_data = [cell.text for cell in row.cells]
            table_data.append(row_data)
        content['tables'].append(table_data)

    return content

if __name__ == '__main__':
    filepath = '/vercel/sandbox/uploads/[ADM]ANO1C2B4S27A4APALUNO.docx'
    content = read_docx(filepath)

    print("=== CONTEÚDO DO DOCUMENTO ===\n")

    for i, para in enumerate(content['paragraphs'], 1):
        print(f"{para}")
        print()

    if content['tables']:
        print("\n=== TABELAS ===\n")
        for i, table in enumerate(content['tables'], 1):
            print(f"Tabela {i}:")
            for row in table:
                print("  | " + " | ".join(row) + " |")
            print()
