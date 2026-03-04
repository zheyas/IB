#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Тестовое задание 2: Разработка поисковика для данных в различных документах.

Скрипт выполняет:
1. Генерацию тестового хранилища файлов разных форматов (docx, xlsx, pdf, txt, а также архивы zip, rar, 7z)
2. Краулинг хранилища: обход всех файлов, извлечение текстового содержимого, метаданных.
3. Сохранение результатов в CSV.
4. Создание базы данных SQLite с полнотекстовым поиском (FTS5) и импорт данных.
5. (Дополнительно) Простой графический интерфейс для поиска по базе.

Для работы необходимы библиотеки:
- python-docx
- openpyxl
- PyPDF2
- rarfile (требует установленной утилиты unrar)
- py7zr
- faker
- fpdf

Установка: pip install python-docx openpyxl PyPDF2 rarfile py7zr faker fpdf
"""

import os
import csv
import zipfile
import rarfile
import py7zr
import datetime
import shutil
import tempfile
import random
from pathlib import Path
from faker import Faker
from docx import Document
from openpyxl import Workbook
from openpyxl import load_workbook
import PyPDF2
import sqlite3

# Конфигурация
ROOT_DIR = "test_files"          # корневая папка хранилища
CSV_FILE = "files_index.csv"     # выходной CSV файл
DB_FILE = "search_index.db"      # файл базы данных SQLite

fake = Faker('en_US')            # генератор текста на английском (для совместимости с fpdf)

# ------------------------------------------------------------
# 1. ГЕНЕРАЦИЯ ТЕСТОВОГО ХРАНИЛИЩА
# ------------------------------------------------------------

def ensure_dir(path):
    """Создаёт директорию, если её нет."""
    Path(path).mkdir(parents=True, exist_ok=True)

def generate_text_file(path, content):
    """Создаёт текстовый файл с заданным содержимым."""
    with open(path, 'w', encoding='utf-8') as f:
        f.write(content)

def generate_docx_file(path, content):
    """Создаёт DOCX файл с заданным содержимым."""
    doc = Document()
    doc.add_paragraph(content)
    doc.save(path)

def generate_xlsx_file(path, content):
    """Создаёт XLSX файл с заданным содержимым. Каждая строка — отдельная ячейка."""
    wb = Workbook()
    ws = wb.active
    lines = content.split('\n')
    for i, line in enumerate(lines, 1):
        ws[f'A{i}'] = line
    wb.save(path)

def generate_pdf_file(path, content):
    """Создаёт PDF файл с заданным содержимым (использует fpdf, поддерживает только латиницу)."""
    from fpdf import FPDF
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Arial", size=12)
    # Разбиваем длинный текст на строки
    lines = content.split('\n')
    for line in lines:
        pdf.multi_cell(0, 10, line)
    pdf.output(path)

def generate_archive_zip(path, files_to_archive):
    """Создаёт ZIP архив, содержащий указанные файлы."""
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as zipf:
        for file in files_to_archive:
            zipf.write(file, arcname=os.path.basename(file))

def generate_archive_rar(path, files_to_archive):
    """Создаёт RAR архив через системную команду (требуется установленный rar)."""
    try:
        import subprocess
        file_list = ' '.join(files_to_archive)
        cmd = f'rar a {path} {file_list}'
        subprocess.run(cmd, shell=True, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception as e:
        print(f"Не удалось создать RAR архив (rar не установлен?): {e}. Пропускаем.")

def generate_archive_7z(path, files_to_archive):
    """Создаёт 7z архив с помощью py7zr."""
    with py7zr.SevenZipFile(path, 'w') as archive:
        for file in files_to_archive:
            archive.write(file, os.path.basename(file))

def generate_test_repository():
    """Создаёт набор тестовых файлов и архивов."""
    print("Генерация тестового хранилища...")
    ensure_dir(ROOT_DIR)

    # Поддиректории
    subdirs = ['docs', 'sheets', 'pdfs', 'archives', 'mixed']
    for d in subdirs:
        ensure_dir(os.path.join(ROOT_DIR, d))

    # Генерируем текстовые файлы
    for i in range(3):
        content = fake.text(max_nb_chars=500)
        generate_text_file(os.path.join(ROOT_DIR, 'mixed', f'test_{i}.txt'), content)

    # Генерируем DOCX файлы
    for i in range(2):
        content = fake.text(max_nb_chars=800)
        generate_docx_file(os.path.join(ROOT_DIR, 'docs', f'doc_{i}.docx'), content)

    # Генерируем XLSX файлы
    for i in range(2):
        content = '\n'.join([fake.sentence() for _ in range(10)])
        generate_xlsx_file(os.path.join(ROOT_DIR, 'sheets', f'sheet_{i}.xlsx'), content)

    # Генерируем PDF файлы
    for i in range(2):
        content = fake.text(max_nb_chars=600)
        generate_pdf_file(os.path.join(ROOT_DIR, 'pdfs', f'doc_{i}.pdf'), content)

    # Создадим несколько файлов для архивации
    files_for_archive = []
    for i in range(2):
        p = os.path.join(ROOT_DIR, 'mixed', f'for_archive_{i}.txt')
        generate_text_file(p, fake.text(max_nb_chars=300))
        files_for_archive.append(p)

    # ZIP архив
    zip_path = os.path.join(ROOT_DIR, 'archives', 'test.zip')
    generate_archive_zip(zip_path, files_for_archive)

    # RAR архив (если возможно)
    rar_path = os.path.join(ROOT_DIR, 'archives', 'test.rar')
    generate_archive_rar(rar_path, files_for_archive)

    # 7z архив
    seven_path = os.path.join(ROOT_DIR, 'archives', 'test.7z')
    generate_archive_7z(seven_path, files_for_archive)

    print("Генерация завершена.")

# ------------------------------------------------------------
# 2. КРАУЛЕР: ОБХОД ФАЙЛОВ И ИЗВЛЕЧЕНИЕ ТЕКСТА
# ------------------------------------------------------------

def extract_text_from_docx(filepath):
    """Извлекает текст из DOCX файла."""
    try:
        doc = Document(filepath)
        return '\n'.join([para.text for para in doc.paragraphs])
    except Exception as e:
        return f"[Ошибка извлечения DOCX: {e}]"

def extract_text_from_xlsx(filepath):
    """Извлекает текст из XLSX файла (все ячейки, объединённые через пробел)."""
    try:
        wb = load_workbook(filepath, data_only=True)
        text = []
        for sheet in wb.worksheets:
            for row in sheet.iter_rows(values_only=True):
                for cell in row:
                    if cell is not None:
                        text.append(str(cell))
        return ' '.join(text)
    except Exception as e:
        return f"[Ошибка извлечения XLSX: {e}]"

def extract_text_from_pdf(filepath):
    """Извлекает текст из PDF файла."""
    try:
        with open(filepath, 'rb') as f:
            reader = PyPDF2.PdfReader(f)
            text = []
            for page in reader.pages:
                page_text = page.extract_text()
                if page_text:
                    text.append(page_text)
            return '\n'.join(text)
    except Exception as e:
        return f"[Ошибка извлечения PDF: {e}]"

def extract_text_from_txt(filepath):
    """Извлекает текст из обычного текстового файла."""
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            return f.read()
    except Exception as e:
        return f"[Ошибка чтения TXT: {e}]"

def process_file(filepath):
    """
    Определяет тип файла по расширению и извлекает текст.
    Возвращает кортеж (filepath, filename, extension, content, mtime).
    """
    ext = os.path.splitext(filepath)[1].lower()
    filename = os.path.basename(filepath)
    mtime = datetime.datetime.fromtimestamp(os.path.getmtime(filepath)).isoformat()

    if ext == '.docx':
        content = extract_text_from_docx(filepath)
    elif ext == '.xlsx':
        content = extract_text_from_xlsx(filepath)
    elif ext == '.pdf':
        content = extract_text_from_pdf(filepath)
    elif ext == '.txt':
        content = extract_text_from_txt(filepath)
    else:
        content = f"[Неподдерживаемый тип файла: {ext}]"

    return (filepath, filename, ext, content, mtime)

def extract_archive(archive_path, temp_dir):
    """
    Распаковывает архив (zip, rar, 7z) во временную директорию.
    Возвращает список распакованных файлов.
    """
    extracted_files = []
    ext = os.path.splitext(archive_path)[1].lower()
    try:
        if ext == '.zip':
            with zipfile.ZipFile(archive_path, 'r') as zipf:
                zipf.extractall(temp_dir)
                extracted_files = [os.path.join(temp_dir, name) for name in zipf.namelist()]
        elif ext == '.rar':
            with rarfile.RarFile(archive_path, 'r') as rarf:
                rarf.extractall(temp_dir)
                extracted_files = [os.path.join(temp_dir, name) for name in rarf.namelist()]
        elif ext == '.7z':
            with py7zr.SevenZipFile(archive_path, 'r') as szf:
                szf.extractall(temp_dir)
                extracted_files = [os.path.join(temp_dir, f.filename) for f in szf.list()]
        else:
            print(f"Неизвестный формат архива: {archive_path}")
    except Exception as e:
        print(f"Ошибка распаковки {archive_path}: {e}")
    return extracted_files

def crawl_repository(root_dir):
    """
    Рекурсивно обходит root_dir, обрабатывает все файлы.
    Для архивов распаковывает во временную папку и обрабатывает содержимое.
    Возвращает список записей для CSV.
    """
    records = []
    processed = set()

    with tempfile.TemporaryDirectory() as tmpdir:
        for dirpath, dirnames, filenames in os.walk(root_dir):
            for fname in filenames:
                full_path = os.path.join(dirpath, fname)
                if full_path in processed:
                    continue
                processed.add(full_path)

                ext = os.path.splitext(fname)[1].lower()
                if ext in ('.zip', '.rar', '.7z'):
                    print(f"Обработка архива: {full_path}")
                    extracted = extract_archive(full_path, tmpdir)
                    for extracted_file in extracted:
                        if os.path.isfile(extracted_file):
                            record = process_file(extracted_file)
                            records.append(record)
                    # Добавляем запись о самом архиве (содержимое - список файлов)
                    archive_content = f"Архив содержит: {', '.join([os.path.basename(f) for f in extracted])}"
                    records.append((full_path, fname, ext, archive_content,
                                    datetime.datetime.fromtimestamp(os.path.getmtime(full_path)).isoformat()))
                else:
                    record = process_file(full_path)
                    records.append(record)
    return records

def save_to_csv(records, csv_file):
    """Сохраняет список записей в CSV файл."""
    with open(csv_file, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow(['file_path', 'file_name', 'file_type', 'content', 'modified'])
        writer.writerows(records)
    print(f"Сохранено {len(records)} записей в {csv_file}")

# ------------------------------------------------------------
# 3. РАБОТА С БАЗОЙ ДАННЫХ (SQLite FTS5)
# ------------------------------------------------------------

def create_fts_table(db_path):
    """Создаёт таблицу с полнотекстовым поиском FTS5."""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.execute("CREATE VIRTUAL TABLE IF NOT EXISTS files_fts USING fts5(file_path, file_name, file_type, content, modified)")
    conn.commit()
    conn.close()

def import_csv_to_db(csv_file, db_path):
    """Импортирует данные из CSV в FTS-таблицу."""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    with open(csv_file, 'r', encoding='utf-8') as f:
        reader = csv.reader(f)
        next(reader)  # пропускаем заголовок
        for row in reader:
            if len(row) == 5:
                cursor.execute("INSERT INTO files_fts (file_path, file_name, file_type, content, modified) VALUES (?, ?, ?, ?, ?)", row)
    conn.commit()
    conn.close()
    print(f"Данные импортированы в базу {db_path}")

def search_db(db_path, query):
    """Выполняет полнотекстовый поиск и возвращает результаты."""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.execute("SELECT file_name, file_path, snippet(files_fts, -1, '<<', '>>', '...', 10) FROM files_fts WHERE files_fts MATCH ? ORDER BY rank", (query,))
    results = cursor.fetchall()
    conn.close()
    return results

# ------------------------------------------------------------
# 4. ГРАФИЧЕСКИЙ ИНТЕРФЕЙС ДЛЯ ПОИСКА (ДОПОЛНИТЕЛЬНО)
# ------------------------------------------------------------

def launch_gui(db_path):
    """Запускает простой графический интерфейс для поиска."""
    import tkinter as tk
    from tkinter import scrolledtext, messagebox

    def do_search():
        query = entry.get().strip()
        if not query:
            messagebox.showwarning("Пустой запрос", "Введите слово для поиска.")
            return
        results = search_db(db_path, query)
        result_text.delete(1.0, tk.END)
        if results:
            for r in results[:20]:  # показываем до 20 результатов
                result_text.insert(tk.END, f"Файл: {r[0]}\nПуть: {r[1]}\nФрагмент: {r[2]}\n\n")
        else:
            result_text.insert(tk.END, "Ничего не найдено.")

    root = tk.Tk()
    root.title("Поиск по документам")
    root.geometry("800x600")

    frame = tk.Frame(root)
    frame.pack(pady=10)

    tk.Label(frame, text="Поисковый запрос:").pack(side=tk.LEFT)
    entry = tk.Entry(frame, width=50)
    entry.pack(side=tk.LEFT, padx=5)
    entry.bind("<Return>", lambda e: do_search())
    tk.Button(frame, text="Найти", command=do_search).pack(side=tk.LEFT)

    result_text = scrolledtext.ScrolledText(root, wrap=tk.WORD, width=90, height=30)
    result_text.pack(padx=10, pady=10, fill=tk.BOTH, expand=True)

    root.mainloop()

# ------------------------------------------------------------
# ОСНОВНАЯ ПРОГРАММА
# ------------------------------------------------------------

def main():
    # Шаг 1: генерация тестовых файлов
    generate_test_repository()

    # Шаг 2: краулинг и создание CSV
    print("Начинаем краулинг...")
    records = crawl_repository(ROOT_DIR)
    save_to_csv(records, CSV_FILE)

    # Шаг 3: создание БД и импорт
    print("Создание базы данных SQLite с FTS5...")
    create_fts_table(DB_FILE)
    import_csv_to_db(CSV_FILE, DB_FILE)

    print("\nСкрипт завершён. Сгенерированные файлы находятся в папке", ROOT_DIR)
    print("CSV файл:", CSV_FILE)
    print("База данных:", DB_FILE)

if __name__ == "__main__":
    main()
    # После выполнения всех шагов предложим открыть GUI
    answer = input("\nОткрыть графический интерфейс для поиска? (y/n): ").strip().lower()
    if answer == 'y':
        launch_gui(DB_FILE)
