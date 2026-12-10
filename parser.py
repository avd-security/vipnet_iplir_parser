"""Парсер логов терминала с с конфигурацией iplir.conf узлов ViPNet и экспортом в Excel."""

import os
import re
import shutil
import subprocess
from typing import Dict, List, Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# Шаблоны управляющих последовательностей терминала, ip, префикса
ANSI_ESCAPE_RE = re.compile(r'\x1B\[[0-9;]*[a-zA-Z]')
IPV4_RE = re.compile(r'\b(?:\d{1,3}\.){3}\d{1,3}\b')
VPN_PREFIX_RE = re.compile(r'VPN-\d{4}\s*')

# выбор файла выгрузки через GUI-диалог (tkinter/Zenity/KDialog) или консоль.
def select_file() -> str:
    try:
        from tkinter import Tk, filedialog
        root = Tk()
        root.withdraw()
        path = filedialog.askopenfilename(
            title="Выберите файл выгрузки",
            filetypes=(("Log и Conf файлы", "*.log *.conf *.txt"), ("Все файлы", "*.*"))
        )
        root.destroy()
        return path
    except Exception:
        pass

    if shutil.which('zenity'):
        res = subprocess.run(
            ['zenity',
             '--file-selection',
             '--title=Выберите файл выгрузки',
             '--file-filter=*.log *.conf *.txt',
             '--file-filter=*'],
            capture_output=True,
            text=True
        )
        return res.stdout.strip()

    elif shutil.which('kdialog'):
        res = subprocess.run(
            ['kdialog',
             '--getopenfilename',
             '.',
             '*.log *.conf | Файлы конфигурации'],
            capture_output=True,
            text=True
        )
        return res.stdout.strip()

    raw_path = input("Введите полный путь к файлу выгрузки: ").strip().strip('"\'')
    # Если не введен путь - пустая строка
    if not raw_path:
        return ""

    return os.path.abspath(os.path.expanduser(raw_path))

# Функция показывает информационное или ошибочное сообщение в GUI либо в консоли
def show_message(title: str, text: str, is_error: bool = False) -> None:
    try:
        from tkinter import Tk, messagebox
        root = Tk()
        root.withdraw()
        if is_error:
            messagebox.showerror(title, text, parent=root)
        else:
            messagebox.showinfo(title, text, parent=root)
        root.destroy()
        return
    except Exception:
        pass

    if shutil.which('zenity'):
        msg_type = '--error' if is_error else '--info'
        res = subprocess.run(
            ['zenity',
             msg_type,
             '--width=450',
             f'--title={title}',
             f'--text={text}'],
            stderr=subprocess.DEVNULL
        )
        return

    if shutil.which('kdialog'):
        msg_type = '--error' if is_error else '--msgbox'
        res = subprocess.run(
            ['kdialog',
             '--title',
             title,
             msg_type,
             text]
        )
        return

    prefix = "[ОШИБКА]" if is_error else "[ИНФО]"
    print(f"{prefix} {title}: {text}")

# Читает лог, перебирая типовые кодировки консольных выгрузок
def read_lines_auto_encoding(file_path: str) -> List[str]:
    for enc in ('koi8-r', 'utf-8', 'cp1251', 'cp866'):
        try:
            with open(file_path, 'r', encoding=enc) as f:
                return f.readlines()
        except UnicodeDecodeError:
            continue
    with open(file_path, 'r', encoding='koi8-r', errors='replace') as f:
        return f.readlines()

# Извлекает первый iPv4-адреса из строки конфигурации
def extract_ip(line: str) -> str:
    match = IPV4_RE.search(line)
    return match.group(0) if match else ""

# Проверяет обязательные поля узла и собирает строку таблицы
def finalize_node(node: Dict, index: int) -> Optional[List]:
    # Узлы без id, name или accessip считаем неполными и пропускаем
    if not (node.get('id') and node.get('name') and node.get('accessip')):
        return None

    return [
        index,
        node['id'],
        node['name'],
        node['accessip'],                           # Внутренний / виртуальный ip-адрес
        node.get('firewallip', '-'),                # Публичный ip-адрес видимости
        *(node.get('ip') or ['-'])                  # Реальный ip-адреса интерфейсов (кажды в своем столбце)
    ]

# Разбирает лог выгрузки iplir.conf и возвращает список строк для таблицы
def parse_iplir_log(file_path: str) -> List[List]:
    lines = read_lines_auto_encoding(file_path)
    parsed_nodes: List[List] = []
    current_node: Dict = {}

    for raw_line in lines:
        line = ANSI_ESCAPE_RE.sub('', raw_line).strip()
        if not line or '--More--' in line:
            continue

        # Каждая новая секция узла начинается с 'id='
        if line.startswith('id='):
            row = finalize_node(current_node, len(parsed_nodes) + 1)
            if row:
                parsed_nodes.append(row)
            current_node = {'id': line.split('id=', 1)[1].strip()}
            continue

        if not current_node.get('id'):
            continue

        if line.startswith('name=') and 'name' not in current_node:
            val = line.split('name=', 1)[1]
            val = VPN_PREFIX_RE.sub('', val).strip()
            current_node['name'] = val

        elif line.startswith('ip='):
            ip_val = extract_ip(line)
            if ip_val:
                ip_list = current_node.setdefault('ip', [])
                if ip_val not in ip_list:
                    ip_list.append(ip_val)

        elif line.startswith('accessip=') and 'accessip' not in current_node:
            acc_val = extract_ip(line)
            if acc_val:
                current_node['accessip'] = acc_val

        elif line.startswith('firewallip=') and 'firewallip' not in current_node:
            fw_val = extract_ip(line)
            if fw_val:
                current_node['firewallip'] = fw_val

    last_row = finalize_node(current_node, len(parsed_nodes) + 1)
    if last_row:
        parsed_nodes.append(last_row)

    return parsed_nodes

# Сохраняет разобранные узлы в отформатированный XLSX-файл с автофильтром.
def save_to_excel(rows: List[List], output_path: str) -> None:
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = 'IPLIR'

    max_cols = max((len(row) for row in rows), default=6)
    max_cols = max(max_cols, 6)

    headers = [
        '№ п/п',
        'ID',
        'Имя узла',
        'Внутренний IP-адрес',
        'Публичный IP-адрес',
        'Реальные IP-адреса'
    ]
    sheet.append(headers)

    # При нескольких реальных ip объединяем заголовок столбцов интерфейсов, начиная с F
    if max_cols > 6:
        sheet.merge_cells(start_row=1, start_column=6, end_row=1, end_column=max_cols)

    header_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')   # Заливка
    header_font = Font(color='FFFFFF', bold=True)
    for col_idx in range(1, max_cols + 1):
        cell = sheet.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    sheet.row_dimensions[1].height = 35

    for row in rows:
        sheet.append(row)

    fixed_widths = {
        'A': 8,
        'B': 15,
        'C': 50,
        'D': 24,
        'E': 24
    }
    for col_letter, width in fixed_widths.items():
        sheet.column_dimensions[col_letter].width = width

    for col_idx in range(6, max_cols + 1):
        col_letter = get_column_letter(col_idx)
        sheet.column_dimensions[col_letter].width = 18

    sheet.auto_filter.ref = f"A1:{get_column_letter(max_cols)}{sheet.max_row}"
    sheet.freeze_panes = 'A2'

    book.save(output_path)

# Запускает полный цикл выбора лога, парсинга и сохранения результата в Excel
def main() -> None:
    file_path = select_file()
    if not file_path:
        show_message("Отмена",
                     "Файл выгрузки не выбран. Программа завершена.",
                     is_error=True)
        return

    output_dir = os.path.dirname(file_path)
    output_path = os.path.normpath(os.path.join(output_dir, 'iplir.xlsx'))

    nodes = parse_iplir_log(file_path)
    if not nodes:
        show_message("Ошибка парсинга",
                     "Не удалось найти ни одного валидного узла в файле.\n Проверьте формат выгрузки.",
                     is_error=True)
        return

    try:
        save_to_excel(nodes, output_path)
    except PermissionError:
        show_message("Ошибка сохранения",
                     f"Нет доступа к файлу: \n{output_path}\n\nЗакройте файл в Excel и попробуйте снова.",
                     is_error=True)
        return
    except Exception as e:
        show_message("Ошибка сохранения",
                     f"Не удалось сохранить файл:\n{e}",
                     is_error=True)
        return

    show_message("Готово!",
                 f"Обработка успешно завершена.\n\n"
                 f"Найдено узлов: {len(nodes)}\n"
                 f"Файл сохранен: \n{output_path}",
                 is_error=False)

if __name__ == '__main__':
    main()
