# -*- coding: utf-8 -*-
"""
Создание списка обозначений по файлам папки (с выбором папки в окне).

Сканирует выбранную папку (по умолчанию рекурсивно), извлекает из имён
файлов обозначение и наименование вида:
    АБВГ.711121.222_Крышка.m3d
    АБВГ.203511.222СБ_Линза в оправе.cdw
    АБВГ.202361.222-01ГЧ_Объектив ОЗК-22-К.cdw
и формирует книгу Excel с колонками:
    № | Обозначение (старое) | Наименование (старое) |
    Обозначение (новое) | Наименование (новое)

«Обозначение (новое)» заполняется шаблоном: изменяемая часть (номер после
второй точки, вместе с исполнением) заменяется на XXX, код документа
сохраняется. Например:
    АБВГ.711121.222       -> АБВГ.711121.XXX
    АБВГ.203511.222СБ     -> АБВГ.203511.XXXСБ
    АБВГ.202361.222-01ГЧ  -> АБВГ.202361.XXXГЧ
«Наименование (новое)» изначально заполняется как «Наименование (старое)».

Имя выходного файла: «Список обозначений <обозначение сборки>.xlsx», где
обозначение сборки берётся из имени выбранной папки (или родительской),
иначе — из главной модели (СБ) в папке.

Использование:
    python create_designation_list.py                  # окно выбора папки
    python create_designation_list.py ПАПКА [-o ФАЙЛ.xlsx]
            [--overwrite] [--no-recursive] [--ext .m3d,.a3d,.cdw,.spw,.pdf]
            [--placeholder XXX]

Файлы *.bak, ~$*, Thumbs.db игнорируются. Существующий выходной файл без
--overwrite не перезаписывается (при автоматическом имени добавляется « (2)»).
"""

title = "KRenaming"
ver = "v26.12.1"

import argparse
import copy
import datetime
import json
import os
from pathlib import Path
import re
import shutil
import sys
import tempfile
import time
import traceback
from collections import Counter
from functools import lru_cache

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

try:
    import send2trash
except Exception:
    send2trash = None

try:
    from updater import start_update_check
except Exception:
    start_update_check = None


def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except AttributeError:
        base_path = os.path.abspath(os.path.dirname(sys.argv[0]))
    return os.path.join(base_path, relative_path)


def is_exe():
    return os.path.splitext(os.path.abspath(sys.argv[0]))[1].lower() == '.exe'


def cleanup_old_backup():
    old_path = sys.argv[0] + ".old"
    if not os.path.exists(old_path):
        return
    try:
        if send2trash:
            send2trash.send2trash(old_path)
        else:
            os.remove(old_path)
    except Exception:
        pass


def cleanup_new_exe():
    if not is_exe():
        return
    current_exe = sys.argv[0]
    dir_name = os.path.dirname(current_exe)
    new_exe_path = os.path.join(dir_name, f"{title}_new.exe")
    if os.path.exists(new_exe_path):
        try:
            if send2trash:
                send2trash.send2trash(new_exe_path)
            else:
                os.remove(new_exe_path)
        except Exception:
            pass


def launch_new_version(exe_path):
    import subprocess
    env = {}
    for key in ('SYSTEMROOT', 'SYSTEMDRIVE', 'WINDIR', 'TEMP', 'TMP',
                'USERPROFILE', 'APPDATA', 'LOCALAPPDATA', 'HOMEDRIVE',
                'HOMEPATH', 'PROGRAMDATA'):
        if key in os.environ:
            env[key] = os.environ[key]
    path_env = os.environ.get('PATH', '')
    clean_path = [p for p in path_env.split(os.pathsep) if '_MEI' not in p]
    env['PATH'] = os.pathsep.join(clean_path)
    subprocess.Popen([exe_path], env=env,
                     creationflags=getattr(subprocess, 'DETACHED_PROCESS', 0),
                     close_fds=True)


pending_update = False
new_executable = None
_update_thread = None
_active_folder_dialog_title = None


def _close_native_dialog_by_title(title_text):
    """Закрывает нативное Windows-окно диалога по заголовку (для разблокировки main())."""
    if not title_text:
        return
    try:
        import ctypes
        user32 = ctypes.windll.user32
        WM_CLOSE = 0x0010

        def _enum(hwnd, _lparam):
            if not user32.IsWindowVisible(hwnd):
                return True
            length = user32.GetWindowTextLengthW(hwnd)
            if length <= 0:
                return True
            buf = ctypes.create_unicode_buffer(length + 1)
            user32.GetWindowTextW(hwnd, buf, length + 1)
            if buf.value == title_text:
                user32.PostMessageW(hwnd, WM_CLOSE, 0, 0)
            return True

        WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
        user32.EnumWindows(WNDENUMPROC(_enum), 0)
    except Exception:
        pass


def restart_program(new_exe):
    global pending_update, new_executable, _active_folder_dialog_title
    pending_update = True
    new_executable = new_exe
    # Если пользователь подтвердил обновление, закрываем окно выбора папки/модальные окна,
    # чтобы main() смог завершиться и запустить новую версию.
    try:
        _close_native_dialog_by_title(_active_folder_dialog_title)
    except Exception:
        pass
    try:
        from PyQt6.QtWidgets import QApplication
        app = QApplication.instance()
        if app is not None:
            for w in list(app.topLevelWidgets()):
                try:
                    if w.isModal():
                        w.close()
                except Exception:
                    pass
    except Exception:
        pass


DEFAULT_EXTS = ('.m3d', '.a3d', '.cdw', '.spw', '.pdf')
HEADERS = ['№', 'Обозначение (старое)', 'Наименование (старое)',
           'Обозначение (новое)', 'Наименование (новое)']
WIDTHS = {'A': 7.45, 'B': 24.72, 'C': 30.0, 'D': 24.0, 'E': 30.0}

# Обозначение: АБВГ.202361.222-01, АБВГ.203511.222СБ,
# АБВГ.202361.222-01ТБ-05, допускается пробел перед кодом (старые имена).
# Префикс обозначения: буквы/цифры (кириллица/латиница), например АБВГ, КМ, ABC.
DES_PREFIX = r'[A-ZА-ЯЁ][A-ZА-ЯЁ0-9]*'

DESIGNATION_RE = re.compile(
    r'^' + DES_PREFIX + r'\.[0-9XХ]+(?:\.[0-9XХ]+)+(?:-[0-9XХ]+)?(?:\s*[А-ЯЁA-Z][А-ЯЁA-Zа-яё0-9-]*)?$',
    re.IGNORECASE,
)
# Обозначение без кода документа: <ПРЕФИКС>.<6 цифр>.<номер>[-исполнение]
BASE_DESIGNATION_RE = re.compile(r'^(' + DES_PREFIX + r'\.[0-9XХ]+\.[0-9XХ]+(?:-[0-9XХ]+)?)', re.IGNORECASE)
# Код детали: <ПРЕФИКС>.<6 цифр>.<номер>[-исполнение]<код документа>
TEMPLATE_RE = re.compile(r'^(' + DES_PREFIX + r'\.[0-9XХ]+)\.[0-9XХ]+(?:-[0-9XХ]+)?(.*)$', re.IGNORECASE)
# Обозначение в любой части (в т.ч. основания АБВГ.202361.222-01С)
FOLDER_DESIGNATION_RE = re.compile(DES_PREFIX + r'\.[0-9XХ]+\.[0-9XХ]+(?:-[0-9XХ]+)?', re.IGNORECASE)
PARSED_DESIGNATION_RE = re.compile(
    r'^(' + DES_PREFIX + r'\.[0-9XХ]+\.[0-9XХ]+)(?:-([0-9XХ]+))?(.*)$',
    re.IGNORECASE,
)
XXX_PLACEHOLDER_RE = re.compile(r'(XXX|ХХХ)', re.IGNORECASE)

_NORM_COPY_RE = re.compile(r'\s*[—–-]\s*копия\b.*$', re.IGNORECASE)
_NORM_COPY_PAREN_RE = re.compile(r'\s*\(\s*копия\s*\)\s*$', re.IGNORECASE)
_NORM_COPY_WORD_RE = re.compile(r'\s+копия\s*$', re.IGNORECASE)
_NORM_NUM_PAREN_RE = re.compile(r'\s*\(\d+\)\s*$')
_NORM_NUM_RE = re.compile(r'\s+\d+\s*$')
_NORM_SPACES_RE = re.compile(r'\s+')


def normalize_name(name):
    """Убирает из наименования пометки копий и лишние пробелы."""
    s = name.strip()
    s = _NORM_COPY_RE.sub('', s)
    s = _NORM_COPY_PAREN_RE.sub('', s)
    s = _NORM_COPY_WORD_RE.sub('', s)
    s = _NORM_NUM_PAREN_RE.sub('', s)          # «... (1)»
    s = _NORM_NUM_RE.sub('', s)                # «... 2» (копия)
    return _NORM_SPACES_RE.sub(' ', s).strip()


def make_new_designation(des, placeholder='XXX'):
    """Шаблон нового обозначения: ...XXX[код документа]."""
    m = TEMPLATE_RE.match(des)
    if not m:
        return des
    prefix, suffix = m.group(1), m.group(2).strip()
    return f'{prefix}.{placeholder}{suffix}'


def natural_key(s):
    parts = re.split(r'(\d+)', s.lower())
    return [int(p) if p.isdigit() else p for p in parts]


def detect_assembly_designation(folder):
    """Обозначение главной сборки: из имени папки/родителя или из СБ-модели."""
    for path in (folder, os.path.dirname(os.path.normpath(folder))):
        name = os.path.basename(os.path.normpath(path))
        m = FOLDER_DESIGNATION_RE.search(name)
        if m:
            return m.group(0)
    cands = []
    try:
        entries = os.listdir(folder)
    except OSError:
        entries = []
    for fn in entries:
        low = fn.lower()
        if low.endswith('.bak') or fn.startswith('~$'):
            continue
        stem = os.path.splitext(fn)[0]
        if '_' not in stem:
            continue
        des = re.sub(r'\s+', ' ', stem.split('_', 1)[0]).strip()
        if not DESIGNATION_RE.match(des):
            continue
        if low.endswith('.a3d'):
            prio = 0 if re.search(r'[А-ЯЁA-Z]', des.split('.')[-1]) else 1
        elif low.endswith('.spw'):
            prio = 2
        else:
            continue
        cands.append((prio, des))
    if cands:
        cands.sort()
        m = BASE_DESIGNATION_RE.match(cands[0][1])
        if m:
            return m.group(1)
        return cands[0][1]
    return None


def default_output_path(folder):
    des = detect_assembly_designation(folder)
    name = f'Список обозначений {des}.xlsx' if des else 'Список обозначений.xlsx'
    return os.path.join(folder, name)


def unique_path(path):
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    i = 2
    while True:
        cand = f'{base} ({i}){ext}'
        if not os.path.exists(cand):
            return cand
        i += 1


def collect(folder, recursive=True, exts=None):
    """Возвращает список строк для Excel: обозначение, наименование и наличие файлов."""
    exts = {('.' + e.lower().lstrip('.')) for e in (exts or DEFAULT_EXTS)}
    found = {}
    presence = {}

    def _walk(root):
        try:
            entries = list(os.scandir(root))
        except OSError:
            return
        files = sorted([e for e in entries if e.is_file()], key=lambda e: e.name.lower())
        dirs = sorted([e for e in entries if e.is_dir()], key=lambda e: e.name.lower())
        for e in files:
            fn = e.name
            low = fn.lower()
            if low.endswith('.bak') or fn.startswith('~$') or low == 'thumbs.db':
                continue
            ext = os.path.splitext(fn)[1].lower()
            if ext not in exts:
                continue
            stem = os.path.splitext(fn)[0]
            if '_' not in stem:
                continue
            des, name = stem.split('_', 1)
            des = re.sub(r'\s+', ' ', des).strip()
            name = normalize_name(name)
            if not name or not DESIGNATION_RE.match(des):
                continue
            key = des.lower()
            rec = found.setdefault(key, {
                'designation': des,
                'names': Counter(),
                'has_model': False,
                'has_drawing': False,
                'has_spec': False,
                'has_a3d': False,
                'model_path': '',
                'link_path': '',
                '_link_kind': '',
                '_order': len(found),
            })
            rec['names'][name] += 1
            full = e.path
            base_key = _base_presence_key(des)
            pres = presence.setdefault(base_key, {
                'has_model': False, 'has_drawing': False, 'has_spec': False,
                'has_a3d': False, 'model_path': ''
            })
            if ext in ('.m3d', '.a3d'):
                rec['has_model'] = True
                pres['has_model'] = True
                if ext == '.a3d':
                    rec['has_a3d'] = True
                    pres['has_a3d'] = True
                if not rec['model_path'] or ext == '.m3d':
                    rec['model_path'] = full
                if not pres['model_path'] or ext == '.m3d':
                    pres['model_path'] = full
                if not rec.get('link_path'):
                    rec['link_path'] = full
                    rec['_link_kind'] = 'model'
            elif ext == '.cdw':
                rec['has_drawing'] = True
                pres['has_drawing'] = True
                # Ссылка на собственный чертёж приоритетна.
                rec['link_path'] = full
                rec['_link_kind'] = 'drawing'
            elif ext == '.spw':
                rec['has_spec'] = True
                pres['has_spec'] = True
                pres['has_a3d'] = True
                if rec.get('_link_kind') != 'drawing':
                    rec['link_path'] = full
                    rec['_link_kind'] = 'spec'
        if recursive:
            for d in dirs:
                _walk(d.path)

    _walk(folder)
    rows = []
    for rec in found.values():
        name = rec['names'].most_common(1)[0][0]
        base_key = _base_presence_key(rec['designation'])
        pres = presence.get(base_key, {})
        rows.append({
            'designation': rec['designation'],
            'name': name,
            # Цвет/наличие проверяем по базовому обозначению (без кода документа).
            'has_model': bool(pres.get('has_model')),
            'has_drawing': bool(pres.get('has_drawing')),
            'has_spec': bool(pres.get('has_spec')),
            'has_a3d': bool(pres.get('has_a3d')),
            'model_path': pres.get('model_path') or rec.get('model_path') or '',
            'link_path': rec.get('link_path') or rec.get('model_path') or '',
            '_order': rec.get('_order', 0),
        })
    rows.sort(key=lambda r: r.get('_order', 0))
    return rows


def _status_fill(has_model, has_drawing, has_spec=False, has_a3d=False, name=''):
    # Красный: нет модели.
    # Зелёный: есть всё.
    # Жёлтый: есть модель, но нет чертежа или (для сборки) СП.
    spec_required = bool(has_a3d or has_spec)
    # Исключение: "Упаковка" — чертёж не требуется (УЧ относится к другому обозначению).
    is_packaging = 'упаков' in str(name).lower()
    if not has_model:
        if has_drawing or has_spec:
            return PatternFill(fill_type='solid', fgColor='FFC7CE')  # red
        return None
    spec_ok = (not spec_required) or bool(has_spec)
    drawing_ok = bool(has_drawing) or is_packaging
    if has_model and drawing_ok and spec_ok:
        return PatternFill(fill_type='solid', fgColor='C6EFCE')  # green
    if has_model and (not drawing_ok or not spec_ok):
        return PatternFill(fill_type='solid', fgColor='FFEB9C')  # yellow
    return PatternFill(fill_type='solid', fgColor='FFEB9C')


def _apply_file_hyperlink(cell, path):
    if not path:
        return
    try:
        # Абсолютный путь (как в проводнике/Excel).
        cell.hyperlink = os.path.abspath(path)
        cell.value = cell.value  # keep display
        cell.font = Font(color='0563C1', underline='single')
    except Exception:
        pass


def write_workbook(rows, out_path, placeholder='XXX'):
    wb = Workbook()
    ws = wb.active
    ws.title = f'{title} {ver}'[:31]
    ws.append(HEADERS)
    for c in range(1, len(HEADERS) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal='center')
    for i, row in enumerate(rows, 1):
        if isinstance(row, dict):
            des = row.get('designation', '')
            name = row.get('name', '')
            has_model = bool(row.get('has_model'))
            has_drawing = bool(row.get('has_drawing'))
            has_spec = bool(row.get('has_spec'))
            has_a3d = bool(row.get('has_a3d'))
            link_path = row.get('link_path') or row.get('model_path') or ''
        else:
            des, name = row
            has_model = has_drawing = has_spec = has_a3d = False
            link_path = ''
        ws.append([i, des, name,
                   make_new_designation(des, placeholder), name])
        excel_row = i + 1
        fill = _status_fill(has_model, has_drawing, has_spec, has_a3d, name)
        for col in (2, 3):
            cell = ws.cell(row=excel_row, column=col)
            if fill:
                cell.fill = fill
        # При создании списка ссылка ставится на старое обозначение (колонка B).
        # Ссылка ведёт на папку с файлом.
        _apply_file_hyperlink(ws.cell(row=excel_row, column=2), os.path.dirname(link_path) if link_path else '')
    for col, w in WIDTHS.items():
        ws.column_dimensions[col].width = w
    # Примечание по цветам (вынесено в колонку H, чтобы не пересекаться с данными).
    legend = [
        ('H1', 'Примечание:', None),
        ('H2', 'Есть всё (деталь: 3D+чертёж; сборка: +СП)', 'C6EFCE'),
        ('H3', 'Нет чертежа или СП (для сборки)', 'FFEB9C'),
        ('H4', 'Нет модели', 'FFC7CE'),
        ('H5', 'Дублирование обозначения', None),
    ]
    thin = Side(style='thin')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=len(HEADERS)):
        for cell in row:
            cell.border = border
            if cell.row > 1 and cell.column == 1:
                cell.alignment = Alignment(horizontal='center')
    max_len = 0
    for addr, text, color in legend:
        cell = ws[addr]
        cell.value = text
        max_len = max(max_len, len(str(text)))
        if addr == 'H1':
            cell.font = Font(bold=True)
        if color:
            cell.fill = PatternFill(fill_type='solid', fgColor=color)
        if addr == 'H5':
            cell.font = Font(color='FFFF0000')
        cell.border = border
    ws.column_dimensions['G'].width = 28.0
    ws.column_dimensions['H'].width = max(12, max_len + 2)
    ws.freeze_panes = 'A2'
    # Условное форматирование: дубли в колонке "Обозначение (новое)" (D).
    try:
        from openpyxl.formatting.rule import FormulaRule
        dup_font = Font(color='FFFF0000')
        ws.conditional_formatting.add(
            'D2:D1048576',
            FormulaRule(formula=['AND(ROW(D2)>1,COUNTIF($D:$D,$D2)>1)'], font=dup_font))
    except Exception:
        pass
    try:
        from openpyxl.worksheet.table import Table, TableStyleInfo
        ref = f"A1:{chr(64+len(HEADERS))}{max(2, ws.max_row)}"
        table = Table(displayName='Таблица1', ref=ref)
        style = TableStyleInfo(name='TableStyleMedium2', showFirstColumn=False,
                               showLastColumn=False, showRowStripes=True, showColumnStripes=False)
        table.tableStyleInfo = style
        ws.add_table(table)
    except Exception:
        pass
    wb.save(out_path)


def shorten_path(path, max_len=70):
    path = str(path)
    if len(path) <= max_len:
        return path
    tail_len = max_len - 4
    return '...' + path[-tail_len:]


def _ensure_qapp():
    from PyQt6.QtWidgets import QApplication
    from PyQt6.QtGui import QIcon
    app = QApplication.instance()
    if app is None:
        app = QApplication(sys.argv)
    app.setApplicationName(f"{title} {ver}")
    icon_path = resource_path('icon.ico')
    if not os.path.exists(icon_path):
        icon_path = resource_path('cat.ico')
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))
    return app


def pick_folder(initial_dir):
    """Окно выбора папки для обработки."""
    global _active_folder_dialog_title
    from PyQt6.QtWidgets import QFileDialog
    from PyQt6.QtCore import QSettings
    app = _ensure_qapp()
    settings = QSettings(title, title)
    last_dir = settings.value('last_folder', '', type=str) or ''
    start_dir = last_dir if last_dir and os.path.isdir(last_dir) else initial_dir
    caption = f'{title} {ver}'
    _active_folder_dialog_title = caption
    try:
        folder = QFileDialog.getExistingDirectory(
            None,
            caption,
            start_dir,
        )
    finally:
        _active_folder_dialog_title = None
    if folder:
        settings.setValue('last_folder', folder)
        settings.sync()
    return folder or None

KIT_DOC_EXTS = ('.m3d', '.a3d', '.cdw', '.spw')
SYSTEM_REF_EXTS = ('.lat', '.lyt', '.rtw', '.tlb', '.dll', '.lib', '.kle')


def _text(value):
    if value is None:
        return ''
    return str(value).replace('\u00a0', ' ').strip()


def _cast(obj, interface):
    """Приводит COM-объект КОМПАС к нужному интерфейсу."""
    from win32com.client import CastTo
    return CastTo(obj, interface)


def des_key(value):
    """Ключ обозначения: без пробелов, в верхнем регистре."""
    if value is None:
        return ''
    return ''.join(str(value).replace('\u00a0', ' ').split()).upper()


def is_ignored_file(filename):
    low = filename.lower()
    return (low.endswith('.bak') or filename.startswith('~$')
            or low == 'thumbs.db')


@lru_cache(maxsize=8192)
def _parse_designation_cached(text):
    m = PARSED_DESIGNATION_RE.match(text)
    if not m:
        return {'full': text, 'base': text, 'exec': '', 'code': ''}
    return {
        'full': text,
        'base': m.group(1),
        'exec': m.group(2) or '',
        'code': m.group(3) or '',
    }


def parse_designation(value):
    """Разбирает обозначение на базу, исполнение и код документа."""
    text = ''.join(_text(value).split()).upper()
    return dict(_parse_designation_cached(text))


def basename_norm_key(filename):
    """Ключ имени файла без пробелов в обозначении."""
    stem, ext = os.path.splitext(filename)
    if '_' in stem:
        des, name = stem.split('_', 1)
    else:
        des, name = stem, ''
    return des_key(des) + '_' + name.lower() + ext.lower()


def find_existing_lists(folder):
    """Ищет файлы «Список обозначений …xlsx» в корне папки."""
    preferred = default_output_path(folder)
    found = []
    try:
        names = os.listdir(folder)
    except OSError:
        names = []
    for fn in names:
        low = fn.lower()
        if fn.startswith('~$') or low.endswith('.bak'):
            continue
        if not low.endswith('.xlsx'):
            continue
        if not fn.startswith('Список обозначений'):
            continue
        found.append(os.path.join(folder, fn))
    if not found:
        return []
    plain = [p for p in found
             if not re.search(r' \(\d+\)\.xlsx$', os.path.basename(p),
                              re.IGNORECASE)]
    found = plain or found
    found.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    pref_nc = os.path.normcase(preferred)
    found.sort(key=lambda p: 0 if os.path.normcase(p) == pref_nc else 1)
    return found


def find_existing_list(folder):
    """Возвращает основной список обозначений в корне папки."""
    items = find_existing_lists(folder)
    return items[0] if items else None


def confirm_list_choice(folder, candidates, gui_mode=False):
    """Если списков несколько — предупреждает и спрашивает подтверждение."""
    if not candidates:
        return None
    chosen = candidates[0]
    if len(candidates) == 1:
        return chosen
    names = '\n'.join(f'- {os.path.basename(p)}' for p in candidates[:10])
    if len(candidates) > 10:
        names += f'\n... и ещё {len(candidates) - 10}'
    msg = (f'В папке найдено несколько файлов списка обозначений ({len(candidates)}):\n'
           f'{names}\n\n'
           f'Будет использован:\n{os.path.basename(chosen)}\n\n'
           f'Продолжить?')
    if gui_mode:
        try:
            _ensure_qapp()
            from PyQt6.QtWidgets import QMessageBox
            res = QMessageBox.question(None, f'{title} {ver}', msg,
                                       QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                                       QMessageBox.StandardButton.Yes)
            return chosen if res == QMessageBox.StandardButton.Yes else None
        except Exception:
            return chosen
    _safe_print(msg)
    try:
        ans = input('Продолжить? [Y/n]: ').strip().lower()
    except Exception:
        ans = 'y'
    return chosen if ans in ('', 'y', 'yes', 'д', 'да') else None


def read_designation_list(path, placeholder='XXX'):
    """Читает B:E листа и возвращает строки старого/нового обозначения."""
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb.active
        rows = []
        warnings = []
        seen_old = {}
        seen_new = {}
        for row_no, values in enumerate(
                ws.iter_rows(min_row=2, min_col=2, max_col=5,
                             values_only=True), start=2):
            values = list(values) + [''] * (4 - len(values))
            old_des_raw = _text(values[0])
            old_name = _text(values[1])
            new_des_raw = _text(values[2])
            new_name = _text(values[3])
            if not any((old_des_raw, old_name, new_des_raw, new_name)):
                continue
            if not old_des_raw or not new_des_raw:
                warnings.append(
                    f'Строка {row_no}: не заполнены обозначения — пропущена')
                continue
            has_xxx = placeholder.lower() in new_des_raw.lower()
            if has_xxx:
                warnings.append(
                    f'Строка {row_no}: новое обозначение содержит '
                    f'{placeholder} ({new_des_raw})')
            old_des = re.sub(r'\s+', ' ', old_des_raw).strip()
            new_des = re.sub(r'\s+', '', new_des_raw)
            if not DESIGNATION_RE.match(old_des):
                warnings.append(
                    f'Строка {row_no}: некорректное старое обозначение '
                    f'«{old_des}» — пропущена')
                continue
            if not DESIGNATION_RE.match(new_des):
                warnings.append(
                    f'Строка {row_no}: некорректное новое обозначение '
                    f'«{new_des}» — пропущена')
                continue
            if not new_name:
                new_name = old_name
                if old_name:
                    warnings.append(
                        f'Строка {row_no}: не заполнено новое наименование, '
                        f'взято старое «{old_name}»')
            old_key = des_key(old_des)
            new_key = des_key(new_des)
            if old_key in seen_old:
                warnings.append(
                    f'Строка {row_no}: старое обозначение «{old_des}» уже '
                    f'задано в строке {seen_old[old_key]} — пропущена')
                continue
            if new_key in seen_new:
                if has_xxx:
                    # Дубликат XXX — временно оставим, потом авто-нумеруем.
                    pass
                else:
                    warnings.append(
                        f'Строка {row_no}: новое обозначение «{new_des}» уже '
                        f'задано в строке {seen_new[new_key]} — пропущена')
                    continue
            seen_old[old_key] = row_no
            seen_new[new_key] = row_no
            rows.append({
                'row': row_no,
                'old_des': old_des,
                'old_key': old_key,
                'old_name': old_name,
                'old_parsed': parse_designation(old_des),
                'new_des': new_des,
                'new_key': new_key,
                'new_name': new_name,
                'new_parsed': parse_designation(new_des),
            })
        return rows, warnings
    finally:
        wb.close()


def _auto_number_xxx_duplicates(rows, list_path=None, placeholder='XXX'):
    """Если новые обозначения с XXX повторяются - нумеруем XX1, XX2... и обновляем Excel."""
    groups = {}
    for row in rows:
        nd = _text(row.get('new_des', ''))
        if placeholder.lower() in nd.lower():
            k = des_key(nd)
            groups.setdefault(k, []).append(row)
    changed = []
    for k, items in groups.items():
        if len(items) < 2:
            continue
        used = set()
        for idx, row in enumerate(items, start=1):
            old_nd = row['new_des']
            n = idx
            candidate = XXX_PLACEHOLDER_RE.sub(lambda m: f'XX{n}', old_nd, count=1)
            while des_key(candidate) in used:
                n += 1
                candidate = XXX_PLACEHOLDER_RE.sub(lambda m: f'XX{n}', old_nd, count=1)
            used.add(des_key(candidate))
            if candidate != old_nd:
                row['new_des'] = candidate
                row['new_key'] = des_key(candidate)
                row['new_parsed'] = parse_designation(candidate)
                changed.append((row.get('row'), old_nd, candidate))
    if changed and list_path and os.path.exists(list_path):
        try:
            wb = load_workbook(list_path)
            ws = wb.active
            for row_no, _old_nd, new_nd in changed:
                if row_no:
                    ws.cell(row=int(row_no), column=4).value = new_nd
            wb.save(list_path)
            wb.close()
        except Exception:
            pass
    return rows, changed


class RenameMap:
    """Карта старых и новых обозначений/наименований и замена текста."""

    def __init__(self, rows):
        self.rows = rows
        self.row_by_old_key = {}
        self.des_map = {}
        self.base_map = {}
        for row in rows:
            self.row_by_old_key[row['old_key']] = row
            self.des_map[row['old_key']] = row['new_des']
            old_base_key = des_key(row['old_parsed']['base'])
            self.base_map[old_base_key] = row['new_parsed']['base']

        name_pairs = {}
        for row in rows:
            old_name = row['old_name']
            new_name = row['new_name']
            if old_name and new_name and old_name != new_name:
                name_pairs[old_name] = new_name
        self.name_pairs = sorted(name_pairs.items(),
                                 key=lambda item: len(item[0]), reverse=True)
        self.name_map = dict(self.name_pairs)
        self.new_names = sorted({row['new_name'] for row in rows
                                 if row['new_name']},
                                key=len, reverse=True)
        if self.name_pairs:
            self._name_rx = re.compile(
                '|'.join(re.escape(old) for old, _ in self.name_pairs))
        else:
            self._name_rx = None

        des_items = []
        for idx, row in enumerate(sorted(
                rows, key=lambda r: len(r['old_key']), reverse=True)):
            parts = row['old_des'].split()
            pattern = r'[ \t\u00a0]*'.join(re.escape(p) for p in parts)
            des_items.append((idx, pattern, row['new_des']))
        self._des_new = {idx: new_des for idx, _, new_des in des_items}
        if des_items:
            self._des_rx = re.compile(
                r'(?<![0-9A-Za-zА-Яа-яЁё])(?:'
                + '|'.join('(?P<d%d>%s)' % (idx, pattern)
                           for idx, pattern, _ in des_items)
                + r')(?![0-9A-Za-zА-Яа-яЁё])')
        else:
            self._des_rx = None

    def _protect_new_names(self, text):
        tokens = []
        for idx, name in enumerate(self.new_names):
            if name and name in text:
                token = '\x01N%d\x02' % idx
                text = text.replace(name, token)
                tokens.append((token, name))
        return text, tokens

    def _des_sub(self, match):
        return self._des_new[int(match.lastgroup[1:])]

    def _name_sub(self, match):
        return self.name_map.get(match.group(0), match.group(0))

    def transform(self, text):
        if not isinstance(text, str) or not text:
            return text
        protected, tokens = self._protect_new_names(text)
        if self._des_rx is not None:
            protected = self._des_rx.sub(self._des_sub, protected)
        if self._name_rx is not None:
            protected = self._name_rx.sub(self._name_sub, protected)
        for token, name in tokens:
            protected = protected.replace(token, name)
        return protected

    def lookup_designation(self, text):
        key = des_key(text)
        if key in self.des_map:
            return self.des_map[key]
        if key in self.base_map:
            return self.base_map[key]
        return None


def scan_kit(base):
    """Список папок и файлов комплекта относительно base (структура папок)."""
    dirs = []
    files = []

    def _walk(root, rel_root=''):
        try:
            entries = list(os.scandir(root))
        except OSError:
            return
        dir_entries = sorted([e for e in entries if e.is_dir()], key=lambda e: e.name.lower())
        file_entries = sorted([e for e in entries if e.is_file()], key=lambda e: e.name.lower())
        for e in file_entries:
            if is_ignored_file(e.name):
                continue
            files.append(os.path.join(rel_root, e.name) if rel_root else e.name)
        for e in dir_entries:
            rel = os.path.join(rel_root, e.name) if rel_root else e.name
            dirs.append(rel)
            _walk(e.path, rel)

    _walk(base, '')
    return dirs, files


def planned_filename(filename, rename_map):
    """Новое имя файла по обозначению и наименованию из списка."""
    stem, ext = os.path.splitext(filename)
    if '_' not in stem:
        return filename
    des_part, name_part = stem.split('_', 1)
    row = rename_map.row_by_old_key.get(des_key(des_part))
    if not row:
        return filename
    old_name = row['old_name']
    new_name = row['new_name']
    if old_name and name_part.strip().casefold() == old_name.strip().casefold():
        new_part = new_name or name_part
    else:
        new_part = rename_map.transform(name_part)
        if (old_name and new_name and new_name not in new_part
                and old_name.lower() in new_part.lower()):
            match = re.search(re.escape(old_name), new_part, re.IGNORECASE)
            if match:
                new_part = (new_part[:match.start()] + new_name
                            + new_part[match.end():])
    if not new_part.strip():
        new_part = name_part
    return row['new_des'] + '_' + new_part + ext


def plan_kit(base, rename_map):
    """План переименования файлов и папок (без изменений на диске)."""
    dirs, files = scan_kit(base)
    dir_map = {}
    dir_plans = []
    conflict_dirs = set()
    children = {}
    for dirname in dirs:
        children.setdefault(os.path.dirname(dirname), []).append(dirname)

    def depth(rel):
        return 0 if not rel else rel.count(os.sep) + 1

    for parent in sorted(children, key=depth):
        parent_new = dir_map.get(parent, parent)
        proposals = {}
        old_by_nc = {}
        for dirname in children[parent]:
            old_bn = os.path.basename(dirname)
            old_by_nc[os.path.normcase(old_bn)] = dirname
            proposed = rename_map.transform(old_bn).strip() or old_bn
            proposals[dirname] = proposed
        target_counts = Counter(os.path.normcase(v)
                                for v in proposals.values())
        for dirname in children[parent]:
            old_bn = os.path.basename(dirname)
            proposed = proposals[dirname]
            actual = old_bn
            if proposed != old_bn:
                sibling = old_by_nc.get(os.path.normcase(proposed))
                if target_counts[os.path.normcase(proposed)] > 1:
                    conflict_dirs.add(os.path.normcase(dirname))
                elif sibling is not None and sibling != dirname:
                    # Целевая папка уже существует рядом — не трогаем ни папку,
                    # ни её содержимое, чтобы не создать дубль.
                    conflict_dirs.add(dirname)
                    actual = old_bn
                else:
                    actual = proposed
            new_rel = (os.path.join(parent_new, actual)
                       if parent_new else actual)
            dir_map[dirname] = new_rel
            if actual != old_bn:
                dir_plans.append({
                    'old_rel': dirname,
                    'old_abs': os.path.join(base, dirname),
                    'new_bn': actual,
                    'final_rel': new_rel,
                })

    file_recs = []
    file_plans = []
    source_keys = set()
    for rel in files:
        old_abs = os.path.join(base, rel)
        source_keys.add(os.path.normcase(old_abs))
        parent_rel = os.path.dirname(rel)
        parent_conflict = os.path.normcase(parent_rel) in conflict_dirs
        new_parent_rel = dir_map.get(parent_rel, parent_rel)
        old_fn = os.path.basename(rel)
        new_fn = old_fn if parent_conflict else planned_filename(old_fn, rename_map)
        rec = {
            'old_abs': old_abs,
            'old_rel': rel,
            'old_fn': old_fn,
            'new_fn': new_fn,
            'parent_rel': parent_rel,
            'new_parent_rel': new_parent_rel,
            'renamed': False,
        }
        file_recs.append(rec)
        if new_fn != old_fn:
            file_plans.append({
                'rec': rec,
                'old_abs': old_abs,
                'dest_old_parent': os.path.join(os.path.dirname(old_abs),
                                                new_fn),
            })

    target_counts = Counter(os.path.normcase(plan['dest_old_parent'])
                            for plan in file_plans)
    accepted = []
    for plan in file_plans:
        src = plan['old_abs']
        dst = plan['dest_old_parent']
        if os.path.normcase(src) == os.path.normcase(dst):
            continue
        if target_counts[os.path.normcase(dst)] > 1:
            continue
        if os.path.exists(dst) and os.path.normcase(dst) not in source_keys:
            continue
        if not os.path.exists(src):
            continue
        accepted.append(plan)

    # Убираем конфликты с файлами, которые остаются на старом месте.
    moving = {os.path.normcase(plan['old_abs']) for plan in accepted}
    final_plans = []
    for plan in accepted:
        dst = plan['dest_old_parent']
        if (os.path.exists(dst)
                and os.path.normcase(dst) not in moving
                and os.path.normcase(dst) != os.path.normcase(plan['old_abs'])):
            continue
        final_plans.append(plan)
    accepted_keys = {os.path.normcase(plan['old_abs'])
                     for plan in final_plans}
    for rec in file_recs:
        rec['renamed'] = (os.path.normcase(rec['old_abs']) in accepted_keys
                          and rec['new_fn'] != rec['old_fn'])
        rec['final_fn'] = rec['new_fn'] if rec['renamed'] else rec['old_fn']
        rec['final_abs'] = (os.path.join(base, rec['new_parent_rel'],
                                         rec['final_fn'])
                            if rec['new_parent_rel']
                            else os.path.join(base, rec['final_fn']))

    return {
        'dirs': dirs,
        'files': files,
        'dir_map': dir_map,
        'dir_plans': dir_plans,
        'file_recs': file_recs,
        'file_plans': final_plans,
        'conflict_dirs': sorted(conflict_dirs),
    }


def make_work_dir(base):
    return ''


def backup_file(path, rel, work, log):
    return

def apply_kit_renames(base, plan, work, log):
    """Переименовывает файлы (двухфазно) и папки (снизу вверх)."""
    for rec in plan['file_recs']:
        if os.path.normcase(rec['final_abs']) != os.path.normcase(rec['old_abs']):
            backup_file(rec['old_abs'], rec['old_rel'], work, log)

    # Переименование в обратном порядке (от конца списка к началу).
    file_plans = list(reversed(plan['file_plans']))
    tmp_records = []
    for idx, item in enumerate(file_plans):
        old_abs = item['old_abs']
        tmp = os.path.join(os.path.dirname(old_abs),
                           f'.cod_tmp_{os.getpid()}_{idx}')
        try:
            os.rename(old_abs, tmp)
            tmp_records.append((item, tmp))
        except Exception as exc:
            log['warnings'].append(
                f'Не удалось переименовать {os.path.basename(old_abs)}: {exc}')
            item['failed'] = True

    for item, tmp in tmp_records:
        dst = item['dest_old_parent']
        rec = item['rec']
        try:
            os.rename(tmp, dst)
            rec['renamed'] = True
            log['renames'].append({
                'from': rec['old_rel'],
                'to': os.path.relpath(dst, base),
            })
        except Exception as exc:
            try:
                os.rename(tmp, item['old_abs'])
            except Exception:
                pass
            rec['renamed'] = False
            log['warnings'].append(
                f'Не удалось переименовать {rec["old_fn"]} в '
                f'{os.path.basename(dst)}: {exc}')

    for item in sorted(plan['dir_plans'],
                       key=lambda p: p['old_rel'].count(os.sep),
                       reverse=True):
        src = item['old_abs']
        dst = os.path.join(os.path.dirname(src), item['new_bn'])
        if not os.path.isdir(src):
            log['warnings'].append(
                f'Папка не найдена для переименования: {item["old_rel"]}')
            continue
        if os.path.exists(dst):
            log['warnings'].append(
                f'Папка уже существует, пропущено: {item["new_bn"]}')
            continue
        try:
            os.rename(src, dst)
            log['renames'].append({
                'from': item['old_rel'],
                'to': item['final_rel'],
                'folder': True,
            })
        except Exception as exc:
            log['warnings'].append(
                f'Не удалось переименовать папку {item["old_rel"]}: {exc}')

    # Фактические пути после операций (часть переименований могла не удаться).
    for rec in plan['file_recs']:
        candidate = rec['final_abs']
        if os.path.exists(candidate):
            rec['actual_abs'] = candidate
        elif os.path.exists(rec['old_abs']):
            rec['actual_abs'] = rec['old_abs']
        else:
            matches = []
            for root, _, filenames in os.walk(base):
                if rec['final_fn'] in filenames:
                    matches.append(os.path.join(root, rec['final_fn']))
            rec['actual_abs'] = matches[0] if matches else None
        if (rec['actual_abs'] and os.path.normcase(
                rec['actual_abs']) != os.path.normcase(rec['old_abs'])
                and not rec.get('renamed')):
            log['renames'].append({
                'from': rec['old_rel'],
                'to': os.path.relpath(rec['actual_abs'], base),
            })


class RefResolver:
    """Сопоставление старых ссылок с новыми файлами комплекта."""

    def __init__(self, base, rename_map, plan, log):
        self.base = os.path.abspath(base)
        self.base_nc = os.path.normcase(self.base)
        self.rename_map = rename_map
        self.log = log
        self.old_by_path = {}
        self.old_by_basename = {}
        for rec in plan['file_recs']:
            actual = rec.get('actual_abs')
            if not actual:
                continue
            self.old_by_path[os.path.normcase(rec['old_abs'])] = actual
            self.old_by_basename.setdefault(
                os.path.basename(rec['old_abs']).lower(), []).append(actual)
        self.rescan()

    def rescan(self):
        self.by_basename = {}
        self.by_norm = {}
        self.by_des_ext = {}
        for root, dirnames, filenames in os.walk(self.base):
            dirnames.sort()
            for filename in filenames:
                if is_ignored_file(filename):
                    continue
                path = os.path.join(root, filename)
                self.by_basename.setdefault(filename.lower(), []).append(path)
                self.by_norm.setdefault(basename_norm_key(filename),
                                        []).append(path)
                stem, ext = os.path.splitext(filename)
                if '_' in stem:
                    des_part = stem.split('_', 1)[0]
                else:
                    des_part = stem
                self.by_des_ext.setdefault(
                    (des_key(des_part), ext.lower()), []).append(path)

    def _under_base(self, path):
        nc = os.path.normcase(os.path.abspath(path))
        return nc == self.base_nc or nc.startswith(self.base_nc + os.sep)

    def _pick(self, candidates, current_dir):
        if not candidates:
            return None
        if current_dir:
            cur = os.path.normcase(os.path.abspath(current_dir))
            for path in candidates:
                if os.path.normcase(os.path.dirname(path)) == cur:
                    return path
        for path in candidates:
            if os.path.normcase(os.path.dirname(path)) == self.base_nc:
                return path
        return candidates[0]

    def _by_current(self, basename, current_dir):
        candidates = self.by_basename.get(basename.lower())
        path = self._pick(candidates, current_dir)
        if path:
            return path
        candidates = self.by_norm.get(basename_norm_key(basename))
        return self._pick(candidates, current_dir)

    def resolve(self, ref, current_dir=None):
        """Возвращает (status, путь): keep / mapped / stale / chain."""
        if ref is None:
            return 'keep', None
        s = str(ref).strip()
        if not s:
            return 'keep', s
        if '>' in s:
            new = self.rename_map.transform(s)
            return ('mapped' if new != s else 'keep'), new

        exists = os.path.exists(s)
        is_abs = os.path.isabs(s)
        if is_abs and exists and self._under_base(s):
            return 'keep', s
        if is_abs:
            old_key = os.path.normcase(os.path.normpath(s))
            mapped = self.old_by_path.get(old_key)
            if mapped and os.path.exists(mapped):
                return (('mapped' if os.path.normcase(mapped) != old_key
                         else 'keep'), mapped)

        basename = os.path.basename(s)
        bare = ('\\' not in s and '/' not in s and not is_abs)
        candidates = self.old_by_basename.get(basename.lower())
        mapped = self._pick(candidates, current_dir)
        if mapped and os.path.exists(mapped):
            return (('mapped' if os.path.normcase(mapped) != os.path.normcase(s)
                     else 'keep'), mapped)

        current = self._by_current(basename, current_dir)
        if current:
            return (('mapped' if os.path.normcase(current) != os.path.normcase(s)
                     else 'keep'), current)

        transformed = self.rename_map.transform(basename)
        if transformed != basename:
            current = self._by_current(transformed, current_dir)
            if current:
                return 'mapped', current

        stem, ext = os.path.splitext(basename)
        des_part = stem.split('_', 1)[0] if '_' in stem else stem
        for variant in (des_part, self.rename_map.transform(des_part)):
            key = des_key(variant)
            new_des = (self.rename_map.des_map.get(key)
                       or self.rename_map.base_map.get(key))
            if not new_des:
                continue
            candidates = self.by_des_ext.get((des_key(new_des), ext.lower()))
            mapped = self._pick(candidates, current_dir)
            if mapped:
                return 'mapped', mapped

        if exists:
            return 'keep', s
        if bare:
            low = basename.lower()
            if (low in ('spc.lat', 'macrooptica_graphic.lyt', 'graphic.lyt')
                    or os.path.splitext(basename)[1].lower() in SYSTEM_REF_EXTS):
                return 'keep', s
            if not FOLDER_DESIGNATION_RE.search(basename):
                return 'keep', s
            return 'stale', None
        if self._under_base(s) or FOLDER_DESIGNATION_RE.search(basename):
            return 'stale', None
        for old_name, _ in self.rename_map.name_pairs:
            if old_name.lower() in basename.lower():
                return 'stale', None
        if 'program files' in s.lower():
            return 'keep', s
        return 'stale', None


def _get_prop(pdm, obj, prop):
    value = pdm.GetObjectPropertyValue(obj, prop)
    if isinstance(value, (list, tuple)) and len(value) > 1:
        return value[1]
    return value


def _set_prop(pdm, obj, prop, value):
    pdm.SetObjectPropertyValue(obj, prop, value)


def process_drawing_texts(doc, rename_map, record):
    """Заменяет старые обозначения/наименования в ТТ и выносках чертежа."""
    # Технические требования (как в TTEditor: IDrawingDocument.TechnicalDemand.Text).
    try:
        drawing = _cast(doc, 'IDrawingDocument')
        td = drawing.TechnicalDemand
        itext = td.Text
        changed = False
        for i in range(int(itext.Count)):
            try:
                line = itext.TextLine(i)
                s = line.Str
            except Exception:
                continue
            if not isinstance(s, str) or not s:
                continue
            new_s = rename_map.transform(s)
            if new_s == s:
                continue
            try:
                line.Str = new_s
                changed = True
                record.setdefault('changes', []).append({
                    'type': 'tt',
                    'line': i,
                    'old': s,
                    'new': new_s,
                })
            except Exception as exc:
                record.setdefault('errors', []).append(f'ТТ строка {i + 1}: {exc}')
        if changed:
            try:
                td.Update()
            except Exception:
                pass
    except Exception:
        pass

    # Выноски/линии-выноски на видах.
    try:
        doc2d = _cast(doc, 'IKompasDocument2D')
        views = doc2d.ViewsAndLayersManager.Views
        view_count = int(views.Count)
    except Exception:
        return
    for vi in range(view_count):
        try:
            view = views.View(vi)
            vname = str(getattr(view, 'Name', ''))
            sym = _cast(view, 'ISymbols2DContainer')
            leaders = sym.Leaders
            lcount = int(leaders.Count)
        except Exception:
            continue
        for i in range(lcount):
            try:
                leader = leaders.Leader(i)
                try:
                    ldr = _cast(leader, 'ILeader')
                except Exception:
                    ldr = leader
                for attr in ('TextOnShelf', 'TextUnderShelf', 'TextOnBranch', 'TextUnderBranch'):
                    try:
                        tobj = getattr(ldr, attr)
                        s = tobj.Str
                    except Exception:
                        continue
                    if not isinstance(s, str) or not s:
                        continue
                    new_s = rename_map.transform(s)
                    if new_s == s:
                        continue
                    try:
                        tobj.Str = new_s
                        try:
                            tobj.Update()
                        except Exception:
                            pass
                        try:
                            leader.Update()
                        except Exception:
                            pass
                        record.setdefault('changes', []).append({
                            'type': 'leader',
                            'view': vname,
                            'attr': attr,
                            'old': s,
                            'new': new_s,
                        })
                    except Exception as exc:
                        record.setdefault('errors', []).append(f'Выноска ({vname}): {exc}')
            except Exception:
                continue


def process_stamps(doc, rename_map, record, doc_path=None):
    """Заменяет обозначение первичного применения в штампе (ячейка 25)."""
    try:
        sheets = doc.LayoutSheets
        sheet_count = int(sheets.Count)
    except Exception:
        return
    for sheet_index in range(sheet_count):
        try:
            stamp = sheets.Item(sheet_index).Stamp
        except Exception:
            continue
        # Только первичка: остальные поля заполняются из модели.
        changed = False
        for cell in (25,):
            try:
                text_obj = stamp.Text(cell)
                if text_obj is None:
                    continue
                value = text_obj.Str
            except Exception:
                continue
            if not isinstance(value, str) or not value:
                continue
            new_value = rename_map.transform(value)
            if new_value == value:
                continue
            try:
                text_obj.Str = new_value
                changed = True
                record['changes'].append({
                    'type': 'stamp',
                    'sheet': sheet_index,
                    'cell': cell,
                    'old': value,
                    'new': new_value,
                })
            except Exception as exc:
                record['errors'].append(
                    f'Штамп, лист {sheet_index + 1}, ячейка {cell}: {exc}')
        if changed:
            try:
                stamp.Update()
            except Exception:
                pass


def process_views(doc, resolver, current_dir, record):
    """Перепривязывает ассоциативные виды чертежа к новым моделям."""
    try:
        d2 = _cast(doc, 'IKompasDocument2D')
        views = d2.ViewsAndLayersManager.Views
        count = int(views.Count)
    except Exception:
        return
    for index in range(count):
        try:
            view = views.View(index)
        except Exception:
            continue
        try:
            assoc = _cast(view, 'IAssociationView')
            source = assoc.SourceFileName
        except Exception:
            continue
        if not source:
            continue
        status, new_path = resolver.resolve(source, current_dir)
        if status == 'mapped' and new_path and os.path.exists(new_path):
            try:
                assoc.SourceFileName = new_path
                record['changes'].append({
                    'type': 'view',
                    'view': getattr(view, 'Name', ''),
                    'old': os.path.basename(source),
                    'new': os.path.basename(new_path),
                })
                try:
                    assoc.Update()
                except Exception:
                    pass
            except Exception as exc:
                record['errors'].append(
                    f'Вид {getattr(view, "Name", "")}: {exc}')
        elif status == 'stale':
            record['warnings'].append(
                f'Не найден источник вида: {os.path.basename(source)}')


def process_assembly_components(doc, resolver, current_dir, record):
    """Перепривязывает вставленные детали в сборке и обновляет их (API7)."""
    try:
        d3 = _cast(doc, 'IKompasDocument3D')
        top = _cast(d3.TopPart, 'IPart7')
        parts = top.Parts
        count = int(parts.Count)
    except Exception as exc:
        record['warnings'].append(f'Компоненты сборки не прочитаны: {exc}')
        return
    for index in range(count):
        try:
            part7 = parts.Part(index)
        except Exception as exc:
            record['warnings'].append(f'Компонент #{index}: {exc}')
            continue
        try:
            source = part7.FileName
        except Exception:
            source = None
        if not source:
            continue
        status, new_path = resolver.resolve(source, current_dir)
        target = new_path if (status == 'mapped' and new_path
                              and os.path.exists(new_path)) else source
        if status == 'mapped' and new_path and os.path.exists(new_path):
            try:
                part7.FileName = new_path
                record['changes'].append({
                    'type': 'component',
                    'old': os.path.basename(source),
                    'new': os.path.basename(new_path),
                })
            except Exception as exc:
                record['errors'].append(
                    f'Компонент {os.path.basename(source)}: {exc}')
                continue
            # Свойство FileName вступает в силу после IModelObject::Update().
            try:
                model_obj = _cast(part7, 'IModelObject')
                model_obj.Update()
            except Exception:
                try:
                    part7.Update()
                except Exception:
                    pass
        elif status == 'stale':
            record['warnings'].append(
                f'Не найден файл компонента: {os.path.basename(source)}')
        else:
            # Обновляем и неизменённые компоненты, чтобы ссылка применилась.
            try:
                part7.Update()
            except Exception:
                try:
                    model_obj = _cast(part7, 'IModelObject')
                    model_obj.Update()
                except Exception:
                    pass


def process_model_props(pdm, obj, rename_map, record):
    """Обновляет имя и обозначение внутри 3D-модели."""
    try:
        name_value = _get_prop(pdm, obj, 'name')
    except Exception:
        name_value = None

    try:
        marking_value = _get_prop(pdm, obj, 'marking')
    except Exception:
        marking_value = None
    try:
        base_value = _get_prop(pdm, obj, 'marking.base')
    except Exception:
        base_value = None

    # Строка маппинга по обозначению (для фолбэка имени).
    row = None
    for candidate in (marking_value, base_value):
        if isinstance(candidate, str) and candidate.strip():
            row = rename_map.row_by_old_key.get(des_key(candidate))
            if row:
                break

    if isinstance(name_value, str) and name_value:
        new_name = rename_map.transform(name_value)
        # Фолбэк: если по тексту не заменилось, но по обозначению известно новое имя.
        if new_name == name_value and row:
            rn = _text(row.get('new_name', ''))
            if rn and rn != name_value:
                new_name = rn
        if new_name != name_value:
            try:
                _set_prop(pdm, obj, 'name', new_name)
                record['changes'].append({
                    'type': 'name',
                    'old': name_value,
                    'new': new_name,
                })
            except Exception as exc:
                record['errors'].append(f'Имя объекта: {exc}')

    new_full = None
    if isinstance(marking_value, str) and marking_value.strip():
        new_full = rename_map.lookup_designation(marking_value)
    elif isinstance(base_value, str) and base_value.strip():
        new_base = rename_map.base_map.get(des_key(base_value))
        if new_base and new_base != base_value:
            try:
                _set_prop(pdm, obj, 'marking.base', new_base)
                record['changes'].append({
                    'type': 'marking.base',
                    'old': base_value,
                    'new': new_base,
                })
            except Exception as exc:
                record['errors'].append(f'Обозначение (база): {exc}')
        return

    if not new_full:
        return
    parts = parse_designation(new_full)
    new_base = parts['base']
    if base_value != new_base:
        try:
            _set_prop(pdm, obj, 'marking.base', new_base)
            record['changes'].append({
                'type': 'marking.base',
                'old': base_value,
                'new': new_base,
            })
        except Exception as exc:
            record['errors'].append(f'Обозначение (база): {exc}')
    if parts['exec'] or parts['code']:
        whitespace_code = (' ' + parts['code']) if parts['code'] else ''
        raw = (new_base + '$|-$|' + parts['exec'] + '$|$|$|'
               + whitespace_code + '$|' + parts['code'])
        try:
            _set_prop(pdm, obj, 'marking', raw)
            record['changes'].append({
                'type': 'marking',
                'old': marking_value,
                'new': new_full,
            })
        except Exception as exc:
            record['errors'].append(f'Обозначение: {exc}')


def _matching_doc_paths(doc_path):
    """Возвращает ожидаемые чертёж/спецификацию для 3D-модели."""
    folder = os.path.dirname(doc_path)
    stem = os.path.splitext(os.path.basename(doc_path))[0]
    des = stem.split('_', 1)[0] if '_' in stem else stem
    parsed = parse_designation(des)
    candidates = []
    # одноимённый чертёж
    candidates.append(os.path.join(folder, stem + '.cdw'))
    # спецификация: тот же полный код, либо базовое обозначение без кода
    candidates.append(os.path.join(folder, stem + '.spw'))
    base = parsed.get('base', '')
    if base:
        try:
            for fn in os.listdir(folder):
                low = fn.lower()
                if not (low.endswith('.spw') or low.endswith('.cdw')):
                    continue
                other_stem = os.path.splitext(fn)[0]
                other_des = other_stem.split('_', 1)[0] if '_' in other_stem else other_stem
                other = parse_designation(other_des)
                if other.get('base') == base and low.endswith('.spw'):
                    candidates.append(os.path.join(folder, fn))
        except Exception:
            pass
    result = []
    seen = set()
    for path in candidates:
        if not path or not os.path.exists(path):
            continue
        key = os.path.normcase(path)
        if key in seen:
            continue
        seen.add(key)
        result.append(path)
    return result


def process_attached(pdm, obj, resolver, current_dir, record, desired=None):
    """Обновляет/чистит присоединённые документы объекта."""
    try:
        attached = pdm.ObjectAttachedDocuments(obj)
    except Exception:
        attached = []
    old_list = [str(item) for item in (attached or [])]
    new_list = []
    seen = set()
    changed = False
    for path in old_list:
        status, new_path = resolver.resolve(path, current_dir)
        if status in ('mapped', 'keep', 'chain') and new_path:
            key = os.path.normcase(new_path)
            if key in seen:
                changed = True
                continue
            seen.add(key)
            new_list.append(new_path)
            if os.path.normcase(new_path) != os.path.normcase(path):
                changed = True
                record['changes'].append({
                    'type': 'attached',
                    'old': os.path.basename(path),
                    'new': os.path.basename(new_path),
                })
        else:
            changed = True
            record['changes'].append({
                'type': 'attached_drop',
                'old': os.path.basename(path),
            })
    for path in (desired or []):
        key = os.path.normcase(path)
        if key in seen:
            continue
        if not os.path.exists(path):
            continue
        seen.add(key)
        new_list.append(path)
        changed = True
        record['changes'].append({
            'type': 'attached_add',
            'new': os.path.basename(path),
        })
    if not changed:
        return
    try:
        pdm.SetObjectAttachedDocuments(obj, new_list)
    except Exception:
        try:
            pdm.SetObjectAttachedDocuments(obj, tuple(new_list))
        except Exception as exc:
            record['errors'].append(f'Присоединённые документы: {exc}')


def process_spec_attached(doc, resolver, current_dir, record):
    """Обновляет коллекцию присоединённых документов спецификации."""
    try:
        spec = _cast(doc, 'ISpecificationDocument')
        attached = spec.AttachedDocuments
        count = int(attached.Count)
    except Exception:
        return
    items = []
    for index in range(count):
        try:
            item = attached.Item(index)
            name = str(item.Name)
        except Exception:
            continue
        items.append((index, name))

    delete_items = []
    add_items = []
    seen = set()
    for index, name in items:
        status, new_path = resolver.resolve(name, current_dir)
        if status not in ('mapped', 'keep', 'chain') or not new_path:
            delete_items.append(index)
            record['changes'].append({
                'type': 'spec_attached_drop',
                'old': os.path.basename(name),
            })
            continue
        key = os.path.normcase(new_path)
        if key in seen:
            delete_items.append(index)
            continue
        seen.add(key)
        if os.path.normcase(new_path) != os.path.normcase(name):
            delete_items.append(index)
            add_items.append(new_path)
            record['changes'].append({
                'type': 'spec_attached',
                'old': os.path.basename(name),
                'new': os.path.basename(new_path),
            })
    spec_changed = False
    for index in sorted(delete_items, reverse=True):
        try:
            attached.Item(index).Delete()
            spec_changed = True
        except Exception as exc:
            record['errors'].append(f'Открепление документа: {exc}')
    if spec_changed:
        try:
            _cast(spec, 'ISpecificationObject').Update()
        except Exception:
            pass
    added = False
    for path in add_items:
        try:
            attached.Add(path, True)
            added = True
        except Exception as exc:
            record['errors'].append(
                f'Прикрепление {os.path.basename(path)}: {exc}')
    if added:
        try:
            _cast(spec, 'ISpecificationObject').Update()
        except Exception:
            pass


def _rebuild_document(doc, kind):
    """Перестраивает документ через корректный интерфейс."""
    target = doc
    if kind in ('cdw', 'spw'):
        ifaces = ('IKompasDocument2D1',)
    else:
        ifaces = ('IKompasDocument3D',)
    for iface in ifaces:
        try:
            target = _cast(doc, iface)
            break
        except Exception:
            target = doc

    # Для 3D: обновляем корневой объект модели (сборка/деталь) перед перестроением.
    if kind in ('m3d', 'a3d'):
        try:
            doc3d = _cast(doc, 'IKompasDocument3D')
            top = doc3d.TopPart
            try:
                mo = _cast(top, 'IModelObject')
                mo.Update()
            except Exception:
                try:
                    top.Update()
                except Exception:
                    pass
        except Exception:
            pass

    try:
        target.RebuildDocument()
        return True
    except Exception:
        try:
            doc.RebuildDocument()
            return True
        except Exception:
            return False


def process_document(app, path, kind, rename_map, resolver, work, log):
    """Обрабатывает один документ КОМПАС."""
    rel = os.path.relpath(path, resolver.base)
    record = {
        'file': os.path.basename(path),
        'rel': rel,
        'kind': kind,
        'changes': [],
        'errors': [],
        'warnings': [],
        'saved': False,
    }
    backup_file(path, rel, work, log)
    doc = None
    for attempt in range(2):
        try:
            doc = app.Documents.Open(path, False, False)
        except Exception as exc:
            if attempt:
                record['errors'].append(f'Открытие: {exc}')
        if doc is not None:
            break
        time.sleep(0.4)
    if doc is None:
        record['errors'].append('Документ не открылся (Documents.Open = None)')
        log['documents'].append(record)
        return record

    try:
        current_dir = os.path.dirname(path)

        def _replace_externals():
            try:
                d1 = _cast(doc, 'IKompasDocument1')
                external = d1.ExternalFilesNames(False) or []
                external = [str(item) for item in external]
            except Exception as exc:
                record['errors'].append(f'Внешние ссылки: {exc}')
                return
            for item in external:
                status, new_path = resolver.resolve(item, current_dir)
                if status == 'mapped' and new_path and os.path.exists(new_path):
                    if os.path.normcase(new_path) == os.path.normcase(item):
                        continue
                    try:
                        result = d1.ReplaceExternalFilesNames(False, item,
                                                              new_path)
                        record['changes'].append({
                            'type': 'external',
                            'old': os.path.basename(item),
                            'new': os.path.basename(new_path),
                            'result': str(result),
                        })
                    except Exception as exc:
                        record['errors'].append(
                            f'Внешняя ссылка {os.path.basename(item)}: {exc}')
                elif status == 'stale':
                    record['warnings'].append(
                        f'Внешняя ссылка не найдена: {os.path.basename(item)}')

        def _update_pdm(kind_for_props):
            try:
                pdm = _cast(doc, 'IProductDataManager')
                objects = pdm.ProductObjects(-1) or []
            except Exception as exc:
                record['errors'].append(f'ProductData: {exc}')
                return
            desired = (_matching_doc_paths(path)
                       if kind_for_props in ('m3d', 'a3d') else [])
            for obj in objects:
                process_attached(pdm, obj, resolver, current_dir, record,
                                 desired=desired)
                if kind_for_props in ('m3d', 'a3d'):
                    process_model_props(pdm, obj, rename_map, record)

        if kind in ('m3d', 'a3d'):
            # 3D модель: обозначение/наименование внутри + подключение чертежа/СП,
            # затем обновление ссылок на компоненты и перестроение, затем сохранение.
            _update_pdm(kind)
            _replace_externals()
            if kind == 'a3d':
                process_assembly_components(doc, resolver, current_dir, record)
            if record['changes']:
                _rebuild_document(doc, kind)
        elif kind == 'spw':
            # Спецификация: обновить ссылку на сборку/модель, перестроить, сохранить.
            _replace_externals()
            process_spec_attached(doc, resolver, current_dir, record)
            if record['changes']:
                _rebuild_document(doc, kind)
        else:
            # Чертёж: указать новый путь к модели, перестроить, прописать первичку.
            _replace_externals()
            if kind == 'cdw':
                process_views(doc, resolver, current_dir, record)
            if record['changes']:
                _rebuild_document(doc, kind)
            if kind == 'cdw':
                process_drawing_texts(doc, rename_map, record)
            process_stamps(doc, rename_map, record, doc_path=path)

        if record['changes']:
            try:
                doc.Save()
                record['saved'] = True
            except Exception as exc:
                record['errors'].append(f'Сохранение: {exc}')
    except Exception as exc:
        record['errors'].append(str(exc))
    finally:
        try:
            doc.Close(False)
        except Exception:
            pass
    log['documents'].append(record)
    return record


def close_open_documents_in_folder(app, folder, log):
    """Закрывает открытые документы выбранной папки перед переименованием."""
    try:
        docs = app.Documents
        count = int(docs.Count)
    except Exception:
        return
    folder_nc = os.path.normcase(os.path.abspath(folder))
    for index in range(count - 1, -1, -1):
        try:
            doc = docs.Item(index)
            path = None
            for attr in ('PathName', 'FullName', 'Name'):
                try:
                    value = getattr(doc, attr)
                except Exception:
                    continue
                if value:
                    path = str(value)
                    break
            if not path:
                continue
            path_nc = os.path.normcase(os.path.abspath(path))
            if path_nc != folder_nc and not path_nc.startswith(folder_nc + os.sep):
                continue
            try:
                doc.Save()
            except Exception:
                pass
            try:
                doc.Close(False)
                log['warnings'].append(
                    f'Закрыт открытый документ: {os.path.basename(path)}')
            except Exception:
                pass
        except Exception:
            continue


def ordered_documents(base):
    """Порядок обработки: детали, их чертежи, сборки, спецификации, СБ/ГЧ/УЧ."""
    _, files = scan_kit(base)
    docs = []
    for rel in files:
        ext = os.path.splitext(rel)[1].lower()
        if ext not in KIT_DOC_EXTS:
            continue
        path = os.path.join(base, rel)
        stem = os.path.splitext(os.path.basename(rel))[0]
        des_part = stem.split('_', 1)[0] if '_' in stem else stem
        parsed = parse_designation(des_part)
        code = parsed['code']
        if ext == '.m3d':
            step = 1
            code = ''
        elif ext == '.cdw' and not code:
            step = 2
        elif ext == '.a3d':
            step = 3
            code = ''
        elif ext == '.spw':
            step = 4
            code = ''
        else:
            step = 5
        priority = {'СБ': 0, 'ГЧ': 1, 'УЧ': 2, 'Л3': 3, 'Л8': 4}.get(code, 9)
        docs.append((step, priority, natural_key(rel), path, ext[1:]))
    docs.sort(key=lambda item: (item[0], item[1], item[2]))
    return [(path, kind) for _, _, _, path, kind in docs]


def _show_message(_title, message, error=False):
    try:
        from PyQt6.QtWidgets import QMessageBox
        from PyQt6.QtCore import Qt
        _ensure_qapp()
        msg = QMessageBox()
        msg.setWindowTitle(f"{title} {ver}")
        msg.setText(message)
        msg.setIcon(QMessageBox.Icon.Critical if error else QMessageBox.Icon.Information)
        msg.setWindowFlags(msg.windowFlags() | Qt.WindowType.WindowStaysOnTopHint)
        msg.exec()
    except Exception:
        pass


def _ask_rename(list_name='', multiple_count=0):
    try:
        from PyQt6.QtWidgets import QMessageBox
        from PyQt6.QtCore import Qt
        _ensure_qapp()
        msg = QMessageBox()
        msg.setWindowTitle(f"{title} {ver}")
        text = 'Найден список обозначений'
        if list_name:
            text += f':\n{list_name}'
        text += '\n\nПереименовать комплект КД?'
        if multiple_count and multiple_count > 1:
            text += f'\n\nВнимание: в папке найдено несколько списков ({multiple_count}).'
        msg.setText(text)
        msg.setIcon(QMessageBox.Icon.Question)
        yes_btn = msg.addButton('Да', QMessageBox.ButtonRole.YesRole)
        msg.addButton('Нет', QMessageBox.ButtonRole.NoRole)
        msg.setDefaultButton(yes_btn)
        msg.setWindowFlags(msg.windowFlags() | Qt.WindowType.WindowStaysOnTopHint)
        msg.exec()
        return msg.clickedButton() == yes_btn
    except Exception:
        return False


class _RenameProgress:
    """Окно прогресса для обработки документов (PyQt6)."""

    def __init__(self, total, title_text=None):
        from PyQt6.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QLabel,
                                     QProgressBar, QPushButton, QApplication)
        from PyQt6.QtCore import Qt
        from PyQt6.QtGui import QIcon
        _ensure_qapp()
        self.total = max(int(total), 1)
        self.cancelled = False
        self.dialog = QDialog()
        self.dialog.setWindowTitle(f"{title} {ver}")
        self.dialog.setMinimumWidth(520)
        self.dialog.setWindowFlags(self.dialog.windowFlags() | Qt.WindowType.WindowStaysOnTopHint)
        icon_path = resource_path('icon.ico')
        if not os.path.exists(icon_path):
            icon_path = resource_path('cat.ico')
        if os.path.exists(icon_path):
            self.dialog.setWindowIcon(QIcon(icon_path))

        layout = QVBoxLayout(self.dialog)
        self.label = QLabel('Подготовка...')
        self.label.setWordWrap(True)
        layout.addWidget(self.label)

        self.bar = QProgressBar()
        self.bar.setRange(0, self.total)
        self.bar.setValue(0)
        self.bar.setFormat('%p%')
        self.bar.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.bar)

        bottom = QHBoxLayout()
        self.count_label = QLabel(f'0 / {self.total}')
        self.count_label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        bottom.addWidget(self.count_label)
        bottom.addStretch()
        self.cancel_btn = QPushButton('Отмена')
        self.cancel_btn.clicked.connect(self._on_cancel)
        bottom.addWidget(self.cancel_btn)
        layout.addLayout(bottom)

        self.dialog.show()
        QApplication.processEvents()

    def _on_cancel(self):
        self.cancelled = True
        try:
            self.cancel_btn.setEnabled(False)
            self.label.setText('Отмена...')
        except Exception:
            pass

    def update(self, index, total=None, name=''):
        try:
            from PyQt6.QtWidgets import QApplication
            if total is not None:
                self.total = max(int(total), 1)
                self.bar.setRange(0, self.total)
            done = max(int(index) - 1, 0)
            self.bar.setValue(done)
            short = str(name)
            if len(short) > 90:
                short = '...' + short[-87:]
            if not self.cancelled:
                self.label.setText(f'Обработка: {short}' if short else 'Обработка...')
            self.count_label.setText(f'{done} / {self.total}')
            QApplication.processEvents()
        except Exception:
            pass

    def finish(self):
        try:
            from PyQt6.QtWidgets import QApplication
            self.bar.setValue(self.total)
            self.count_label.setText(f'{self.total} / {self.total}')
            self.label.setText('Готово')
            self.cancel_btn.setEnabled(False)
            QApplication.processEvents()
        except Exception:
            pass

    def close(self):
        try:
            self.dialog.close()
        except Exception:
            pass



@lru_cache(maxsize=8192)
def _base_presence_key(value):
    p = parse_designation(value)
    base = p.get('base') or value
    return des_key(base)


def _collect_actual_and_links(folder):
    """За один обход собирает наличие 3D/чертежа/СП и ссылки по обозначениям."""
    actual = {}
    links = {}
    for root, dirs, files in os.walk(folder):
        for fn in files:
            if is_ignored_file(fn):
                continue
            ext = os.path.splitext(fn)[1].lower()
            if ext not in ('.m3d', '.a3d', '.cdw', '.spw'):
                continue
            stem = os.path.splitext(fn)[0]
            if '_' not in stem:
                continue
            des = stem.split('_', 1)[0]
            full = os.path.join(root, fn)

            base_key = _base_presence_key(des)
            if base_key:
                rec = actual.setdefault(base_key, {
                    'has_model': False, 'has_drawing': False, 'has_spec': False,
                    'has_a3d': False, 'model_path': ''
                })
                if ext in ('.m3d', '.a3d'):
                    rec['has_model'] = True
                    if ext == '.a3d':
                        rec['has_a3d'] = True
                    if not rec['model_path'] or ext == '.m3d':
                        rec['model_path'] = full
                elif ext == '.cdw':
                    rec['has_drawing'] = True
                elif ext == '.spw':
                    rec['has_spec'] = True
                    rec['has_a3d'] = True

            key = des_key(des)
            if key:
                rec = links.setdefault(key, {'path': '', 'kind': ''})
                kind = rec.get('kind')
                if ext == '.cdw':
                    rec['path'] = full
                    rec['kind'] = 'drawing'
                elif ext == '.spw' and kind != 'drawing':
                    rec['path'] = full
                    rec['kind'] = 'spec'
                elif ext in ('.m3d', '.a3d') and kind not in ('drawing', 'spec'):
                    rec['path'] = full
                    rec['kind'] = 'model'
    return actual, links


def _update_list_after_rename(list_path, rows, folder, rename_map):
    """Обновляет Excel после переименования: убирает старые ссылки, добавляет новые."""
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import Font
    except Exception:
        return ''
    if not os.path.exists(list_path):
        return ''
    try:
        wb = load_workbook(list_path)
    except Exception:
        return ''
    ws = wb.active
    actual, actual_links = _collect_actual_and_links(folder)

    # Колонка для новой ссылки.
    new_link_col = 6
    header_cell = ws.cell(row=1, column=new_link_col)
    if not _text(header_cell.value):
        header_cell.value = 'Ссылка (новая 3D)'
        header_cell.font = Font(bold=True)
        header_cell.alignment = Alignment(horizontal='center')
        try:
            ws.column_dimensions['F'].width = 42.0
        except Exception:
            pass

    # Индекс строк по старому обозначению.
    row_by_old = {}
    for row_idx, values in enumerate(
            ws.iter_rows(min_row=2, min_col=2, max_col=2,
                         values_only=True), start=2):
        old_des = _text(values[0] if values else '')
        if not old_des:
            continue
        row_by_old.setdefault(des_key(old_des), row_idx)

    for row in rows:
        old_des = _text(row.get('old_des') or row.get('old') or '')
        new_des = _text(row.get('new_des') or row.get('new') or '') or make_new_designation(old_des)
        row_idx = row_by_old.get(des_key(old_des))
        if not row_idx:
            continue

        # Удаляем старую ссылку с колонки "Обозначение (старое)".
        old_cell = ws.cell(row=row_idx, column=2)
        try:
            old_cell.hyperlink = None
        except Exception:
            pass
        # Сбрасываем старую ссылку в колонке нового обозначения (если была).
        new_des_cell = ws.cell(row=row_idx, column=4)
        try:
            new_des_cell.hyperlink = None
        except Exception:
            pass

        rec = actual.get(_base_presence_key(new_des), {})
        has_model = bool(rec.get('has_model'))
        has_drawing = bool(rec.get('has_drawing'))
        has_spec = bool(rec.get('has_spec'))
        has_a3d = bool(rec.get('has_a3d'))
        link_rec = actual_links.get(des_key(new_des), {})
        model_path = link_rec.get('path') or rec.get('model_path') or ''
        row_name = _text(row.get('new_name') or row.get('old_name') or '')
        fill = _status_fill(has_model, has_drawing, has_spec, has_a3d, row_name)

        # Цвет по фактическому наличию после переименования.
        for col in (2, 3, 4, 5):
            cell = ws.cell(row=row_idx, column=col)
            if fill:
                cell.fill = fill

        # Новая ссылка — в колонке "Обозначение (новое)" (на папку с файлом).
        _apply_file_hyperlink(new_des_cell, os.path.dirname(model_path) if model_path else '')

        # Колонка F (если была создана ранее) оставляем без ссылки.
        new_cell = ws.cell(row=row_idx, column=new_link_col)
        if _text(new_cell.value):
            try:
                new_cell.hyperlink = None
            except Exception:
                pass

    try:
        wb.save(list_path)
        wb.close()
        return list_path
    except Exception:
        return ''


def _find_missing_in_list(folder, rename_map):
    """Файлы с обозначением, которого нет в Excel-списке."""
    missing = []
    for root, _, files in os.walk(folder):
        for fn in files:
            if is_ignored_file(fn):
                continue
            ext = os.path.splitext(fn)[1].lower()
            if ext not in {'.m3d', '.a3d', '.cdw', '.spw', '.pdf'}:
                continue
            stem = os.path.splitext(fn)[0]
            if '_' not in stem:
                continue
            des = re.sub(r'\s+', ' ', stem.split('_', 1)[0]).strip()
            if not DESIGNATION_RE.match(des):
                continue
            key = des_key(des)
            if key not in rename_map.row_by_old_key:
                missing.append(os.path.join(root, fn))
    # Уникальные пути, стабильный порядок.
    seen = set()
    out = []
    for pth in sorted(missing, key=lambda x: x.lower()):
        nc = os.path.normcase(pth)
        if nc in seen:
            continue
        seen.add(nc)
        out.append(pth)
    return out


def _write_missing_report(folder, missing):
    if not missing:
        return ''
    stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    report_path = os.path.join(folder, f'KRenaming_не_в_списке_{stamp}.txt')
    lines = [
        f'{title} {ver}',
        f'Папка: {folder}',
        f'Дата: {datetime.datetime.now().isoformat(timespec="seconds")}',
        '',
        f'Файлы, обозначений которых нет в Excel ({len(missing)}):',
    ]
    for path in missing:
        lines.append(path)
    try:
        with open(report_path, 'w', encoding='utf-8') as fh:
            fh.write('\n'.join(lines) + '\n')
        return report_path
    except Exception:
        return ''


def _write_issues_report(folder, log):
    """Сохраняет единый txt-отчёт в папке обработки."""
    warnings = list(log.get('warnings', []))
    missing = list(log.get('missing_in_list') or [])
    error_docs = []
    for doc in log.get('documents', []):
        errs = doc.get('errors', []) or []
        if not errs:
            continue
        rel = doc.get('rel') or doc.get('file') or ''
        full = os.path.join(folder, rel) if rel and not os.path.isabs(rel) else rel
        error_docs.append((full, list(errs)))
    if not warnings and not error_docs and not missing:
        return ''
    name = f'{title}_отчёт_{datetime.datetime.now().strftime("%Y%m%d_%H%M%S")}.txt'
    path = os.path.join(folder, name)
    lines = [
        f'{title} {ver}',
        f'Папка: {folder}',
        f'Дата: {datetime.datetime.now().isoformat(timespec="seconds")}',
        '',
    ]
    if warnings:
        lines.append('ПРЕДУПРЕЖДЕНИЯ:')
        for item in warnings:
            lines.append(f'- {item}')
        lines.append('')
    if missing:
        lines.append(f'ФАЙЛЫ, ОБОЗНАЧЕНИЙ КОТОРЫХ НЕТ В EXCEL ({len(missing)}):')
        for pth in missing:
            lines.append(pth)
        lines.append('')
    if error_docs:
        # Группируем файлы по одинаковому набору ошибок.
        groups = {}
        order = []
        for full, errs in error_docs:
            key = tuple(errs)
            if key not in groups:
                groups[key] = []
                order.append(key)
            groups[key].append(full)
        lines.append('ФАЙЛЫ С ОШИБКАМИ:')
        for key in order:
            errs = list(key)
            paths = groups[key]
            if len(paths) > 1 and len(errs) == 1:
                lines.append(f'- {errs[0]}')
                for pth in paths:
                    lines.append(f'  - {pth}')
            elif len(paths) > 1:
                lines.append('- Ошибки:')
                for err in errs:
                    lines.append(f'  - {err}')
                lines.append('  Файлы:')
                for pth in paths:
                    lines.append(f'  - {pth}')
            else:
                for pth in paths:
                    lines.append(f'- {pth}')
                    for err in errs:
                        lines.append(f'  - {err}')
        lines.append('')
    try:
        with open(path, 'w', encoding='utf-8') as fh:
            fh.write('\n'.join(lines))
        return path
    except Exception:
        return '' 


def run_rename(folder, list_path, gui_mode=False, new_kompas=False):
    """Переименование комплекта КД по заполненному списку обозначений."""
    folder = os.path.abspath(folder)
    list_path = os.path.abspath(list_path)
    work = make_work_dir(folder)
    log = {
        'started': datetime.datetime.now().isoformat(timespec='seconds'),
        'folder': folder,
        'list_file': list_path,
        'work_dir': work,
        'new_kompas': bool(new_kompas),
        'warnings': [],
        'renames': [],
        'documents': [],
        'summary': {},
    }
    log_path = ''
    rows = []
    rename_map = None

    def save_log():
        return
    try:
        rows, warnings = read_designation_list(list_path)
        log['warnings'].extend(warnings)
        xxx_warnings = [w for w in warnings if 'XXX' in w.upper() or 'не заполнено новое обозначение' in w.lower()]
        # Не выводим в отчёт предупреждения о том, что новое обозначение содержит XXX.
        log['warnings'] = [w for w in log['warnings']
                           if not ('новое обозначение содержит' in w.lower() and 'xxx' in w.lower())]
        proceed_with_xxx = False
        if xxx_warnings:
            lines = [f'- {w}' for w in xxx_warnings[:8]]
            if len(xxx_warnings) > 8:
                lines.append(f'... и ещё {len(xxx_warnings) - 8}')
            msg = ('Обнаружены строки с незаполненным новым обозначением (XXX):\n\n'
                   + '\n'.join(lines)
                   + '\n\nПродолжить обработку (включая эти строки)?')
            if gui_mode:
                try:
                    _ensure_qapp()
                    from PyQt6.QtWidgets import QMessageBox
                    box = QMessageBox(None)
                    box.setWindowTitle(f'{title} {ver}')
                    box.setIcon(QMessageBox.Icon.Warning)
                    box.setText(msg)
                    yes_btn = box.addButton('Да', QMessageBox.ButtonRole.YesRole)
                    no_btn = box.addButton('Нет', QMessageBox.ButtonRole.NoRole)
                    box.setDefaultButton(no_btn)
                    box.exec()
                    proceed_with_xxx = (box.clickedButton() == yes_btn)
                except Exception:
                    proceed_with_xxx = False
            else:
                _safe_print(msg)
                try:
                    ans = input('Продолжить? [y/N]: ').strip().lower()
                except Exception:
                    ans = 'n'
                proceed_with_xxx = ans in ('y', 'yes', 'д', 'да')
            if not proceed_with_xxx:
                log['summary'] = {'error': 'cancelled_xxx'}
                save_log()
                return 3
        # Авто-нумерация дублей XXX (XX1, XX2...) + обновление Excel.
        rows, xxx_renamed = _auto_number_xxx_duplicates(rows, list_path=list_path, placeholder='XXX')
        for row_no, old_nd, new_nd in xxx_renamed:
            log['warnings'].append(f'Строка {row_no}: {old_nd} -> {new_nd} (авто-нумерация дубля XXX)')

        if not rows:
            if xxx_warnings and proceed_with_xxx:
                message = 'Нет строк для обработки (все новые обозначения содержат XXX).'
            else:
                message = ('В списке обозначений нет заполненных строк.')
            if gui_mode:
                _show_message(f'{title} {ver}', message,
                              error=True)
            else:
                _safe_print(message, error=True)
            log['summary'] = {'error': 'no rows'}
            save_log()
            return 3

        rename_map = RenameMap(rows)
        missing_in_list = _find_missing_in_list(folder, rename_map)
        if missing_in_list:
            log['missing_in_list'] = missing_in_list
            log['warnings'].append(
                f'Файлы с обозначениями, которых нет в Excel: {len(missing_in_list)}')
        backup_file(list_path, os.path.basename(list_path), work, log)

        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        app = None
        started_here = False
        try:
            if new_kompas:
                app = win32com.client.DispatchEx('KOMPAS.Application.7')
                started_here = True
                try:
                    app.Visible = True
                except Exception:
                    pass
            else:
                try:
                    app = win32com.client.GetActiveObject('KOMPAS.Application.7')
                    started_here = False
                except Exception:
                    app = win32com.client.Dispatch('KOMPAS.Application.7')
                    started_here = True
        except Exception:
            try:
                app = win32com.client.GetActiveObject('KOMPAS.Application.7')
                started_here = False
            except Exception:
                app = win32com.client.Dispatch('KOMPAS.Application.7')
                started_here = True
        try:
            app.HideMessage = 1
        except Exception:
            pass
        try:
            close_open_documents_in_folder(app, folder, log)
            plan = plan_kit(folder, rename_map)
            for conflict in plan.get('conflict_dirs', []):
                log['warnings'].append(
                    f'папка не переименована (уже есть папка с целевым именем): {conflict}')
            apply_kit_renames(folder, plan, work, log)
            resolver = RefResolver(folder, rename_map, plan, log)

            docs = ordered_documents(folder)
            progress = None
            if gui_mode:
                try:
                    progress = _RenameProgress(len(docs))
                except Exception:
                    progress = None
            try:
                for idx, (path, kind) in enumerate(docs, start=1):
                    if progress:
                        progress.update(idx, len(docs), os.path.basename(path))
                        if progress.cancelled:
                            log.setdefault('warnings', []).append('Остановлено пользователем.')
                            break
                    process_document(app, path, kind, rename_map, resolver,
                                     work, log)
                if progress:
                    progress.finish()
            finally:
                if progress:
                    progress.close()
        finally:
            try:
                app.HideMessage = 0
            except Exception:
                pass
            if started_here and app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

        changed_docs = sum(1 for doc in log['documents'] if doc.get('changes'))
        errors = sum(len(doc.get('errors', [])) for doc in log['documents'])
        log['summary'] = {
            'rows': len(rows),
            'files_renamed': sum(1 for item in log['renames']
                                 if not item.get('folder')),
            'folders_renamed': sum(1 for item in log['renames']
                                   if item.get('folder')),
            'documents_changed': changed_docs,
            'documents_total': len(log['documents']),
            'errors': errors,
            'warnings': len(log['warnings']),
        }
        save_log()
        try:
            _update_list_after_rename(list_path, rows, folder, rename_map)
        except Exception as exc:
            log.setdefault('warnings', []).append(f'Не удалось обновить Excel-список: {exc}')
        report_path = _write_issues_report(folder, log)

        summary = [
            f'Папка: {shorten_path(folder, 45)}',
            f'Список: {os.path.basename(list_path)}',
            f'Строк в списке: {len(rows)}',
            f'Файлов переименовано: {log["summary"]["files_renamed"]}',
            f'Папок переименовано: {log["summary"]["folders_renamed"]}',
            f'Документов изменено: {changed_docs} из '
            f'{len(log["documents"])}',
            f'Ошибок: {errors}, предупреждений: {len(log["warnings"])}',
        ]
        if log['warnings']:
            summary.append('')
            summary.append('Предупреждения:')
            summary.extend('— ' + item for item in log['warnings'][:10])
            if len(log['warnings']) > 10:
                summary.append(f'… ещё {len(log["warnings"]) - 10}')
        if report_path:
            summary.append('')
            summary.append(f'Отчёт: {os.path.basename(report_path)}')
        message = '\n'.join(summary)
        if gui_mode:
            _show_message(f'{title} {ver}', message,
                          error=bool(errors))
        else:
            _safe_print(message)
        if report_path and (errors or (log.get('missing_in_list') or [])):
            try:
                os.startfile(report_path)
            except Exception:
                pass
        return 0 if not errors else 1
    except Exception as exc:
        log['warnings'].append('Критическая ошибка: ' + str(exc))
        log['traceback'] = traceback.format_exc()
        save_log()
        try:
            if rename_map is not None:
                _update_list_after_rename(list_path, rows, folder, rename_map)
        except Exception as exc:
            log.setdefault('warnings', []).append(f'Не удалось обновить Excel-список: {exc}')
        missing_report = _write_missing_report(folder, log.get('missing_in_list') or [])
        report_path = _write_issues_report(folder, log)
        message = f'Error: {exc}'
        if report_path:
            message += f'\nОтчёт: {os.path.basename(report_path)}'
        if gui_mode:
            _show_message(f'{title} {ver}', message, error=True)
        else:
            _safe_print(message, error=True)
        if report_path:
            try:
                os.startfile(report_path)
            except Exception:
                pass
        return 1



def _safe_print(message, error=False):
    stream = sys.stderr if error else sys.stdout
    if stream is None:
        return
    try:
        print(message, file=stream)
    except Exception:
        pass


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
    ap = argparse.ArgumentParser(
        description='Создать Excel-список обозначений по именам файлов папки')
    ap.add_argument('folder', nargs='?', default=None,
                    help='папка для сканирования; без аргумента откроется '
                         'окно выбора папки')
    ap.add_argument('-o', '--out', default=None,
                    help='имя выходного .xlsx (по умолчанию '
                         '«Список обозначений <обозначение сборки>.xlsx» '
                         'в сканируемой папке)')
    ap.add_argument('--overwrite', action='store_true',
                    help='перезаписать существующий выходной файл')
    ap.add_argument('--no-recursive', action='store_true',
                    help='не заходить в подпапки')
    ap.add_argument('--ext', default=None,
                    help='список расширений через запятую (по умолчанию '
                         '.m3d,.a3d,.cdw,.spw,.pdf)')
    ap.add_argument('--placeholder', default='XXX',
                    help='заполнитель нового номера (по умолчанию XXX)')
    ap.add_argument('--rename', action='store_true',
                    help='переименовать комплект КД по заполненному списку '
                         'обозначений (без диалогового вопроса)')
    ap.add_argument('--list', dest='list_file', default=None,
                    help='путь к списку обозначений для --rename (по '
                         'умолчанию ищется в корне папки)')
    ap.add_argument('--new-kompas', action='store_true',
                    help='запустить отдельный экземпляр КОМПАС для '
                         'переименования (новое окно)')
    args = ap.parse_args(argv)

    gui_mode = args.folder is None
    folder = args.folder
    if gui_mode:
        app = _ensure_qapp()
        cleanup_old_backup()
        cleanup_new_exe()
        global _update_thread
        if start_update_check is not None:
            try:
                _update_thread = start_update_check(
                    title, ver, None,
                    log_callback=lambda msg: print(msg),
                    on_restart=restart_program,
                )
            except Exception:
                pass
        script_dir = os.path.dirname(os.path.abspath(__file__))
        folder = pick_folder(script_dir)
        if not folder:
            _safe_print('Отменено.')
            return 0
    folder = os.path.abspath(folder)
    if not os.path.isdir(folder):
        message = f'ОШИБКА: папка не найдена: {folder}'
        if gui_mode:
            _show_message(f'{title} {ver}', message, error=True)
        else:
            _safe_print(message, error=True)
        return 1

    if args.rename:
        if args.list_file:
            list_path = args.list_file
        else:
            candidates = find_existing_lists(folder)
            list_path = confirm_list_choice(folder, candidates, gui_mode=gui_mode)
            if candidates and not list_path:
                message = 'Обработка отменена пользователем.'
                if gui_mode:
                    _show_message(f'{title} {ver}', message, error=True)
                else:
                    _safe_print(message, error=True)
                return 2
        if not list_path:
            message = ('В корне выбранной папки не найден файл '
                       '«Список обозначений*.xlsx».')
            if gui_mode:
                _show_message(f'{title} {ver}', message,
                              error=True)
            else:
                _safe_print('ОШИБКА: ' + message, error=True)
            return 2
        return run_rename(folder, list_path, gui_mode=gui_mode,
                          new_kompas=args.new_kompas)

    existing_lists = find_existing_lists(folder)
    existing_list = existing_lists[0] if existing_lists else None
    if existing_list and gui_mode:
        if _ask_rename(os.path.basename(existing_list), len(existing_lists)):
            return run_rename(folder, existing_list, gui_mode=gui_mode,
                              new_kompas=args.new_kompas)
        # если списков было несколько и пользователь отказался — просто продолжаем создание нового списка

    if args.out:
        out = os.path.abspath(args.out)
        if os.path.exists(out) and not args.overwrite:
            message = (f'ОШИБКА: файл уже существует: {out}\n'
                       f'Укажите другое имя (-o) или добавьте --overwrite.')
            if gui_mode:
                _show_message(f'{title} {ver}', message, error=True)
            else:
                _safe_print(message, error=True)
            return 2
    else:
        out = default_output_path(folder)
        if os.path.exists(out) and not args.overwrite:
            out = unique_path(out)

    exts = ([e.strip() for e in args.ext.split(',') if e.strip()]
            if args.ext else None)
    rows = collect(folder, recursive=not args.no_recursive, exts=exts)
    write_workbook(rows, out, placeholder=args.placeholder)
    message = (f'Папка: {folder}\n'
               f'Найдено обозначений: {len(rows)}\n'
               f'Сохранено: {out}')
    if gui_mode:
        _show_message(f'{title} {ver}', message)
    else:
        _safe_print(message)
    return 0


if __name__ == '__main__':
    code = main()
    try:
        from PyQt6.QtWidgets import QApplication
        app = QApplication.instance()
        if app is not None:
            app.processEvents()
    except Exception:
        pass
    if pending_update and new_executable:
        launch_new_version(new_executable)
    sys.exit(code)
