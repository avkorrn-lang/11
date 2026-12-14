# -*- coding: utf-8 -*-
"""Консольный прогон без интерфейса.

Пример:
    python cli.py --current "D:/Ф7/текущие" --yearly "D:/Ф7/годовые" \
                  --month 11 --year 2026 --edition Ф7-2026 --all

Папки с «сырыми» файлами (кривые имена, .xls) конвертируются в
канонические имена, как в GUI. Файлы, которые не удалось распознать
без диалога, перечисляются в журнале и пропускаются.
"""

import argparse
import os
import shutil
import sys
import tempfile

from core.paths import app_dir
BASE_DIR = app_dir(__file__)
sys.path.insert(0, BASE_DIR)

from core.profile import load_profile, list_editions, ProfileError
from core import pipeline
import converter
from structure_validator import validate_folder


def convert_cli(folder, temp_dir, label):
    out = os.path.join(temp_dir, 'current' if label == 'текущих' else 'yearly')
    try:
        converted = converter.convert_folder(
            folder, output_folder=out, log_callback=print,
            parent_window=None, strict=True)
    except RuntimeError as e:
        print('КОНВЕРТАЦИЯ %s ПРЕРВАНА:\n%s' % (label.upper(), e))
        return None
    struct_cfg = os.path.join(BASE_DIR, 'config', 'expected_structure.json')
    if os.path.exists(struct_cfg):
        errors = validate_folder(converted, struct_cfg, log_callback=print,
                                 log_file=os.path.join(
                                     temp_dir, 'структура_%s.txt' % label))
        if errors:
            print('ВНИМАНИЕ: структурных ошибок в %s файлах: %d '
                  '(продолжаем; подробности в логе)'
                  % (label, sum(len(v) for v in errors.values())))
    return converted


def main():
    ap = argparse.ArgumentParser(description='Генератор отчётов Ф7 '
                                             '(движок редакций)')
    ap.add_argument('--current', default=None,
                    help='папка с текущими файлами Ф7')
    ap.add_argument('--yearly', default=None,
                    help='папка с годовыми файлами Ф7')
    ap.add_argument('--month', type=int, default=11)
    ap.add_argument('--year', type=int, default=2026)
    ap.add_argument('--edition', default='Ф7-2026',
                    help='имя редакции (файл profiles/<имя>.json)')
    ap.add_argument('--out', default=None, help='папка вывода')
    ap.add_argument('--reports', default=None,
                    help='ключи отчётов через запятую (по умолчанию все)')
    ap.add_argument('--all', action='store_true', help='все отчёты')
    ap.add_argument('--no-convert', action='store_true',
                    help='исходники уже с каноническими именами .xlsx')
    ap.add_argument('--verify-only', action='store_true',
                    help='не генерировать, только проверить готовые отчёты')
    ap.add_argument('--list', action='store_true',
                    help='показать доступные редакции и отчёты')
    args = ap.parse_args()

    profiles_dir = os.path.join(BASE_DIR, 'profiles')
    if args.list:
        for name, desc, base in list_editions(profiles_dir):
            print('  %-24s (база: %s)' % (name, base))
        return 0
    if not args.current:
        ap.error('--current обязателен (или используйте --list)')
    try:
        profile = load_profile(profiles_dir, args.edition)
    except ProfileError as e:
        print('ПРОФИЛЬ ПОВРЕЖДЁН:\n%s' % e)
        return 2

    keys = args.reports.split(',') if args.reports else list(profile['отчёты'])
    for k in keys:
        if k not in profile['отчёты']:
            print('Неизвестный отчёт: %s' % k)
            return 2
    missing = [k for k in keys
               if profile['отчёты'][k].get('нужны_годовые')
               and not (args.yearly and os.path.isdir(args.yearly))]
    if missing:
        print('Этим отчётам нужна папка годовых файлов (--yearly): %s'
              % ', '.join(missing))
        return 2

    out_dir = args.out or os.path.join(BASE_DIR, 'Отчёты',
                                       '%02d_%d' % (args.month, args.year))

    temp_dir = None
    current, yearly = args.current, args.yearly
    if not args.no_convert:
        temp_dir = tempfile.mkdtemp(prefix='__f7gen2_')
        ok = True
        current = convert_cli(args.current, temp_dir, 'текущих')
        if current is None:
            ok = False
        if ok and args.yearly and any(
                profile['отчёты'][k].get('нужны_годовые') for k in keys):
            yearly = convert_cli(args.yearly, temp_dir, 'годовых')
            if yearly is None:
                ok = False
        if not ok:
            shutil.rmtree(temp_dir, ignore_errors=True)
            return 3

    try:
        if args.verify_only:
            result = pipeline.verify_existing(
                profile, keys, BASE_DIR, current, yearly,
                args.month, args.year, out_dir, log=print)
        else:
            result = pipeline.run_pipeline(
                profile, keys, BASE_DIR, current, yearly,
                args.month, args.year, out_dir, strict=True, log=print)
        print()
        print('ИТОГ: %s' % result['verdict'])
        if result['errors_file']:
            print('ОШИБКИ: %s' % result['errors_file'])
        return 0 if result['verdict'] == 'ПРОЙДЕНА' else 1
    finally:
        if temp_dir:
            shutil.rmtree(temp_dir, ignore_errors=True)


if __name__ == '__main__':
    raise SystemExit(main())
