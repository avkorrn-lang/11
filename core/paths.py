# -*- coding: utf-8 -*-
"""Где лежит программа.

В обычном режиме (python main.pyw) — папка с исходным кодом.
В заморозке (PyInstaller, portable exe) — папка, в которую положили exe.
Благодаря этому profiles/, config/, справочники xlsx и custom_mapping.json
остаются РЯДОМ с exe обычными редактируемыми файлами: правка профиля
не требует пересборки программы.
"""

import os
import sys


def app_dir(ref_file):
    """Каталог программы: папка exe при заморозке, иначе папка ref_file."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(ref_file))
