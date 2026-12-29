# -*- coding: utf-8 -*-
MACRO_VERSION = "3.10.801"
from libre_macros_change_cells_values_lib import change_cells_values_entry as _entry


def change_cells_values(*args):
    return _entry(*args)


g_exportedScripts = (change_cells_values,)
