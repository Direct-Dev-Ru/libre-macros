# -*- coding: utf-8 -*-
from __future__ import print_function, unicode_literals
MACRO_VERSION = "3.10.801"
import csv
import fnmatch
import json
import os
import re
import shutil
import sys
import tempfile

try:
    unicode
except NameError:
    unicode = str


_CELL_RANGE_RE = re.compile(
    r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)(?::\$?([A-Za-z]{1,3})\$?([1-9][0-9]*))?$"
)
_NUMBER_RE = re.compile(r"^-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?$")


def _column_number(letters):
    number = 0
    for char in letters.upper():
        number = number * 26 + ord(char) - ord("A") + 1
    return number


def _parse_cell_range(text):
    value = unicode(text or u"").strip().replace(u" ", u"")
    match = _CELL_RANGE_RE.match(value)
    if match is None:
        raise ValueError(u"Некорректный диапазон ячеек: %s" % text)
    start_col = _column_number(match.group(1))
    start_row = int(match.group(2))
    end_col = _column_number(match.group(3) or match.group(1))
    end_row = int(match.group(4) or match.group(2))
    if start_col > 16384 or end_col > 16384 or start_row > 1048576 or end_row > 1048576:
        raise ValueError(u"Диапазон выходит за пределы листа: %s" % text)
    if end_col < start_col or end_row < start_row:
        raise ValueError(u"Начало диапазона должно предшествовать концу: %s" % text)
    return start_row - 1, start_col - 1, end_row - 1, end_col - 1


def _parse_constant(text):
    value = unicode(text or u"").strip()
    if value == u"":
        return ""
    folded = value.lower()
    if folded in ("true", "истина"):
        return True
    if folded in ("false", "ложь"):
        return False
    if _NUMBER_RE.match(value):
        try:
            number = float(value) if ("." in value or "e" in folded) else int(value)
            if isinstance(number, float) and number.is_integer() and "e" not in folded:
                return int(number)
            return number
        except Exception:
            pass
    return value


def _parse_constants(text):
    raw = unicode(text or u"")
    if raw.strip() == u"":
        raise ValueError(u"Укажите значение; пустую строку задайте как \"\"")
    try:
        rows = list(csv.reader([raw], skipinitialspace=True))
    except Exception as exc:
        raise ValueError(u"Не удалось разобрать список значений: %s" % exc)
    if not rows or not rows[0]:
        raise ValueError(u"Укажите значение или список значений через запятую")
    return [_parse_constant(item) for item in rows[0]]


def _normalize_sheet_selector(value):
    selector = unicode(value or u"").strip()
    if selector == "":
        raise ValueError(u"Укажите имя листа или его номер (начиная с 1)")
    return selector


def _resolve_sheet_index(selector, names):
    if selector.isdigit():
        index = int(selector) - 1
        if index < 0 or index >= len(names):
            raise ValueError(u"Листа с номером %s нет" % selector)
        return index
    try:
        return names.index(selector)
    except ValueError:
        raise ValueError(u"Лист «%s» не найден" % selector)


def _rule_label(rule):
    if rule["kind"] == "range":
        replacement = u"диапазон %s" % rule["value"]
    else:
        replacement = u"значение %s" % rule["value"]
    return u"%s | %s ← %s" % (rule["sheet"], rule["target"], replacement)


def _settings_dir():
    if sys.platform == "win32":
        base = os.environ.get("APPDATA", os.path.expanduser(u"~"))
    else:
        base = os.path.join(os.path.expanduser(u"~"), u".config")
    return os.path.join(base, u"libre-macros", u"change_cells_values")


def _settings_path():
    return os.path.join(_settings_dir(), u"settings.json")


def _default_settings():
    return {
        "folder": os.path.expanduser(u"~"),
        "mask": u"*.xls*",
        "recursive": False,
        "rules": [],
        "draft": {"sheet": u"", "target": u"", "mode": u"Константа(ы)", "value": u""},
    }


def _settings_bool(value, default=False):
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return bool(value)
    text = unicode(value or u"").strip().lower()
    if text in (u"1", u"true", u"yes", u"да", u"on"):
        return True
    if text in (u"0", u"false", u"no", u"нет", u"off", u""):
        return False
    return bool(default)


def _normalize_saved_rule(raw):
    if not isinstance(raw, dict):
        return None
    sheet = unicode(raw.get("sheet") or u"").strip()
    target = unicode(raw.get("target") or u"").strip()
    kind = unicode(raw.get("kind") or u"").strip()
    value = unicode(raw.get("value") or u"").strip()
    if not sheet or not target or kind not in (u"constant", u"range"):
        return None
    try:
        _parse_cell_range(target)
        if kind == u"range":
            _parse_cell_range(value)
        else:
            _parse_constants(value)
    except Exception:
        return None
    return {"sheet": sheet, "target": target, "kind": kind, "value": value}


def _load_settings():
    settings = _default_settings()
    path = _settings_path()
    if not os.path.isfile(path):
        return settings
    try:
        with open(path, "r", encoding="utf-8") as handle:
            data = json.load(handle)
        if not isinstance(data, dict):
            return settings
        folder = unicode(data.get("folder") or u"").strip()
        mask = unicode(data.get("mask") or u"").strip()
        if folder:
            settings["folder"] = folder
        if mask:
            settings["mask"] = mask
        settings["recursive"] = _settings_bool(data.get("recursive"), False)
        settings["rules"] = [
            rule for rule in (_normalize_saved_rule(item) for item in data.get("rules", []))
            if rule is not None
        ]
        draft = data.get("draft")
        if isinstance(draft, dict):
            mode = unicode(draft.get("mode") or u"Константа(ы)")
            settings["draft"] = {
                "sheet": unicode(draft.get("sheet") or u""),
                "target": unicode(draft.get("target") or u""),
                "mode": mode if mode in (u"Константа(ы)", u"Диапазон") else u"Константа(ы)",
                "value": unicode(draft.get("value") or u""),
            }
    except Exception as exc:
        print(u"Не удалось прочитать настройки change_cells_values: %s" % exc)
    return settings


def _save_settings(settings):
    folder = _settings_dir()
    temp_path = None
    try:
        os.makedirs(folder, exist_ok=True)
        payload = _default_settings()
        for key in ("folder", "mask", "recursive"):
            if key in settings:
                payload[key] = settings[key]
        payload["folder"] = unicode(payload.get("folder") or u"")
        payload["mask"] = unicode(payload.get("mask") or u"*.xls*")
        payload["recursive"] = _settings_bool(payload.get("recursive"), False)
        payload["rules"] = [
            rule for rule in (_normalize_saved_rule(item) for item in settings.get("rules", []))
            if rule is not None
        ]
        draft = settings.get("draft")
        if isinstance(draft, dict):
            payload["draft"] = {
                "sheet": unicode(draft.get("sheet") or u""),
                "target": unicode(draft.get("target") or u""),
                "mode": unicode(draft.get("mode") or u"Константа(ы)"),
                "value": unicode(draft.get("value") or u""),
            }
        fd, temp_path = tempfile.mkstemp(prefix=u".change_cells_values_", suffix=u".json", dir=folder)
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(payload, handle, ensure_ascii=False, indent=2)
        os.replace(temp_path, _settings_path())
        temp_path = None
        return True
    except Exception as exc:
        print(u"Не удалось сохранить настройки change_cells_values: %s" % exc)
        return False
    finally:
        if temp_path and os.path.exists(temp_path):
            try:
                os.unlink(temp_path)
            except Exception:
                pass


def _capture_draft(dialog):
    return {
        "sheet": _control_text(dialog, u"SheetEdit"),
        "target": _control_text(dialog, u"TargetEdit"),
        "mode": _control_text(dialog, u"ModeCombo") or u"Константа(ы)",
        "value": _control_text(dialog, u"ValueEdit"),
    }


def _control_text(dialog, name):
    try:
        return dialog.getControl(name).getText()
    except Exception:
        return u""


def _apply_control_font(control, height=10, bold=False):
    try:
        descriptor = control.FontDescriptor
        descriptor.Height = int(height)
        if bold:
            descriptor.Weight = 150
        control.FontDescriptor = descriptor
    except Exception:
        try:
            control.FontHeight = int(height)
            if bold:
                control.FontWeight = 150
        except Exception:
            pass


def _add_label(model, name, text, x, y, width, height=18, bold=True):
    control = model.createInstance(u"com.sun.star.awt.UnoControlFixedTextModel")
    control.Name = name
    control.Label = text
    control.PositionX = x
    control.PositionY = y
    control.Width = width
    control.Height = height
    _apply_control_font(control, height=10, bold=bold)
    model.insertByName(name, control)
    return control


def _add_edit(model, name, x, y, width, height=22):
    control = model.createInstance(u"com.sun.star.awt.UnoControlEditModel")
    control.Name = name
    control.PositionX = x
    control.PositionY = y
    control.Width = width
    control.Height = height
    try:
        from libre_macros_ui_theme import apply_edit_font

        apply_edit_font(control)
    except Exception:
        _apply_control_font(control)
    model.insertByName(name, control)
    return control


def _add_button(model, name, label, x, y, width, height=24, push_type=None):
    control = model.createInstance(u"com.sun.star.awt.UnoControlButtonModel")
    control.Name = name
    control.Label = label
    control.PositionX = x
    control.PositionY = y
    control.Width = width
    control.Height = height
    if push_type is not None:
        control.PushButtonType = push_type
    _apply_control_font(control, height=10)
    model.insertByName(name, control)
    return control


def _dialog_parent(ctx):
    try:
        desktop = ctx.getServiceManager().createInstanceWithContext(
            u"com.sun.star.frame.Desktop", ctx
        )
        doc = desktop.getCurrentComponent()
        return doc.getCurrentController().getFrame().getContainerWindow()
    except Exception:
        return None


def _show_themed_text_dialog(text, title, confirm=False):
    import uno

    text = unicode(text or u"")
    ctx = uno.getComponentContext()
    smgr = ctx.getServiceManager()
    model = smgr.createInstanceWithContext(u"com.sun.star.awt.UnoControlDialogModel", ctx)
    width = 600
    margin = 12
    button_width = 92
    button_height = 24
    estimated_lines = max(1, len(text) // 76 + text.count(u"\n") + 1)
    text_height = max(54, min(240, estimated_lines * 15 + 8))
    model.Title = unicode(title or u"Сообщение")
    model.Width = width
    model.Height = margin + text_height + 10 + button_height + margin
    try:
        model.Closeable = True
    except Exception:
        pass

    message = _add_edit(model, u"MessageEdit", margin, margin, width - 2 * margin, text_height)
    message.Text = text
    for property_name, property_value in (
        (u"MultiLine", True),
        (u"ReadOnly", True),
        (u"VScroll", True),
    ):
        try:
            setattr(message, property_name, property_value)
        except Exception:
            pass
    button_y = margin + text_height + 10
    if confirm:
        cancel_x = width - margin - button_width
        execute_x = cancel_x - 10 - button_width
        execute = _add_button(
            model, u"ExecuteButton", u"Выполнить", execute_x, button_y, button_width,
            button_height, push_type=1
        )
        execute.DefaultButton = False
        cancel = _add_button(
            model, u"CancelButton", u"Отмена", cancel_x, button_y, button_width,
            button_height, push_type=2
        )
        cancel.DefaultButton = True
    else:
        ok = _add_button(
            model, u"OkButton", u"ОК", width - margin - button_width, button_y,
            button_width, button_height, push_type=1
        )
        ok.DefaultButton = True

    try:
        from libre_macros_ui_theme import apply_soft_gray_orange_theme

        apply_soft_gray_orange_theme(model, title_text=model.Title)
    except Exception:
        pass
    dialog = smgr.createInstanceWithContext(u"com.sun.star.awt.UnoControlDialog", ctx)
    dialog.setModel(model)
    toolkit = smgr.createInstanceWithContext(u"com.sun.star.awt.Toolkit", ctx)
    try:
        dialog.createPeer(toolkit, _dialog_parent(ctx))
    except Exception:
        dialog.createPeer(toolkit, None)
    result = 0
    try:
        result = dialog.execute()
    finally:
        try:
            dialog.dispose()
        except Exception:
            pass
    return result == 1 if confirm else None


def _message(text, title=u"Изменение значений ячеек"):
    try:
        _show_themed_text_dialog(text, title, confirm=False)
    except Exception as exc:
        print(u"%s: %s" % (title, text))
        print(u"Не удалось показать сообщение: %s" % exc)


def _confirm_processing(folder, masks, recursive, rules, file_count):
    lines = [
        u"Папка: %s" % folder,
        u"Маска: %s" % u"; ".join(masks),
        u"Подкаталоги: %s" % (u"да" if recursive else u"нет"),
        u"Найдено файлов: %s" % file_count,
        u"Правил замены: %s" % len(rules),
        u"",
    ]
    lines.extend(_rule_label(rule) for rule in rules)
    lines.extend((
        u"",
        u"Файлы .xls не поддерживаются; обрабатываются XLSX, XLSM и ODS.",
        u"",
        u"Продолжить обработку?",
    ))
    return _show_themed_text_dialog(
        u"\n".join(lines), u"Подтверждение обработки", confirm=True
    )


class _NullProgress(object):
    def update(self, text, value=None, maximum=None):
        return None

    def close(self):
        return None


class _ThemedProgress(object):
    def __init__(self, dialog, toolkit):
        self.dialog = dialog
        self.toolkit = toolkit

    def update(self, text, value=None, maximum=None):
        if self.dialog is None:
            return
        try:
            self.dialog.getModel().getByName(u"ProgressText").Label = unicode(text or u"")
        except Exception:
            pass
        try:
            bar = self.dialog.getModel().getByName(u"ProgressBar")
            if maximum is not None:
                bar.ProgressValueMax = max(1, int(maximum))
            if value is not None:
                bar.ProgressValue = int(value)
        except Exception:
            pass
        try:
            self.toolkit.processEventsToIdle(30)
        except Exception:
            pass

    def close(self):
        if self.dialog is None:
            return
        try:
            self.dialog.setVisible(False)
        except Exception:
            pass
        try:
            self.dialog.dispose()
        except Exception:
            pass
        self.dialog = None


def _create_progress_dialog(total):
    try:
        import uno

        ctx = uno.getComponentContext()
        smgr = ctx.getServiceManager()
        model = smgr.createInstanceWithContext(u"com.sun.star.awt.UnoControlDialogModel", ctx)
        model.Title = u"Выполнение обработки"
        model.Width = 600
        model.Height = 130
        try:
            model.Closeable = False
            model.Moveable = True
        except Exception:
            pass
        text = _add_label(model, u"ProgressText", u"Подготовка…", 12, 12, 576, 38, bold=False)
        try:
            text.MultiLine = True
        except Exception:
            pass
        bar = model.createInstance(u"com.sun.star.awt.UnoControlProgressBarModel")
        bar.Name = u"ProgressBar"
        bar.PositionX = 12
        bar.PositionY = 63
        bar.Width = 576
        bar.Height = 18
        bar.ProgressValueMin = 0
        bar.ProgressValueMax = max(1, int(total))
        bar.ProgressValue = 0
        model.insertByName(u"ProgressBar", bar)
        from libre_macros_ui_theme import apply_soft_gray_orange_theme

        apply_soft_gray_orange_theme(model, title_text=model.Title)
        dialog = smgr.createInstanceWithContext(u"com.sun.star.awt.UnoControlDialog", ctx)
        dialog.setModel(model)
        toolkit = smgr.createInstanceWithContext(u"com.sun.star.awt.Toolkit", ctx)
        try:
            dialog.createPeer(toolkit, _dialog_parent(ctx))
        except Exception:
            dialog.createPeer(toolkit, None)
        dialog.setVisible(True)
        try:
            dialog.toFront()
        except Exception:
            pass
        progress = _ThemedProgress(dialog, toolkit)
        progress.update(u"Подготовка к обработке…", 0, max(1, int(total)))
        return progress
    except Exception as exc:
        print(u"Не удалось открыть диалог прогресса: %s" % exc)
        return _NullProgress()


def _pick_folder(initial_dir):
    import uno

    ctx = uno.getComponentContext()
    picker = ctx.getServiceManager().createInstanceWithContext(
        u"com.sun.star.ui.dialogs.FolderPicker", ctx
    )
    folder = os.path.expanduser(initial_dir or u"~")
    if os.path.isdir(folder):
        try:
            picker.setDisplayDirectory(uno.systemPathToFileUrl(folder))
        except Exception:
            pass
    if picker.execute() != 1:
        return None
    try:
        return uno.fileUrlToSystemPath(picker.getDirectory())
    except Exception:
        return picker.getDirectory()


def _make_dialog_handler(dialog, state):
    import unohelper
    from com.sun.star.awt import XActionListener

    class _DialogHandler(unohelper.Base, XActionListener):
        def __init__(self, dialog, state):
            unohelper.Base.__init__(self)
            self.dialog = dialog
            self.state = state

        def actionPerformed(self, event):
            try:
                name = unicode(event.Source.getModel().Name)
            except Exception:
                return
            if name == u"BrowseButton":
                folder = _pick_folder(_control_text(self.dialog, u"FolderEdit"))
                if folder:
                    self.dialog.getControl(u"FolderEdit").setText(folder)
            elif name == u"AddRuleButton":
                try:
                    sheet = _normalize_sheet_selector(_control_text(self.dialog, u"SheetEdit"))
                    target = _control_text(self.dialog, u"TargetEdit").strip()
                    _parse_cell_range(target)
                    mode = _control_text(self.dialog, u"ModeCombo").strip()
                    value = _control_text(self.dialog, u"ValueEdit").strip()
                    if mode == u"Диапазон":
                        _parse_cell_range(value)
                        kind = "range"
                    else:
                        _parse_constants(value)
                        kind = "constant"
                    rule = {"sheet": sheet, "target": target, "kind": kind, "value": value}
                    self.state["rules"].append(rule)
                    self.dialog.getControl(u"RulesList").Model.StringItemList = tuple(
                        _rule_label(item) for item in self.state["rules"]
                    )
                    self.dialog.getControl(u"TargetEdit").setText(u"")
                    self.dialog.getControl(u"ValueEdit").setText(u"")
                except Exception as exc:
                    _message(unicode(exc), title=u"Проверьте правило")
            elif name == u"RemoveRuleButton":
                list_control = self.dialog.getControl(u"RulesList")
                positions = list_control.getSelectedItemsPos()
                if positions:
                    index = int(positions[0])
                    if 0 <= index < len(self.state["rules"]):
                        del self.state["rules"][index]
                        list_control.Model.StringItemList = tuple(
                            _rule_label(item) for item in self.state["rules"]
                        )

        def disposing(self, event):
            return None

    return _DialogHandler(dialog, state)


def _create_dialog():
    import uno

    settings = _load_settings()
    draft = settings.get("draft") or _default_settings()["draft"]
    ctx = uno.getComponentContext()
    smgr = ctx.getServiceManager()
    model = smgr.createInstanceWithContext(u"com.sun.star.awt.UnoControlDialogModel", ctx)
    model.PositionX = 100
    model.PositionY = 80
    model.Width = 600
    model.Height = 445
    model.Title = u"Изменение значений ячеек в файлах"

    _add_label(model, u"FolderLabel", u"Папка обработки:", 12, 10, 150)
    folder = _add_edit(model, u"FolderEdit", 12, 29, 498, 22)
    folder.Text = settings.get("folder") or os.path.expanduser(u"~")
    _add_button(model, u"BrowseButton", u"Обзор…", 520, 28, 68)

    _add_label(model, u"MaskLabel", u"Маска файлов:", 12, 57, 150)
    mask = _add_edit(model, u"MaskEdit", 12, 76, 576, 22)
    mask.Text = settings.get("mask") or u"*.xls*"

    recursive = model.createInstance(u"com.sun.star.awt.UnoControlCheckBoxModel")
    recursive.Name = u"RecursiveCheck"
    recursive.Label = u"Включая подкаталоги"
    recursive.PositionX = 12
    recursive.PositionY = 103
    recursive.Width = 200
    recursive.Height = 20
    recursive.State = 1 if settings.get("recursive") else 0
    _apply_control_font(recursive, height=10)
    model.insertByName(u"RecursiveCheck", recursive)

    _add_label(model, u"RulesLabel", u"Правила замены (применяются по порядку):", 12, 128, 576)
    rules = model.createInstance(u"com.sun.star.awt.UnoControlListBoxModel")
    rules.Name = u"RulesList"
    rules.PositionX = 12
    rules.PositionY = 148
    rules.Width = 576
    rules.Height = 84
    rules.MultiSelection = False
    rules.StringItemList = tuple(_rule_label(item) for item in settings.get("rules", []))
    try:
        from libre_macros_ui_theme import apply_listbox_font

        apply_listbox_font(rules)
    except Exception:
        _apply_control_font(rules)
    model.insertByName(u"RulesList", rules)

    _add_label(model, u"SheetLabel", u"Лист (имя или номер):", 12, 239, 220)
    sheet_edit = _add_edit(model, u"SheetEdit", 12, 258, 220)
    sheet_edit.Text = draft.get("sheet", u"")
    _add_label(model, u"TargetLabel", u"Изменяемый диапазон:", 254, 239, 334)
    target_edit = _add_edit(model, u"TargetEdit", 254, 258, 334)
    target_edit.Text = draft.get("target", u"")

    _add_label(model, u"ModeLabel", u"Заменить на:", 12, 286, 150)
    mode = model.createInstance(u"com.sun.star.awt.UnoControlComboBoxModel")
    mode.Name = u"ModeCombo"
    mode.PositionX = 12
    mode.PositionY = 305
    mode.Width = 150
    mode.Height = 22
    mode.Dropdown = True
    mode.ReadOnly = True
    mode.StringItemList = (u"Константа(ы)", u"Диапазон")
    mode.Text = draft.get("mode") or u"Константа(ы)"
    try:
        from libre_macros_ui_theme import apply_edit_font

        apply_edit_font(mode)
    except Exception:
        _apply_control_font(mode)
    model.insertByName(u"ModeCombo", mode)
    _add_label(model, u"ValueLabel", u"Значение или исходный диапазон:", 174, 286, 414)
    value_edit = _add_edit(model, u"ValueEdit", 174, 305, 414)
    value_edit.Text = draft.get("value", u"")

    _add_button(model, u"AddRuleButton", u"Добавить правило", 12, 338, 145)
    _add_button(model, u"RemoveRuleButton", u"Удалить выбранное", 165, 338, 155)
    hint = _add_label(
        model,
        u"HintLabel",
        u"Диапазоны: A1 или A1:B5; значения через запятую повторяются по строкам (пусто: \"\").\n"
        u"Копируются значения в пределах общей части размеров, начиная с верхнего левого угла.\n"
        u"Перед запуском закройте книги в Calc. Поддерживаются XLSX, XLSM и ODS.",
        12,
        364,
        576,
        38,
        bold=False,
    )
    hint.MultiLine = True
    _apply_control_font(hint, height=9)
    _add_button(model, u"RunButton", u"Выполнить", 416, 405, 80, push_type=1).DefaultButton = True
    _add_button(model, u"CancelButton", u"Отмена", 508, 405, 80, push_type=2)
    try:
        from libre_macros_ui_theme import apply_soft_gray_orange_theme

        apply_soft_gray_orange_theme(model, title_text=model.Title)
    except Exception:
        pass
    try:
        model.Sizeable = False
    except Exception:
        pass

    dialog = smgr.createInstanceWithContext(u"com.sun.star.awt.UnoControlDialog", ctx)
    dialog.setModel(model)
    toolkit = smgr.createInstanceWithContext(u"com.sun.star.awt.Toolkit", ctx)
    parent = None
    try:
        desktop = smgr.createInstanceWithContext(u"com.sun.star.frame.Desktop", ctx)
        doc = desktop.getCurrentComponent()
        parent = doc.getCurrentController().getFrame().getContainerWindow()
    except Exception:
        pass
    try:
        dialog.createPeer(toolkit, parent)
    except Exception:
        dialog.createPeer(toolkit, None)
    state = {"rules": [dict(item) for item in settings.get("rules", [])]}
    handler = _make_dialog_handler(dialog, state)
    for name in (u"BrowseButton", u"AddRuleButton", u"RemoveRuleButton"):
        dialog.getControl(name).addActionListener(handler)
    return dialog, state, handler


def _walk_matching_files(folder, masks, recursive):
    matches = []
    if recursive:
        walker = os.walk(folder)
    else:
        try:
            entries = os.listdir(folder)
        except Exception as exc:
            raise ValueError(u"Не удалось прочитать папку %s: %s" % (folder, exc))
        walker = [(folder, [], entries)]
    for current, _dirs, names in walker:
        for name in names:
            lowered = name.lower()
            if lowered.startswith(u"~$") or name.startswith(u"."):
                continue
            if any(fnmatch.fnmatchcase(lowered, mask.lower()) for mask in masks):
                matches.append(os.path.join(current, name))
    matches.sort(key=lambda path: path.lower())
    return matches


def _parse_masks(value):
    masks = [item.strip() for item in str(value or "").split(";") if item.strip()]
    if not masks:
        raise ValueError(u"Укажите маску файлов, например *.xls*")
    return masks


def _apply_xlsx_rule(workbook, rule):
    from openpyxl.utils.cell import range_boundaries

    sheet_names = list(workbook.sheetnames)
    sheet_index = _resolve_sheet_index(rule["sheet"], sheet_names)
    sheet = workbook[sheet_names[sheet_index]]
    min_row, min_col, max_col, max_row = range_boundaries(rule["target"].replace("$", ""))
    if rule["kind"] == "constant":
        values = _parse_constants(rule["value"])
        for row in range(min_row, max_row + 1):
            for col in range(min_col, max_col + 1):
                index = ((row - min_row) * (max_col - min_col + 1) + col - min_col) % len(values)
                sheet.cell(row=row, column=col).value = values[index]
        return

    src_min_row, src_min_col, src_max_col, src_max_row = range_boundaries(
        rule["value"].replace("$", "")
    )
    height = min(max_row - min_row + 1, src_max_row - src_min_row + 1)
    width = min(max_col - min_col + 1, src_max_col - src_min_col + 1)
    from openpyxl.formula.translate import Translator

    payload = []
    for r in range(height):
        values = []
        for c in range(width):
            source_cell = sheet.cell(row=src_min_row + r, column=src_min_col + c)
            value = source_cell.value
            if isinstance(value, str) and value.startswith(u"="):
                target_cell = sheet.cell(row=min_row + r, column=min_col + c)
                try:
                    value = Translator(value, origin=source_cell.coordinate).translate_formula(
                        target_cell.coordinate
                    )
                except Exception:
                    pass
            values.append(value)
        payload.append(values)
    for r, values in enumerate(payload):
        for c, value in enumerate(values):
            sheet.cell(row=min_row + r, column=min_col + c).value = value


def _process_xlsx(path, rules):
    import openpyxl_bundled
    from openpyxl import load_workbook

    extension = os.path.splitext(path)[1].lower()
    temp_path = None
    workbook = load_workbook(
        path,
        read_only=False,
        data_only=False,
        keep_vba=(extension == u".xlsm"),
        keep_links=True,
    )
    try:
        for rule in rules:
            _apply_xlsx_rule(workbook, rule)
        handle, temp_path = tempfile.mkstemp(
            prefix=u".change_cells_values_", suffix=extension, dir=os.path.dirname(path)
        )
        os.close(handle)
        workbook.save(temp_path)
        workbook.close()
        shutil.copystat(path, temp_path)
        os.replace(temp_path, path)
        temp_path = None
    finally:
        try:
            workbook.close()
        except Exception:
            pass
        if temp_path and os.path.exists(temp_path):
            os.unlink(temp_path)


def _odf_cell_classes():
    from odf.table import CoveredTableCell, TableCell

    return TableCell, CoveredTableCell


def _is_odf_cell(node):
    TableCell, CoveredTableCell = _odf_cell_classes()
    return isinstance(node, (TableCell, CoveredTableCell))


def _repeat_count(node, attribute):
    try:
        return max(1, int(node.getAttribute(attribute) or 1))
    except Exception:
        return 1


def _set_repeat_count(node, attribute, count):
    if count > 1:
        node.setAttribute(attribute, str(count))
    else:
        node.removeAttribute(attribute)


def _insert_after(parent, reference, node):
    children = parent.childNodes
    try:
        index = children.index(reference)
    except Exception:
        parent.addElement(node)
        return
    if index + 1 < len(children):
        parent.insertBefore(node, children[index + 1])
    else:
        parent.addElement(node)


def _split_repeat(parent, node, attribute, offset):
    count = _repeat_count(node, attribute)
    if count <= 1:
        return node
    target = node.cloneNode(deep=True)
    _set_repeat_count(target, attribute, 1)
    before = offset
    after = count - offset - 1
    if before == 0:
        parent.insertBefore(target, node)
    else:
        _set_repeat_count(node, attribute, before)
        _insert_after(parent, node, target)
    if before == 0:
        _set_repeat_count(node, attribute, after)
        if after <= 0:
            parent.removeChild(node)
    elif after > 0:
        trailing = node.cloneNode(deep=True)
        _set_repeat_count(trailing, attribute, after)
        _insert_after(parent, target, trailing)
    return target


def _odf_rows(table):
    from odf.table import TableRow

    return table.getElementsByType(TableRow)


def _odf_row_at(table, row_index, create=False):
    current = 0
    for row in _odf_rows(table):
        count = _repeat_count(row, u"numberrowsrepeated")
        if current <= row_index < current + count:
            parent = row.parentNode
            return _split_repeat(parent, row, u"numberrowsrepeated", row_index - current)
        current += count
    if not create:
        return None
    from odf.table import TableRow

    while current <= row_index:
        row = TableRow()
        table.addElement(row)
        current += 1
        if current - 1 == row_index:
            return row
    return None


def _odf_cell_at(row, col_index, create=False):
    current = 0
    for node in list(row.childNodes):
        if not _is_odf_cell(node):
            continue
        count = _repeat_count(node, u"numbercolumnsrepeated")
        if current <= col_index < current + count:
            if node.__class__.__name__ == "CoveredTableCell":
                return node
            return _split_repeat(row, node, u"numbercolumnsrepeated", col_index - current)
        current += count
    if not create:
        return None
    from odf.table import TableCell

    while current <= col_index:
        cell = TableCell()
        row.addElement(cell)
        current += 1
        if current - 1 == col_index:
            return cell
    return None


def _odf_text_content(node):
    data = getattr(node, u"data", None)
    if data is not None:
        return unicode(data)
    return u"".join(_odf_text_content(child) for child in getattr(node, u"childNodes", ()))


def _odf_cell_value(cell):
    if cell is None:
        return None
    value_type = cell.getAttribute(u"valuetype")
    if value_type in (u"float", u"currency", u"percentage"):
        raw = cell.getAttribute(u"value")
        try:
            number = float(raw)
            return int(number) if number.is_integer() else number
        except Exception:
            return raw
    if value_type == u"boolean":
        return unicode(cell.getAttribute(u"booleanvalue")).lower() == u"true"
    if value_type in (u"date", u"time"):
        attribute = u"datevalue" if value_type == u"date" else u"timevalue"
        return {"_odf_type": value_type, "_odf_value": cell.getAttribute(attribute)}
    from odf.text import P

    paragraphs = cell.getElementsByType(P)
    return u"\n".join(_odf_text_content(paragraph) for paragraph in paragraphs)


def _odf_clear_value(cell):
    for attribute in (
        u"formula",
        u"value",
        u"stringvalue",
        u"booleanvalue",
        u"datevalue",
        u"timevalue",
        u"currency",
    ):
        try:
            cell.removeAttribute(attribute)
        except Exception:
            pass
    for paragraph in list(cell.childNodes):
        if getattr(paragraph, u"qname", (None, None))[1] == u"p":
            cell.removeChild(paragraph)


def _odf_set_value(cell, value):
    from odf.table import CoveredTableCell, TableCell
    from odf.text import P

    if isinstance(cell, CoveredTableCell):
        raise ValueError(u"Нельзя записать значение в ячейку, скрытую объединением")
    _odf_clear_value(cell)
    if isinstance(value, dict) and value.get("_odf_type") in (u"date", u"time"):
        value_type = value["_odf_type"]
        cell.setAttribute(u"valuetype", value_type)
        attribute = u"datevalue" if value_type == u"date" else u"timevalue"
        cell.setAttribute(attribute, value.get("_odf_value") or u"")
        return
    if value is None or value == u"":
        cell.setAttribute(u"valuetype", u"string")
        return
    if isinstance(value, bool):
        cell.setAttribute(u"valuetype", u"boolean")
        cell.setAttribute(u"booleanvalue", u"true" if value else u"false")
        return
    if isinstance(value, (int, float)):
        cell.setAttribute(u"valuetype", u"float")
        cell.setAttribute(u"value", unicode(value))
        return
    cell.setAttribute(u"valuetype", u"string")
    cell.addElement(P(text=unicode(value)))


def _apply_odf_rule(table, rule):
    target_top, target_left, target_bottom, target_right = _parse_cell_range(rule["target"])
    if rule["kind"] == "constant":
        values = _parse_constants(rule["value"])
        width = target_right - target_left + 1
        for row_index in range(target_top, target_bottom + 1):
            row = _odf_row_at(table, row_index, create=True)
            for col_index in range(target_left, target_right + 1):
                index = ((row_index - target_top) * width + col_index - target_left) % len(values)
                cell = _odf_cell_at(row, col_index, create=True)
                _odf_set_value(cell, values[index])
        return

    source_top, source_left, source_bottom, source_right = _parse_cell_range(rule["value"])
    height = min(target_bottom - target_top + 1, source_bottom - source_top + 1)
    width = min(target_right - target_left + 1, source_right - source_left + 1)
    payload = []
    for row_offset in range(height):
        source_row = _odf_row_at(table, source_top + row_offset, create=False)
        values = []
        for col_offset in range(width):
            source_cell = _odf_cell_at(source_row, source_left + col_offset) if source_row else None
            values.append(_odf_cell_value(source_cell))
        payload.append(values)
    for row_offset, values in enumerate(payload):
        row = _odf_row_at(table, target_top + row_offset, create=True)
        for col_offset, value in enumerate(values):
            cell = _odf_cell_at(row, target_left + col_offset, create=True)
            _odf_set_value(cell, value)


def _process_ods(path, rules):
    import odf_bundled
    from odf.opendocument import load
    from odf.table import Table

    document = load(path)
    tables = document.spreadsheet.getElementsByType(Table)
    table_names = [unicode(table.getAttribute(u"name") or u"") for table in tables]
    for rule in rules:
        index = _resolve_sheet_index(rule["sheet"], table_names)
        _apply_odf_rule(tables[index], rule)

    extension = os.path.splitext(path)[1].lower()
    handle, temp_path = tempfile.mkstemp(
        prefix=u".change_cells_values_", suffix=extension, dir=os.path.dirname(path)
    )
    os.close(handle)
    try:
        document.save(temp_path)
        shutil.copystat(path, temp_path)
        os.replace(temp_path, path)
        temp_path = None
    finally:
        if temp_path and os.path.exists(temp_path):
            os.unlink(temp_path)


def _process_file(path, rules):
    extension = os.path.splitext(path)[1].lower()
    if extension in (u".xlsx", u".xlsm"):
        _process_xlsx(path, rules)
        return
    if extension == u".ods":
        _process_ods(path, rules)
        return
    raise ValueError(u"формат %s не поддерживается (доступны XLSX, XLSM и ODS)" % extension)


def _open_document_paths():
    try:
        import uno

        ctx = uno.getComponentContext()
        desktop = ctx.getServiceManager().createInstanceWithContext(
            u"com.sun.star.frame.Desktop", ctx
        )
        enumeration = desktop.getComponents().createEnumeration()
        paths = set()
        while enumeration.hasMoreElements():
            component = enumeration.nextElement()
            try:
                url = component.getURL()
                if url and url.startswith(u"file:"):
                    paths.add(os.path.normcase(os.path.abspath(uno.fileUrlToSystemPath(url))))
            except Exception:
                pass
        return paths
    except Exception:
        return set()


def _process_files(folder, paths, rules, progress=None):
    total = len(paths)
    if total == 0:
        if progress is not None:
            progress.update(u"Файлы по маске не найдены.", 1, 1)
        return 0, [], 0
    successes = 0
    errors = []
    unsupported = 0
    open_paths = _open_document_paths()
    for index, path in enumerate(paths, 1):
        relative_path = os.path.relpath(path, folder)
        if progress is not None:
            progress.update(u"Файл %s из %s:\n%s" % (index, total, relative_path), index - 1, total)
        normalized_path = os.path.normcase(os.path.abspath(path))
        if normalized_path in open_paths:
            errors.append(
                u"%s — файл открыт в Calc, закройте его перед обработкой" % relative_path
            )
        else:
            try:
                _process_file(path, rules)
                successes += 1
            except Exception as exc:
                if os.path.splitext(path)[1].lower() == u".xls":
                    unsupported += 1
                errors.append(u"%s — %s" % (relative_path, exc))
        if progress is not None:
            progress.update(u"Завершено файлов: %s из %s" % (index, total), index, total)
    return successes, errors, unsupported


def _format_result(successes, errors, unsupported):
    lines = [u"Обработано файлов: %s" % successes]
    if errors:
        lines.append(u"Ошибок или пропусков: %s" % len(errors))
        if unsupported:
            lines.append(u"Среди них .xls: %s (формат не поддерживается)" % unsupported)
        lines.extend(errors[:20])
        if len(errors) > 20:
            lines.append(u"… и ещё %s" % (len(errors) - 20))
    elif successes == 0:
        lines.append(u"Файлы по маске не найдены.")
    return u"\n".join(lines)


def _confirm_processing(folder, masks, recursive, rules, file_count):
    lines = [
        u"Папка: %s" % folder,
        u"Маска: %s" % u"; ".join(masks),
        u"Включая подкаталоги: %s" % (u"да" if recursive else u"нет"),
        u"Файлов найдено: %s" % file_count,
        u"Правила (применяются по порядку):",
    ]
    lines.extend(u"• %s" % _rule_label(rule) for rule in rules)
    lines.extend((
        u"",
        u"Файлы .xls не поддерживаются; обрабатываются XLSX, XLSM и ODS.",
        u"",
        u"Продолжить обработку?",
    ))
    return _show_themed_text_dialog(
        u"\n".join(lines), u"Подтверждение обработки", confirm=True
    )


def change_cells_values_entry(*args):
    dialog, state, handler = _create_dialog()
    try:
        result = dialog.execute()
        state["folder"] = _control_text(dialog, u"FolderEdit")
        state["mask"] = _control_text(dialog, u"MaskEdit")
        state["recursive"] = bool(dialog.getControl(u"RecursiveCheck").getState())
        state["draft"] = _capture_draft(dialog)
    finally:
        try:
            dialog.dispose()
        except Exception:
            pass
    if result != 1:
        return

    rules = state.get("rules") or []
    _save_settings(state)
    if not rules:
        _message(u"Добавьте хотя бы одно правило замены.")
        return
    folder_input = unicode(state.get("folder") or u"").strip()
    if not folder_input:
        _message(u"Укажите папку обработки.")
        return
    folder = os.path.abspath(os.path.expanduser(folder_input))
    if not os.path.isdir(folder):
        _message(u"Указанная папка не найдена:\n%s" % folder)
        return
    try:
        masks = _parse_masks(state.get("mask") or u"*.xls*")
        paths = _walk_matching_files(folder, masks, bool(state.get("recursive")))
    except Exception as exc:
        _message(unicode(exc), title=u"Не удалось выполнить обработку")
        return
    if not _confirm_processing(
        folder, masks, bool(state.get("recursive")), rules, len(paths)
    ):
        return

    progress = _create_progress_dialog(len(paths))
    try:
        successes, errors, unsupported = _process_files(folder, paths, rules, progress)
    except Exception as exc:
        successes, errors, unsupported = 0, [unicode(exc)], 0
    finally:
        progress.close()
    _message(_format_result(successes, errors, unsupported))

