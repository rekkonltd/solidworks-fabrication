# -*- coding: utf-8 -*-
"""Обёртка над SolidWorks COM API (позднее связывание).

SolidWorks 2023 отдаёт многие методы без аргументов как свойства,
поэтому все вызовы идут через call().
"""
import os

import pythoncom
import win32com.client as wc
from win32com.client import dynamic

DOC_PART = 1
DOC_ASSEMBLY = 2
DOC_DRAWING = 3

DISP_E_MEMBERNOTFOUND = -2147352573

EXPORT_SHEET_METAL = 1
EXPORT_PDF = 1
SAVE_SILENT = 1
SAVE_COPY = 2
SW_CUSTOM_INFO_TEXT = 30


class SwError(RuntimeError):
    pass


def _wrap(result):
    if hasattr(result, "Invoke"):
        return wc.Dispatch(result)
    if isinstance(result, tuple):
        return tuple(_wrap(item) for item in result)
    return result


def call(value, *args):
    """Вызвать COM-член, который может быть как методом, так и свойством.

    Часть членов без аргументов (GetCurrentSheet, CreateMassProperty,
    CreateSelectData) pywin32 отдает уже разрешенным объектом: вызов такого
    объекта бьет в DISPID_VALUE и дает DISP_E_MEMBERNOTFOUND. Если же член
    пришел методом, а SolidWorks ждет DISPATCH_PROPERTYGET, повторяем вызов
    как свойство.
    """
    if not callable(value):
        return value
    if hasattr(value, "_oleobj_"):
        return value
    try:
        return value(*args)
    except pythoncom.com_error as exc:
        if exc.hresult != DISP_E_MEMBERNOTFOUND:
            raise
        parent = getattr(value, "__self__", None)
        name = getattr(value, "__name__", None)
        if parent is None or name is None or not hasattr(parent, "_oleobj_"):
            raise
        dispid = parent._oleobj_.GetIDsOfNames(name)
        return _wrap(parent._oleobj_.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYGET,
                                            True, *args))


def member(obj, name, *args):
    """То же, но по имени члена: member(sheet, "GetViews")."""
    value = getattr(obj, name, None)
    if value is None:
        return None
    return call(value, *args)


def byref_i4():
    return wc.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)


def byref_bstr():
    return wc.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, "")


def _short(path, limit=70):
    name = os.path.basename(path)
    return name if len(name) <= limit else name[: limit - 3] + "..."


class SolidWorks:
    def __init__(self, visible=True):
        # dynamic.Dispatch: GetActiveObject отдает типизированную обертку gen_py,
        # в которой byref-параметры OpenDoc6/SaveAs должны быть числами.
        self.app = dynamic.Dispatch("SldWorks.Application")
        self.app.Visible = visible
        self._owned = []

    @property
    def revision(self):
        return call(self.app.RevisionNumber)

    # --- документы -------------------------------------------------
    def open(self, path, doc_type):
        """Открыть документ. Если он уже открыт пользователем — не закрывать его."""
        existing = None
        try:
            existing = call(self.app.GetOpenDocumentByName, path)
        except Exception:
            existing = None
        if existing:
            self._owned.append((existing, False))
            return existing

        errors, warnings = byref_i4(), byref_i4()
        model = self.app.OpenDoc6(path, doc_type, 1, "", errors, warnings)
        if not model:
            raise SwError(
                "не удалось открыть %s (errors=%s, warnings=%s)"
                % (_short(path), errors.value, warnings.value)
            )
        self._owned.append((model, True))
        return model

    def close(self, model, save=False):
        for item in list(self._owned):
            if item[0] is model:
                owned = item[1]
                self._owned.remove(item)
                if not owned:
                    return
                break
        else:
            # уже закрыта или открыта пользователем — не трогаем
            return
        if model is None:
            return
        try:
            title = call(model.GetTitle)
        except Exception:
            # COM-объект документа протух (SolidWorks уже закрыл его)
            return
        if not title:
            return
        if save:
            self.app.SaveDoc2(title, 0)
        try:
            self.app.CloseDoc(title)
        except Exception:
            pass

    def close_all(self):
        for model, owned in list(self._owned):
            self._owned.remove((model, owned))
            if owned and model is not None:
                try:
                    self.app.CloseDoc(call(model.GetTitle))
                except Exception:
                    pass

    def new_drawing(self, template):
        doc = self.app.NewDocument(template, 0, 0, 0)
        if not doc:
            raise SwError("не удалось создать чертеж по шаблону %s" % _short(template))
        self._owned.append((doc, True))
        return doc

    # --- экспорт ---------------------------------------------------
    def export_pdf(self, doc, path):
        pdf = self.app.GetExportFileData(EXPORT_PDF)
        if pdf is None:
            raise SwError("SolidWorks не выдал PDF export data")
        pdf.ViewPdfAfterSaving = False
        errors, warnings = byref_i4(), byref_i4()
        ok = doc.Extension.SaveAs(path, 0, SAVE_SILENT, pdf, errors, warnings)
        if not ok:
            raise SwError(
                "PDF не сохранен: %s (errors=%s, warnings=%s)"
                % (path, errors.value, warnings.value)
            )
        return path

    def save_copy(self, doc, path):
        """Сохранить копию документа, не переименовывая открытый документ."""
        errors, warnings = byref_i4(), byref_i4()
        ok = doc.Extension.SaveAs(path, 0, SAVE_SILENT | SAVE_COPY,
                                  wc.VARIANT(pythoncom.VT_DISPATCH, None),
                                  errors, warnings)
        if not ok:
            raise SwError(
                "копия не сохранена: %s (errors=%s, warnings=%s)"
                % (_short(path), errors.value, warnings.value)
            )
        return path
