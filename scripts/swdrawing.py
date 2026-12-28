# -*- coding: utf-8 -*-
"""Чертежи A4 (ЕСКД) для листовых деталей и сборок.

Лист A4 вертикальный, все подписи — шрифтом не крупнее 14 пт (пункты
SolidWorks). Графы штампа заполняются текстом заметок формата листа: в
шаблоне NEW SappFire 25 поля ссылаются на свойства листа ($PRPSHEET), а
собственный формат этих заметок (до 27 пт) не подходит под длинные
обозначения. Размеры — только линейные; угловые размеры на развертке не
ставятся, направление гибов подписывается текстом.
"""
import datetime
import math
import os

import pythoncom
import win32com.client as wc

import swmodel
from swcom import SwError, call

_NONE = wc.VARIANT(pythoncom.VT_DISPATCH, None)

SHEET_W, SHEET_H = 0.210, 0.297
FONT = "Arial"
MAX_PT = 14
NOTE_PT = 10
TITLE_PT = 12
MM_PER_PT = 0.0254 / 72.0
LINE_HEIGHT = 1.15

SW_DIMENSION_TEXT_FORMAT = 1
SW_BEND_NOTES_TEXT_FORMAT = 28

FLAT_C = (0.090, 0.215)
FLAT_BOX = (0.110, 0.092)
FRONT_C = (0.080, 0.128)
FRONT_BOX = (0.105, 0.036)
PROFILE_C = (0.170, 0.128)
PROFILE_BOX = (0.030, 0.040)
ISO_C = (0.182, 0.226)
ISO_TARGET_W = 0.038

ASSEMBLY_CENTERS = ((0.065, 0.195), (0.155, 0.195))
ASSEMBLY_BOX = (0.085, 0.120)

STANDARD_DENOMINATORS = [1, 2, 2.5, 3, 4, 5, 10, 15, 20, 25]

DEFAULT_DEVELOPER = "Давиденко Е. Н."
DEFAULT_REVISION = "0"

# Ячейки штампа и рамки (координаты листа, м).
DEVELOPER_BOX = (0.0370, 0.0300, 0.0600, 0.0350)
DATE_BOX = (0.0750, 0.0300, 0.0850, 0.0350)
REVISION_BOX = (0.0200, 0.0400, 0.0270, 0.0450)
REVISION_DATE_BOX = (0.0750, 0.0400, 0.0850, 0.0450)
CODE_BOX = (0.0210, 0.2790, 0.0890, 0.2910)

# Логотип — картинка эскиза листа. Видимая часть занимает не всю картинку:
# доли полей слева, справа, снизу и сверху (от размера картинки).
LOGO_INK = (0.1836, 0.2049, 0.1389, 0.1272)
LOGO_WIDTH = 0.0267
LOGO_RIGHT = 0.2020
LOGO_TOP = 0.2890

# Заметки формата листа (шаблон NEW SappFire 25), доступны только в режиме
# шаблона: поле -> имя заметки. Координатный выбор ненадёжен (после смены
# масштаба листа часть заметок перестаёт выбираться), поэтому заметки
# перечисляются через SelectAll и ищутся по имени.
FORMAT_NOTES = {
    "Материал": "Детальный элемент3",
    "Типоразмер": "Детальный элемент4",
    "Заготовка": "Детальный элемент2",
    "Лит": "Детальный элемент33",
    "Масса": "Детальный элемент1",
    "Масштаб": "Детальный элемент5",
    "п_Разраб": "Детальный элемент131",
    "п_Пров": "Детальный элемент44",
    "п_Т_контр": "Детальный элемент43",
    "п_Н_контр": "Детальный элемент42",
    "п_Утв": "Детальный элемент41",
}
# Эти заметки формата дублируют заметки документа и в выпуске гасятся:
# иначе в штамп попадает чужое обозначение из свойств шаблона (27 пт).
FORMAT_SILENT = (
    "Детальный элемент34",
    "Детальный элемент58",
    "Детальный элемент55",
    "Детальный элемент56",
)
# Заметки документа (обычный режим): поле -> (имя, кегль, полужирный).
DOC_NOTES = {
    "Обозначение": ("Детальный элемент153", 12, True),
    "Наименование": ("Детальный элемент154", 12, False),
    "Обозначение_верх": ("Детальный элемент160", 12, True),
    "Площадь": ("Детальный элемент155", 9, False),
}
LOGO_NOTE = "Детальный элемент147"
LOGO_TEXT = "SappFire"


def _try_call(obj, name, *args):
    """Член COM: метод или свойство (SolidWorks отдает по-разному)."""
    value = getattr(obj, name, None)
    if value is None:
        return None
    try:
        return call(value, *args)
    except Exception:
        return None


def _view_by_keyword(model, keywords, fallback_index):
    names = call(model.GetModelViewNames) or []
    for name in names:
        low = name.lower()
        if any(key in low for key in keywords):
            return name
    if len(names) > fallback_index:
        return names[fallback_index]
    return keywords[0]


def side_view_name(model):
    return _view_by_keyword(model, ("справа", "right"), 4)


def top_view_name(model):
    return _view_by_keyword(model, ("сверху", "top"), 5)


def edge_view_name(model, axis):
    helper = {0: side_view_name, 1: top_view_name, 2: front_view_name}[axis]
    return helper(model)


def isometric_view_name(model):
    return _view_by_keyword(model, ("изометр", "isometric"), 7)


def front_view_name(model):
    for name in call(model.GetModelViewNames) or []:
        low = name.lower()
        if "спереди" in low or "front" in low:
            return name
    return "*Спереди"


# --- заметки и шрифты ---------------------------------------------------


def _apply_format(note, pt=NOTE_PT, italic=False, bold=False, font=FONT):
    try:
        text_format = call(note.GetTextFormat)
        text_format.TypeFaceName = font
        text_format.CharHeightInPts = min(pt, MAX_PT)
        text_format.Italic = italic
        text_format.Bold = bold
        note.SetTextFormat(False, text_format)
    except Exception as exc:
        print("    предупреждение: формат заметки (%s)" % exc)


def _set_note_text(note, text, pt=NOTE_PT, italic=False, bold=False):
    try:
        note.SetText(text)
    except Exception as exc:
        print("    предупреждение: текст заметки (%s)" % exc)
        return
    _apply_format(note, pt, italic, bold)


def _add_note(drawing, text, x, y, pt=NOTE_PT, italic=False, bold=False):
    try:
        note = drawing.CreateText2(text, x, y, 0.0, 0.0035, 0.0)
    except Exception as exc:
        print("    предупреждение: заметка не создана (%s)" % exc)
        return None
    if note is None:
        print("    предупреждение: заметка не создана (%r)" % text[:40])
        return None
    _apply_format(note, pt, italic, bold)
    return note


def _all_notes(drawing):
    """Все заметки текущего режима (формат листа или документ): имя -> заметка."""
    drawing.ClearSelection2(True)
    try:
        drawing.Extension.SelectAll()
    except Exception:
        return {}
    try:
        count = int(call(drawing.SelectionManager.GetSelectedObjectCount2, -1) or 0)
    except Exception:
        return {}
    notes = {}
    for index in range(1, count + 1):
        try:
            obj = call(drawing.SelectionManager.GetSelectedObject6, index, -1)
        except Exception:
            continue
        if obj is None:
            continue
        try:
            call(obj.GetText)
            name = call(obj.GetName)
        except Exception:
            continue
        notes[name] = obj
    drawing.ClearSelection2(True)
    return notes


def _note_metrics(note):
    """Живые метрики заметки: (ширина текста, м; кегль, пт) или None.

    GetExtent в чертеже с видами отдает габариты на момент создания заметки,
    поэтому ширина считается по GetTextPoint/GetUpperRight, которые
    обновляются вместе с текстом.
    """
    point = _try_call(note, "GetTextPoint")
    upper = _try_call(note, "GetUpperRight")
    if not isinstance(point, tuple) or not isinstance(upper, tuple):
        return None
    size = _try_call(note, "GetHeightInPoints")
    if not isinstance(size, (int, float)) or size <= 0:
        size = float(NOTE_PT)
    return upper[0] - point[0], float(size)


def _note_offset(note):
    """Смещение левого верхнего угла текста относительно позиции аннотации.

    Берется до первого перемещения заметки: после сдвига GetTextPoint
    перестает обновляться.
    """
    annotation = _try_call(note, "GetAnnotation")
    if annotation is None:
        return None
    position = _try_call(annotation, "GetPosition")
    point = _try_call(note, "GetTextPoint")
    if not isinstance(position, tuple) or not isinstance(point, tuple):
        return None
    return point[0] - position[0], point[1] - position[1]


def _place_note(note, offset, left, top):
    """Поставить левый верхний угол текста заметки в (left, top)."""
    annotation = _try_call(note, "GetAnnotation")
    if annotation is None or offset is None:
        return False
    position = _try_call(annotation, "GetPosition")
    if not isinstance(position, tuple) or len(position) < 3:
        return False
    return bool(_try_call(annotation, "SetPosition2", left - offset[0],
                          top - offset[1], position[2]))


def _split_text(text):
    """Разбить текст на две строки по пробелу или дефису."""
    best = None
    for index, char in enumerate(text[:-1]):
        if char not in " -":
            continue
        left = text[:index + 1] if char == "-" else text[:index]
        left, right = left.strip(), text[index + 1:].strip()
        if not left or not right:
            continue
        delta = abs(len(left) - len(right))
        if best is None or delta < best[0]:
            best = (delta, left, right)
    return (best[1], best[2]) if best else None


def _fit_note(drawing, note, text, box, pt=NOTE_PT, pt_min=6.0, italic=False,
              bold=False):
    """Вписать текст заметки в прямоугольник листа.

    Кегль уменьшается целыми пунктами, пока текст не поместится; если не
    хватило, текст разбивается на две строки. Заметка центрируется в
    прямоугольнике.
    """
    bx0, by0, bx1, by1 = box
    width, height = bx1 - bx0, by1 - by0
    offset = _note_offset(note)
    if offset is None:
        return
    variants = [text]
    split = _split_text(text)
    if split:
        variants.append("%s\r\n%s" % split)

    last = None
    for variant in variants:
        lines = variant.count("\r\n") + 1
        size = int(pt)
        while size >= pt_min:
            _set_note_text(note, variant, pt=size, italic=italic, bold=bold)
            _rebuild(drawing)
            metrics = _note_metrics(note)
            if metrics is None:
                return
            text_width = metrics[0]
            text_height = metrics[1] * MM_PER_PT * LINE_HEIGHT * lines
            last = (text_width, text_height)
            if text_width <= width and text_height <= height:
                _place_note(note, offset, (bx0 + bx1) / 2.0 - text_width / 2.0,
                            (by0 + by1) / 2.0 + text_height / 2.0)
                _rebuild(drawing)
                return
            size -= 1

    if last is not None:
        _place_note(note, offset, (bx0 + bx1) / 2.0 - last[0] / 2.0,
                    (by0 + by1) / 2.0 + last[1] / 2.0)
        _rebuild(drawing)


def _add_note_centered(drawing, text, center_x, bottom_y, pt=NOTE_PT):
    """Заметка с центром по горизонтали и нижним краем на заданной высоте."""
    note = _add_note(drawing, text, center_x, bottom_y, pt=pt)
    if note is None:
        return None
    offset = _note_offset(note)
    _rebuild(drawing)
    metrics = _note_metrics(note)
    if offset is not None and metrics is not None:
        _place_note(note, offset, center_x - metrics[0] / 2.0,
                    bottom_y + metrics[1] * MM_PER_PT * LINE_HEIGHT)
        _rebuild(drawing)
    return note


def _stamp_cell(drawing, text, box, pt=8.0):
    if not text:
        return None
    note = _add_note(drawing, str(text), (box[0] + box[2]) / 2.0,
                     (box[1] + box[3]) / 2.0, pt=pt)
    if note is not None:
        _fit_note(drawing, note, str(text), box, pt=pt, pt_min=5.0)
    return note


def fill_stamp(drawing, values, scale_text=None, area_text=None):
    """Заполнить графы штампа и примечания листа.

    Обозначение, наименование и площадь пишутся в заметки документа, остальные
    графы — в заметки формата листа. Все заметки собираются заранее: после
    записи текста поле выбора заметки смещается.
    """
    call(drawing.EditTemplate)
    try:
        notes = _all_notes(drawing)
        targets = []
        for field, name in FORMAT_NOTES.items():
            note = notes.get(name)
            if note is None:
                print("    предупреждение: графа %s не найдена" % field)
                continue
            if field == "Масштаб":
                text = scale_text or ""
            else:
                text = str(values.get(field) or "")
            targets.append((note, text))
        for name in FORMAT_SILENT:
            note = notes.get(name)
            if note is None:
                print("    предупреждение: заметка %s не найдена" % name)
                continue
            targets.append((note, ""))
        for note, text in targets:
            _set_note_text(note, text, pt=NOTE_PT)
        developer = notes.get(FORMAT_NOTES["п_Разраб"])
        if developer is not None and values.get("п_Разраб"):
            _fit_note(drawing, developer, str(values["п_Разраб"]), DEVELOPER_BOX)
    finally:
        call(drawing.EditSheet)

    notes = _all_notes(drawing)
    for field, (name, pt, bold) in DOC_NOTES.items():
        note = notes.get(name)
        if note is None:
            print("    предупреждение: заметка %s не найдена" % field)
            continue
        text = area_text if field == "Площадь" else values.get(field)
        _set_note_text(note, str(text or ""), pt=pt, bold=bold)

    code_name, _, code_bold = DOC_NOTES["Обозначение_верх"]
    code = notes.get(code_name)
    if code is not None and values.get("Обозначение_верх"):
        _fit_note(drawing, code, str(values["Обозначение_верх"]), CODE_BOX,
                  pt=TITLE_PT, bold=code_bold)

    logo = notes.get(LOGO_NOTE)
    if logo is not None:
        _set_note_text(logo, LOGO_TEXT, pt=MAX_PT, italic=True, bold=True)

    _stamp_cell(drawing, values.get("Дата"), DATE_BOX)
    _stamp_cell(drawing, values.get("Ревизия"), REVISION_BOX)
    _stamp_cell(drawing, values.get("Дата"), REVISION_DATE_BOX)


# --- виды и масштаб -----------------------------------------------------


def _clear_template_views(drawing):
    sheet = call(drawing.GetCurrentSheet)
    for view in list(call(sheet.GetViews) or []):
        name = call(view.Name)
        drawing.ClearSelection2(True)
        if drawing.Extension.SelectByID2(name, "DRAWINGVIEW", 0, 0, 0, False, 0,
                                        _NONE, 0):
            drawing.Extension.DeleteSelection2(0)


def _set_user_text_format(drawing, preference, pt=NOTE_PT):
    try:
        text_format = _try_call(drawing.Extension, "GetUserPreferenceTextFormat",
                                preference, 0)
        text_format.TypeFaceName = FONT
        text_format.CharHeightInPts = min(pt, MAX_PT)
        drawing.Extension.SetUserPreferenceTextFormat(preference, 0, text_format)
    except Exception as exc:
        print("    предупреждение: формат текста %s (%s)" % (preference, exc))


def _set_sheet_scale(drawing, denominator):
    sheet = call(drawing.GetCurrentSheet)
    if sheet is None:
        raise SwError("не удалось получить текущий лист чертежа")
    sheet.SetProperties2(7, 12, 1, float(denominator), True, SHEET_W, SHEET_H, True)


def _sketch_picture(drawing):
    """Картинка эскиза листа (логотип): ISketchPicture или None."""
    def search(feature):
        if _try_call(feature, "GetTypeName2") == "SketchBitmap":
            return feature
        sub = _try_call(feature, "GetFirstSubFeature")
        while sub is not None:
            found = search(sub)
            if found is not None:
                return found
            sub = _try_call(sub, "GetNextSubFeature")
        return None

    feature = _try_call(drawing, "FirstFeature")
    while feature is not None:
        found = search(feature)
        if found is not None:
            return _try_call(found, "GetSpecificFeature2")
        feature = _try_call(feature, "GetNextFeature")
    return None


def _picture_size(picture):
    width = wc.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_R8, 0.0)
    height = wc.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_R8, 0.0)
    try:
        picture.GetSize(width, height)
    except Exception:
        return None
    return width.value, height.value


def place_logo(drawing, denominator):
    """Вернуть логотип в правый верхний угол листа.

    Положение и размер картинки эскиза задаются в единицах листа, которые
    умножаются на масштаб листа, поэтому размер на бумаге не зависит от
    масштаба чертежа.
    """
    picture = _sketch_picture(drawing)
    if picture is None:
        print("    предупреждение: картинка логотипа не найдена")
        return
    size = _picture_size(picture)
    if not size or size[0] <= 0:
        print("    предупреждение: размер логотипа не прочитан")
        return

    scale = 1.0 / float(denominator)
    left, right, bottom, top = LOGO_INK
    width = LOGO_WIDTH / (1.0 - left - right)
    height = width * size[1] / size[0]
    x1 = LOGO_RIGHT + right * width
    y1 = LOGO_TOP + top * height
    try:
        call(picture.SetSize, width / scale, height / scale, False)
        call(picture.SetOrigin, (x1 - width) / scale, (y1 - height) / scale)
    except Exception as exc:
        print("    предупреждение: логотип не перемещен (%s)" % exc)


def _rebuild(drawing):
    call(drawing.EditRebuild3)


def _denominator_for(needed):
    if needed >= 1.0:
        return 1
    for denominator in STANDARD_DENOMINATORS:
        if 1.0 / denominator <= needed + 1e-9:
            return denominator
    return STANDARD_DENOMINATORS[-1]


def _segments(view):
    root = view.RootDrawingComponent
    result = []
    for entity in list(call(view.GetVisibleEntities2, root, 1) or []):
        start = _try_call(entity, "GetStartVertex")
        end = _try_call(entity, "GetEndVertex")
        if start is None or end is None:
            continue
        a = _try_call(start, "GetPoint")
        b = _try_call(end, "GetPoint")
        if isinstance(a, tuple) and isinstance(b, tuple):
            result.append((entity, a, b))
    return result


def _frame(view, segments):
    """Модельные оси в плоскости чертежа: (горизонталь, вертикаль)."""
    points = [p for _, a, b in segments for p in (a, b)]
    spread = [max(p[i] for p in points) - min(p[i] for p in points) for i in range(3)]
    order = sorted(range(3), key=lambda i: -spread[i])
    outline = call(view.GetOutline)
    if not outline:
        return order[0], order[1]
    width = (outline[2] - outline[0]) - 0.0084
    height = (outline[3] - outline[1]) - 0.0084
    if width <= 0 or height <= 0:
        return order[0], order[1]
    ratio = width / height
    best = None
    for horizontal in range(3):
        for vertical in range(3):
            if horizontal == vertical or spread[vertical] < 1e-9:
                continue
            error = abs(spread[horizontal] / spread[vertical] - ratio)
            if best is None or error < best[0]:
                best = (error, horizontal, vertical)
    if best is None:
        return order[0], order[1]
    return best[1], best[2]


def _len(segment, axis):
    return abs(segment[1][axis] - segment[2][axis])


def _extents(segments, axis):
    values = [p[axis] for _, a, b in segments for p in (a, b)]
    return min(values), max(values)


def _fmt(value):
    text = ("%.2f" % value).rstrip("0").rstrip(".")
    return text.replace(".", ",")


# --- размеры ------------------------------------------------------------


def _select(sel_data, obj, view):
    if view is not None:
        try:
            if view.SelectEntity(obj, True):
                return True
        except Exception:
            pass
    try:
        sel_data.View = view
    except Exception:
        pass
    try:
        if obj.Select4(True, sel_data):
            return True
    except Exception:
        pass
    try:
        if obj.Select(True):
            return True
    except Exception:
        pass
    return False


def _dim_value(display):
    try:
        dimension = call(display.GetDimension2, 0)
        return float(call(dimension.SystemValue))
    except Exception:
        return None


def _delete_dim(drawing, display):
    try:
        dimension = call(display.GetDimension2, 0)
        name = call(dimension.FullName)
        drawing.ClearSelection2(True)
        if drawing.Extension.SelectByID2(name, "DIMENSION", 0, 0, 0, False, 0,
                                        _NONE, 0):
            drawing.Extension.DeleteSelection2(0)
            return True
    except Exception:
        pass
    return False


def _dim(drawing, sel_data, entities, x, y, view=None, expected=None, direction=None):
    """Линейный размер по выбранным объектам.

    expected — ожидаемое значение в метрах: размер, который получился
    иным (например, угловым), удаляется.
    """
    drawing.ClearSelection2(True)
    for entity in entities:
        if entity is None:
            continue
        _select(sel_data, entity, view)
    try:
        if direction:
            display = drawing.Extension.AddDimension(x, y, 0.0, direction)
        else:
            display = drawing.AddDimension2(x, y, 0.0)
    except Exception as exc:
        print("    предупреждение: размер не создан (%s)" % exc)
        return None
    if display is None:
        return None
    if expected is not None:
        value = _dim_value(display)
        if value is None or abs(value - expected) > 0.0006:
            _delete_dim(drawing, display)
            return None
    return display


# --- размеры до линий гиба ----------------------------------------------


def _sheet_point(data, point):
    """Координаты точки модели на листе по ModelToViewTransform."""
    scale = data[12]
    x = (point[0] * data[0] + point[1] * data[3] + point[2] * data[6]) * scale + data[9]
    y = (point[0] * data[1] + point[1] * data[4] + point[2] * data[7]) * scale + data[10]
    return x, y


def _measure(drawing, sel_data, first, second, x, y, view):
    """Расстояние между объектами вида: размер создается и сразу удаляется."""
    drawing.ClearSelection2(True)
    _select(sel_data, first, view)
    _select(sel_data, second, view)
    try:
        display = drawing.AddDimension2(x, y, 0.0)
    except Exception:
        return None
    if display is None:
        return None
    value = _dim_value(display)
    _delete_dim(drawing, display)
    return value


def _bend_chain_dimensions(drawing, sel_data, view, bends, fv_edges, fh_edges,
                           width_m, height_m):
    """Размеры от краев развертки до линий гиба и между ними.

    GetBendLines отдает эскизные линии развертки в собственных координатах,
    поэтому расстояния до краев измеряются временными размерами, а положение
    на листе считается по ModelToViewTransform.
    """
    if not bends or not fv_edges or not fh_edges:
        return 0
    outline = call(view.GetOutline)
    try:
        data = call(call(view.ModelToViewTransform).ArrayData)
    except Exception as exc:
        print("    предупреждение: трансформация вида (%s)" % exc)
        return 0
    if not isinstance(outline, tuple) or not isinstance(data, tuple) or len(data) < 13:
        return 0
    ox0, oy0, ox1, oy1 = outline[:4]
    mid_x, mid_y = (ox0 + ox1) / 2.0, (oy0 + oy1) / 2.0

    # ориентация: у линии гиба, параллельной краю, размер линейный,
    # у перпендикулярной — угловой (90°)
    probe = _measure(drawing, sel_data, fv_edges[0][0], bends[0], mid_x, oy0 - 0.008, view)
    if probe is not None and abs(probe - math.pi / 2.0) < 0.01:
        edges, extent = fh_edges, height_m
    elif probe is not None and 0.0005 < probe < width_m:
        edges, extent = fv_edges, width_m
    else:
        probe = _measure(drawing, sel_data, fh_edges[0][0], bends[0], mid_x, mid_y, view)
        if probe is not None and 0.0005 < probe < height_m:
            edges, extent = fh_edges, height_m
        else:
            print("    предупреждение: ориентация линий гиба не определена")
            return 0

    horizontal_chain = edges is fv_edges
    key = 0 if horizontal_chain else 1
    ends = sorted(((_sheet_point(data, edge[1]), edge) for edge in (edges[0], edges[-1])),
                  key=lambda item: item[0][key])
    (anchor_sheet, anchor), (far_sheet, far) = ends
    vector = ((far_sheet[0] - anchor_sheet[0]) / extent,
              (far_sheet[1] - anchor_sheet[1]) / extent)

    measured = []
    for bend in bends:
        value = _measure(drawing, sel_data, anchor[0], bend, mid_x, mid_y, view)
        if value is None or not (0.0 < value < extent):
            continue
        measured.append((value, bend))
    measured.sort(key=lambda item: item[0])
    positions = []
    for value, bend in measured:
        if positions and value - positions[-1][0] <= 0.005:
            continue
        positions.append((value, bend))
    if not positions:
        return 0

    chain = [anchor[0]] + [bend for _, bend in positions] + [far[0]]
    levels = [0.0] + [value for value, _ in positions] + [extent]
    created = 0
    for index in range(len(chain) - 1):
        expected = abs(levels[index + 1] - levels[index])
        middle = (levels[index] + levels[index + 1]) / 2.0
        x = anchor_sheet[0] + vector[0] * middle
        y = anchor_sheet[1] + vector[1] * middle
        if horizontal_chain:
            y = oy0 - 0.008
        else:
            x = ox1 + 0.009
        if _dim(drawing, sel_data, (chain[index], chain[index + 1]), x, y, view,
                expected=expected) is not None:
            created += 1
    return created



# --- чертёж детали ------------------------------------------------------


def _stamp_values(info):
    material = info.get("material") or ""
    thickness = info.get("thickness_text") or info.get("thickness") or ""
    material_text = " ".join(part for part in (material, thickness) if part)
    coating = info.get("coating")
    if coating:
        material_text = ("%s. Покрытие: %s" % (material_text, coating)).strip(". ")

    blank = info.get("flat_size") or ""
    bends = info.get("bends") or ""
    quantity = info.get("quantity") or ""
    second = " ".join(part for part in (material, thickness, blank, bends, quantity)
                      if part)
    name = info.get("name") or ""
    title = ("%s\n%s" % (name, second)) if name and second else (name or second)

    mass = info.get("mass_kg") or 0.0
    values = {
        "Обозначение": info.get("code") or "",
        "Обозначение_верх": info.get("code") or "",
        "Наименование": title,
        "Материал": material_text,
        "Масса": ("%.2f" % mass).replace(".", ",") if mass else "",
        "п_Разраб": info.get("developer") or DEFAULT_DEVELOPER,
        "Дата": info.get("date") or datetime.date.today().strftime("%d.%m.%y"),
        "Ревизия": info.get("revision") or DEFAULT_REVISION,
    }
    for field in ("п_Пров", "п_Т_контр", "п_Н_контр", "п_Утв"):
        value = info.get(field)
        if value:
            values[field] = value
    return values


def build_part_drawing(sw, template, info, pdf_path, model=None, close_model=True,
                       flat_size_mm=None, drawing_path=None):
    """Чертёж гибки с размерами.

    Для деталей с гибами: развертка, согнутый вид спереди, профиль, изометрия.
    Для плоских деталей: развертка, вид с торца (толщина), изометрия.
    """
    part_path = info["path"]
    owned_model = model is None
    if owned_model:
        model = sw.open(part_path, 1)
    drawing = None
    try:
        drawing = sw.new_drawing(template)
        _clear_template_views(drawing)
        _set_user_text_format(drawing, SW_DIMENSION_TEXT_FORMAT, NOTE_PT)
        _set_user_text_format(drawing, SW_BEND_NOTES_TEXT_FORMAT, NOTE_PT)

        flat = drawing.CreateFlatPatternViewFromModelView3(
            part_path, info["config"], FLAT_C[0], FLAT_C[1], 0, False, False
        )
        if flat is None:
            raise SwError("вид развертки не создан (деталь не листовая?)")
        try:
            flat.ShowSheetMetalBendNotes = True
        except Exception as exc:
            print("    предупреждение: подписи гибов (%s)" % exc)
        try:
            bend_format = call(flat.GetBendNoteTextFormat)
            bend_format.TypeFaceName = FONT
            bend_format.CharHeightInPts = NOTE_PT
            flat.SetBendNoteTextFormat(bend_format)
        except Exception:
            pass
        _rebuild(drawing)

        try:
            bends = list(call(flat.GetBendLines) or [])
        except Exception:
            bends = []
        has_bends = bool(bends)

        flat_segments = _segments(flat)
        if not flat_segments:
            raise SwError("в развертке нет видимой геометрии")
        fhax, fvax = _frame(flat, flat_segments)

        front = profile = edge = None
        if has_bends:
            front = drawing.CreateDrawViewFromModelView3(
                part_path, front_view_name(model), FRONT_C[0], FRONT_C[1], 0
            )
            profile = drawing.CreateDrawViewFromModelView3(
                part_path, side_view_name(model), PROFILE_C[0], PROFILE_C[1], 0
            )
        else:
            edge = drawing.CreateDrawViewFromModelView3(
                part_path, edge_view_name(model, fvax), FRONT_C[0], FRONT_C[1], 0
            )
        iso = drawing.CreateDrawViewFromModelView3(
            part_path, isometric_view_name(model), ISO_C[0], ISO_C[1], 0
        )
        if iso is None:
            raise SwError("изометрический вид не создан")
        _rebuild(drawing)

        fh1, fh2 = _extents(flat_segments, fhax)
        fv1, fv2 = _extents(flat_segments, fvax)
        width_mm, height_mm = (fh2 - fh1) * 1000.0, (fv2 - fv1) * 1000.0
        if flat_size_mm:
            width_mm, height_mm = flat_size_mm

        need = min(FLAT_BOX[0] / (width_mm / 1000.0), FLAT_BOX[1] / (height_mm / 1000.0))
        denominator = _denominator_for(need)
        for view, box in ((front, FRONT_BOX), (profile, PROFILE_BOX), (edge, FRONT_BOX)):
            if view is None:
                continue
            segments = _segments(view)
            if not segments:
                continue
            hax, vax = _frame(view, segments)
            h1, h2 = _extents(segments, hax)
            v1, v2 = _extents(segments, vax)
            view_need = min(box[0] / (h2 - h1), box[1] / (v2 - v1))
            denominator = max(denominator, _denominator_for(min(need, view_need)))

        iso_need = min(1.0 / denominator, ISO_TARGET_W / (max(width_mm, height_mm) / 1000.0))
        iso_denominator = _denominator_for(iso_need)

        for view in (flat, front, profile, edge):
            if view is None:
                continue
            view.UseSheetScale = False
            view.ScaleDecimal = 1.0 / denominator
        iso.UseSheetScale = False
        iso.ScaleDecimal = 1.0 / iso_denominator
        _rebuild(drawing)
        _set_sheet_scale(drawing, denominator)
        place_logo(drawing, denominator)

        try:
            call(iso.SetDisplayMode3, False, 4, False, True)
        except Exception as exc:
            print("    предупреждение: заливка изометрии (%s)" % exc)
        _rebuild(drawing)

        scale = 1.0 / denominator
        gx1 = FLAT_C[0] - (width_mm / 1000.0) * scale / 2.0
        gx2 = FLAT_C[0] + (width_mm / 1000.0) * scale / 2.0
        gy1 = FLAT_C[1] - (height_mm / 1000.0) * scale / 2.0
        gy2 = FLAT_C[1] + (height_mm / 1000.0) * scale / 2.0

        sel_data = _try_call(drawing.SelectionManager, "CreateSelectData")
        if sel_data is None:
            raise SwError("не удалось создать данные выбора")
        sel_data.View = flat

        fv_edges = [t for t in flat_segments if _len(t, fhax) < 1e-6]
        fh_edges = [t for t in flat_segments if _len(t, fvax) < 1e-6]
        if fv_edges and fh_edges:
            fv_edges.sort(key=lambda t: t[1][fhax])
            fh_edges.sort(key=lambda t: t[1][fvax])
            _dim(drawing, sel_data, (fv_edges[0][0], fv_edges[-1][0]),
                 FLAT_C[0], gy2 + 0.008, flat, expected=width_mm / 1000.0)
            _dim(drawing, sel_data, (fh_edges[0][0], fh_edges[-1][0]),
                 max(gx1 - 0.010, 0.026), FLAT_C[1], flat,
                 expected=height_mm / 1000.0)

        if has_bends:
            try:
                _bend_chain_dimensions(drawing, sel_data, flat, bends, fv_edges,
                                       fh_edges, fh2 - fh1, fv2 - fv1)
            except Exception as exc:
                print("    предупреждение: цепочка гибов (%s)" % exc)

        if front is not None:
            segments = _segments(front)
            if segments:
                hax, vax = _frame(front, segments)
                h1, h2 = _extents(segments, hax)
                v1, v2 = _extents(segments, vax)
                h_edges = [t for t in segments if _len(t, vax) < 1e-6]
                if h_edges:
                    h_edges.sort(key=lambda t: t[1][vax])
                    _dim(drawing, sel_data, (h_edges[0][0], h_edges[-1][0]),
                         FRONT_C[0] + (h2 - h1) * scale / 2.0 + 0.012, FRONT_C[1],
                         front, expected=(v2 - v1))

        thickness_mm = None
        if info.get("thickness_m"):
            thickness_mm = info["thickness_m"] * 1000.0

        if profile is not None:
            segments = _segments(profile)
            if segments:
                hax, vax = _frame(profile, segments)
                h1, h2 = _extents(segments, hax)
                v1, v2 = _extents(segments, vax)
                py1 = PROFILE_C[1] - (v2 - v1) * scale / 2.0
                py2 = PROFILE_C[1] + (v2 - v1) * scale / 2.0
                v_edges = [t for t in segments if _len(t, hax) < 1e-6]
                h_edges = [t for t in segments if _len(t, vax) < 1e-6]
                if v_edges:
                    levels = sorted({round(t[1][hax], 6) for t in v_edges})
                    left = [t for t in v_edges if abs(t[1][hax] - levels[0]) < 1e-6]
                    right = [t for t in v_edges if abs(t[1][hax] - levels[-1]) < 1e-6]
                    left.sort(key=lambda t: -_len(t, vax))
                    right.sort(key=lambda t: -_len(t, vax))
                    _dim(drawing, sel_data, (left[0][0], right[0][0]),
                         PROFILE_C[0], py1 - 0.010, profile, expected=(h2 - h1))
                if thickness_mm is None:
                    print("    предупреждение: толщина не определена — размер толщины на профиле не проставлен")
                elif h_edges:
                    pair = _thickness_pair(h_edges, hax, vax, thickness_mm)
                    if pair:
                        _dim(drawing, sel_data, pair, PROFILE_C[0], py2 + 0.010,
                             profile, expected=thickness_mm / 1000.0)
                    else:
                        _profile_thickness_edge(
                            drawing, sel_data, profile, segments, hax, vax,
                            thickness_mm, scale, h2 - h1, py2)
                        _debug_edges("profile", h_edges, hax, vax, thickness_mm)
                else:
                    _profile_thickness_edge(
                        drawing, sel_data, profile, segments, hax, vax,
                        thickness_mm, scale, h2 - h1, py2)
                    print("    предупреждение: на профиле нет рёбер для размера толщины")

        if edge is not None:
            segments = _segments(edge)
            if segments:
                hax, vax = _frame(edge, segments)
                h1, h2 = _extents(segments, hax)
                v1, v2 = _extents(segments, vax)
                h_edges = [t for t in segments if _len(t, vax) < 1e-6]
                pair = None
                if h_edges and thickness_mm:
                    pair = _thickness_pair(h_edges, hax, vax, thickness_mm)
                if pair:
                    _dim(drawing, sel_data, pair,
                         FRONT_C[0] + (h2 - h1) * scale / 2.0 + 0.008,
                         FRONT_C[1] + (v2 - v1) * scale / 2.0 + 0.009, edge,
                         expected=thickness_mm / 1000.0)
                elif thickness_mm:
                    placed = _edge_thickness_dim(
                        drawing, sel_data, edge, segments, hax, vax,
                        thickness_mm, scale, h2 - h1, v2 - v1)
                    if not placed:
                        print("    предупреждение: на виде с торца не удалось поставить размер толщины")
                        _debug_edges("edge", segments, hax, vax, thickness_mm)
                else:
                    print("    предупреждение: на виде с торца толщина не определена")

        _rebuild(drawing)
        call(drawing.GraphicsRedraw2)

        outline = call(iso.GetOutline)
        if outline:
            _add_note_centered(drawing, info["name"], ISO_C[0], outline[1] - 0.0055)

        values = _stamp_values(info)
        fill_stamp(
            drawing,
            values,
            scale_text="1:%s" % _fmt(denominator),
            area_text="Площадь поверхности, мм кв = %d" % info["area_mm2"]
            if info.get("area_mm2") else None,
        )
        _rebuild(drawing)

        sw.export_pdf(drawing, pdf_path)
        if drawing_path:
            try:
                sw.save_copy(drawing, drawing_path)
            except Exception as exc:
                print("    предупреждение: чертеж не сохранен (%s)" % exc)
        return denominator
    finally:
        if drawing is not None:
            try:
                sw.close(drawing)
            except Exception:
                pass
        if close_model and owned_model:
            sw.close(model)


def _debug_edges(label, segments, hax, vax, thickness_mm):
    if not os.environ.get("SWFAB_DEBUG_THICKNESS"):
        return
    print("    DEBUG %s: hax=%s vax=%s thickness=%.3f segments=%d"
          % (label, hax, vax, thickness_mm or 0.0, len(segments)))
    for _, a, b in segments:
        print("      a=(%.5f,%.5f,%.5f) b=(%.5f,%.5f,%.5f) dh=%.5f dv=%.5f"
              % (a[0], a[1], a[2], b[0], b[1], b[2],
                 _len((None, a, b), hax), _len((None, a, b), vax)))


def _thickness_dim_single(drawing, sel_data, view, entity, vertical,
                          thickness_mm, placement):
    x, y = placement(vertical)
    display = _dim(drawing, sel_data, (entity,), x, y, view,
                   expected=thickness_mm / 1000.0)
    return display is not None


def _profile_thickness_edge(drawing, sel_data, view, segments, hax, vax,
                            thickness_mm, scale, width_m, py2):
    found = _thickness_edge(segments, hax, vax, thickness_mm / 1000.0)
    if not found:
        return False

    def placement(vertical):
        if vertical:
            return PROFILE_C[0] + width_m * scale / 2.0 + 0.008, PROFILE_C[1]
        return PROFILE_C[0], py2 + 0.010

    return _thickness_dim_single(drawing, sel_data, view, found[0], found[1],
                                 thickness_mm, placement)


def _edge_thickness_dim(drawing, sel_data, view, segments, hax, vax,
                        thickness_mm, scale, width_m, height_m):
    found = _thickness_edge(segments, hax, vax, thickness_mm / 1000.0)
    if not found:
        return False

    def placement(vertical):
        if vertical:
            return (FRONT_C[0] + width_m * scale / 2.0 + 0.008,
                    FRONT_C[1] + height_m * scale / 2.0 + 0.009)
        return FRONT_C[0] + width_m * scale / 2.0 + 0.012, FRONT_C[1]

    return _thickness_dim_single(drawing, sel_data, view, found[0], found[1],
                                 thickness_mm, placement)


def _thickness_pair(h_edges, hax, vax, thickness_mm):
    """Пара параллельных ребер, расстояние между ними равно толщине.

    Ребра контура могут быть разбиты вершинами на несколько отрезков,
    поэтому перекрытие оценивается относительно более короткого ребра,
    а не от всей ширины вида.
    """
    ordered = sorted(h_edges, key=lambda t: t[1][vax])
    best = None
    for index, first in enumerate(ordered):
        span1 = sorted((first[1][hax], first[2][hax]))
        for second in ordered[index + 1:]:
            gap = abs(first[1][vax] - second[1][vax]) * 1000.0
            if not (thickness_mm * 0.6 < gap < thickness_mm * 1.6):
                continue
            span2 = sorted((second[1][hax], second[2][hax]))
            overlap = min(span1[1], span2[1]) - max(span1[0], span2[0])
            shortest = min(span1[1] - span1[0], span2[1] - span2[0])
            if overlap < max(0.002, 0.5 * shortest):
                continue
            top = max(first[1][vax], second[1][vax])
            if (best is None or top > best[0] + 1e-9
                    or (abs(top - best[0]) <= 1e-9 and overlap > best[1])):
                best = (top, overlap, first[0], second[0])
    return (best[2], best[3]) if best else None


def _thickness_edge(segments, hax, vax, thickness_m):
    """Ребро-срез толщины: длина вдоль одной оси вида ≈ толщине, вдоль другой 0.

    Возвращает (ребро, vertical) для самого верхнего подходящего ребра.
    """
    best = None
    for item in segments:
        entity, a, b = item
        dh, dv = _len(item, hax), _len(item, vax)
        if dv < 1e-6:
            length, vertical, level = dh, False, a[vax]
        elif dh < 1e-6:
            length, vertical, level = dv, True, a[hax]
        else:
            continue
        if not (thickness_m * 0.6 < length < thickness_m * 1.6):
            continue
        if best is None or level > best[0]:
            best = (level, entity, vertical)
    return (best[1], best[2]) if best else None



def _view_content(view, current_scale):
    """Размер модели в метрах по контуру вида (без полей ~4,2 мм)."""
    outline = call(view.GetOutline)
    if not outline:
        return None
    width = max((outline[2] - outline[0]) - 0.0084, 1e-6) / current_scale
    height = max((outline[3] - outline[1]) - 0.0084, 1e-6) / current_scale
    return width, height


def _assembly_box(model):
    """Габариты сборки по телам компонентов (м)."""
    low = [1e9, 1e9, 1e9]
    high = [-1e9, -1e9, -1e9]
    found = False
    try:
        components = call(model.GetComponents, False) or []
        for component in components:
            try:
                bodies = component.GetBodies2(0) or []
            except Exception:
                continue
            for body in bodies:
                box = body.GetBodyBox()
                if not box:
                    continue
                found = True
                for index in range(3):
                    low[index] = min(low[index], box[index])
                    high[index] = max(high[index], box[index + 3])
    except Exception:
        return None
    if not found:
        return None
    return [high[index] - low[index] for index in range(3)]


def _component_paths(model):
    paths = {}

    def walk(assembly):
        for component in call(assembly.GetComponents, False) or []:
            try:
                path = call(component.GetPathName) or ""
            except Exception:
                path = ""
            if path:
                paths[os.path.normcase(os.path.abspath(path))] = path
            try:
                children = call(component.GetChildren)
            except Exception:
                children = None
            if children:
                walk(component)

    walk(model)
    return paths


def _assembly_items(model, config):
    """Состав сборки: (наименование, количество), без материалов и толщин."""
    try:
        quantities = swmodel.component_quantities(model, config)
    except Exception:
        return []
    display = _component_paths(model)
    items = []
    for path, count in quantities.items():
        if not path.lower().endswith(".sldprt"):
            continue
        real = display.get(path, path)
        stem = os.path.splitext(os.path.basename(real))[0]
        items.append((swmodel.clean_stem(stem), count))
    items.sort(key=lambda item: item[0].lower())
    return items


def _mm_text(value_m):
    millimetres = value_m * 1000.0
    if abs(millimetres - round(millimetres)) < 0.05:
        return str(int(round(millimetres)))
    return ("%.1f" % millimetres).replace(".", ",")


def build_assembly_drawing(sw, template, assembly_path, base_name, pdf_path,
                           drawing_path=None):
    """Сборочный чертеж: изометрия сборки и разнесенный вид на одном A4."""
    model = sw.open(assembly_path, 2)
    drawing = None
    try:
        config = call(model.ConfigurationManager.ActiveConfiguration.Name) or "По умолчанию"
        try:
            exploded_count = call(model.GetExplodedViewCount2, config)
        except Exception:
            exploded_count = 0
        if not exploded_count:
            call(model.AutoExplode)

        drawing = sw.new_drawing(template)
        _clear_template_views(drawing)
        iso = isometric_view_name(model)
        assembled = drawing.CreateDrawViewFromModelView3(
            assembly_path, iso, ASSEMBLY_CENTERS[0][0], ASSEMBLY_CENTERS[0][1], 0)
        exploded = drawing.CreateDrawViewFromModelView3(
            assembly_path, iso, ASSEMBLY_CENTERS[1][0], ASSEMBLY_CENTERS[1][1], 0)
        if assembled is None or exploded is None:
            raise SwError("не удалось создать изометрические виды сборки")
        _rebuild(drawing)
        for view, show in ((assembled, False), (exploded, True)):
            try:
                view.ShowExploded(show)
            except Exception as exc:
                print("    предупреждение: ShowExploded(%s): %s" % (show, exc))
        _rebuild(drawing)

        views = (assembled, exploded)
        for view in views:
            view.UseSheetScale = False
            view.ScaleDecimal = 0.1
        _rebuild(drawing)
        sizes = [s for s in (_view_content(view, 0.1) for view in views) if s]
        if sizes:
            needed = min(ASSEMBLY_BOX[0] / max(s[0] for s in sizes),
                         ASSEMBLY_BOX[1] / max(s[1] for s in sizes))
            denominator = _denominator_for(needed)
        else:
            denominator = 5
        for view in views:
            view.ScaleDecimal = 1.0 / denominator
        _rebuild(drawing)
        _set_sheet_scale(drawing, denominator)
        place_logo(drawing, denominator)

        for view in views:
            try:
                call(view.SetDisplayMode3, False, 4, False, True)
            except Exception:
                pass
        _rebuild(drawing)
        call(drawing.GraphicsRedraw2)

        assembled_outline = call(assembled.GetOutline)
        exploded_outline = call(exploded.GetOutline)
        if assembled_outline:
            _add_note_centered(drawing, "Сборка", ASSEMBLY_CENTERS[0][0],
                               assembled_outline[1] - 0.006)
        if exploded_outline:
            _add_note_centered(drawing, "Разнесённый вид", ASSEMBLY_CENTERS[1][0],
                               exploded_outline[3] + 0.004)

        box = _assembly_box(model)
        if box and assembled_outline:
            dims = "Габариты: %s×%s×%s мм" % tuple(_mm_text(v) for v in box)
            _add_note_centered(drawing, dims, ASSEMBLY_CENTERS[0][0],
                               assembled_outline[1] - 0.012)

        items = _assembly_items(model, config)
        if items:
            _add_note(drawing, "Состав сборки:", x=0.027, y=0.122, pt=NOTE_PT)
            for index, (name, count) in enumerate(items[:7]):
                _add_note(drawing, "%s - %d шт" % (name, count), x=0.027,
                          y=0.1178 - index * 0.0042, pt=NOTE_PT)

        fill_stamp(
            drawing,
            {"Обозначение": "%s СБ" % base_name,
             "Обозначение_верх": "%s СБ" % base_name,
             "Наименование": "Сборка %s" % base_name,
             "п_Разраб": DEFAULT_DEVELOPER,
             "Дата": datetime.date.today().strftime("%d.%m.%y"),
             "Ревизия": DEFAULT_REVISION},
            scale_text="1:%s" % _fmt(denominator),
        )
        _rebuild(drawing)

        sw.export_pdf(drawing, pdf_path)
        if drawing_path:
            try:
                sw.save_copy(drawing, drawing_path)
            except Exception as exc:
                print("    предупреждение: чертеж не сохранен (%s)" % exc)
        return denominator
    finally:
        if drawing is not None:
            try:
                sw.close(drawing)
            except Exception:
                pass
        sw.close(model)
