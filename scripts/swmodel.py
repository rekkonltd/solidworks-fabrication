# -*- coding: utf-8 -*-
"""Информация о моделях и правила именования файлов."""
import os
import re

from swcom import byref_bstr, call

MATERIAL_SUFFIX_RE = re.compile(
    r"\s+(?:ANSI|AISI|ГОСТ)\s*[\w.-]+\s*$", re.IGNORECASE
)
THICKNESS_SUFFIX_RE = re.compile(
    r"\s+\d+(?:[.,]\d+)?\s*(?:mm|мм)\s*$", re.IGNORECASE
)
DESIGNATION_RE = re.compile(
    r"^([A-Za-zА-Яа-яЁё0-9][A-Za-zА-Яа-яЁё0-9._-]{0,23}\d[A-Za-zА-Яа-яЁё0-9._-]*)\s+(.+)$"
)
SPEC_TAIL_RE = re.compile(
    r"(?:\s+\d+(?:[.,]\d+)?\s*(?:мм|mm)\b|\s*\(|\s+-\s*\d)", re.IGNORECASE
)
INVALID_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def safe_filename(text):
    return INVALID_FILENAME_RE.sub("_", text).strip().rstrip(".")


def clean_stem(stem):
    """'Корпус ТБ 280х70х50 ANSI304 1 mm' -> 'Корпус ТБ 280х70х50'."""
    value = stem.strip()
    while True:
        new = MATERIAL_SUFFIX_RE.sub("", value)
        new = THICKNESS_SUFFIX_RE.sub("", new)
        if new == value:
            break
        value = new
    return value.strip()


def part_labels(stem):
    """Вернуть (наименование, обозначение) для штампа.

    'Корпус ТБ 280х70х50 ANSI304 1 mm' -> ('Корпус', 'ТБ 280х70х50')
    'КЭ01.00.002 Рама основная 2 мм СТ3 (5 гибов R=2.6) - 1486,71х1017,85'
        -> ('Рама основная', 'КЭ01.00.002')
    """
    cleaned = clean_stem(stem)
    marker = " ТБ "
    index = cleaned.find(marker)
    if index > 0:
        name = cleaned[:index].strip()
        code = cleaned[index + 1:].strip()
        if name and code:
            return name, code

    match = DESIGNATION_RE.match(cleaned)
    if match:
        code, rest = match.group(1), match.group(2)
        name = SPEC_TAIL_RE.split(rest, 1)[0].strip(" -,.;")
        if name:
            return name, code
    return cleaned, cleaned


def short_name(value, material):
    """Убрать из наименования хвост маски файла: материал, развертку, гибы.

    'Корпус камина СТ3 1,5 мм 840х667 2G 1123575 мм² 1 шт' -> 'Корпус камина'
    """
    if not value or not material:
        return value
    index = value.find(material)
    return value[:index].strip() if index > 0 else value


def format_thickness(value_m):
    """Толщина из метров в '1 mm' / '1.5 mm'."""
    if value_m is None:
        return None
    millimetres = value_m * 1000.0
    if abs(millimetres - round(millimetres)) < 0.01:
        return "%d mm" % int(round(millimetres))
    return ("%.2f" % millimetres).rstrip("0").rstrip(".") + " mm"


def thickness_from_name(stem):
    match = re.search(r"(\d+(?:[.,]\d+)?)\s*(?:mm|мм)", stem, re.IGNORECASE)
    if not match:
        return None
    return float(match.group(1).replace(",", "."))


def read_thickness_m(part):
    """Толщина листового металла из определения SheetMetal, в метрах."""
    features = call(part.FeatureManager.GetFeatures, True) or []
    for feature in features:
        try:
            type_name = call(feature.GetTypeName2)
        except Exception:
            continue
        if type_name not in ("SheetMetal", "SMBaseFlange", "SheetMetalFeature"):
            continue
        try:
            definition = feature.GetDefinition
            thickness = call(definition.Thickness)
            if thickness:
                return float(thickness)
        except Exception:
            continue
    return None


def read_material(part, config):
    try:
        buffer = byref_bstr()
        value = part.GetMaterialPropertyName2(config, buffer)
        return (value or "").strip()
    except Exception:
        return ""


def read_custom_info(part, field):
    """Пользовательское свойство детали (без конфигурации)."""
    try:
        return (part.GetCustomInfoValue("", field) or "").strip()
    except Exception:
        return ""


def read_surface_area_mm2(part):
    try:
        props = call(part.Extension.CreateMassProperty)
        return int(round(call(props.SurfaceArea) * 1e6))
    except Exception:
        return 0


def read_mass_kg(part):
    try:
        props = call(part.Extension.CreateMassProperty)
        return round(float(call(props.Mass)), 2)
    except Exception:
        return 0.0


def active_config(model, fallback="По умолчанию"):
    try:
        return call(model.ConfigurationManager.ActiveConfiguration.Name) or fallback
    except Exception:
        return fallback


def part_info(part):
    stem = os.path.splitext(os.path.basename(call(part.GetPathName)))[0]
    config = active_config(part)
    material = read_material(part, config)
    thickness_m = read_thickness_m(part)
    thickness = format_thickness(thickness_m)
    if not thickness:
        number = thickness_from_name(stem)
        if number is not None:
            thickness = ("%d" % number if number == int(number) else str(number)) + " mm"
    name, code = part_labels(stem)
    code_prop = read_custom_info(part, "Обозначение")
    name_prop = read_custom_info(part, "Наименование")
    material_prop = read_custom_info(part, "Материал")
    if code_prop:
        code = code_prop
    if name_prop:
        name = name_prop
    name = short_name(name, material_prop or material)
    return {
        "path": call(part.GetPathName),
        "stem": stem,
        "config": config,
        "material": material_prop or material,
        "sw_material": material,
        "thickness_m": thickness_m,
        "thickness": thickness,
        "thickness_text": read_custom_info(part, "Толщина") or thickness,
        "name": name,
        "code": code,
        "flat_stem": clean_stem(stem),
        "area_mm2": read_surface_area_mm2(part),
        "mass_kg": read_mass_kg(part),
        "coating": read_custom_info(part, "Покрытие"),
        "flat_size": read_custom_info(part, "Развертка"),
        "bends": read_custom_info(part, "Гибы"),
        "quantity": read_custom_info(part, "Количество"),
    }


def _walk_components(assembly, config, counter):
    for component in call(assembly.GetComponents, False) or []:
        try:
            path = call(component.GetPathName)
        except Exception:
            path = ""
        if path:
            key = os.path.normcase(os.path.abspath(path))
            counter[key] = counter.get(key, 0) + 1
        try:
            children = call(component.GetChildren)
        except Exception:
            children = None
        if children:
            _walk_components(component, config, counter)


def component_quantities(assembly, config):
    """Пути компонентов -> количество вхождений (рекурсивно)."""
    counter = {}
    _walk_components(assembly, config, counter)
    return counter
