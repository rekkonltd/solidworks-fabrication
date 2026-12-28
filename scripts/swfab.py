# -*- coding: utf-8 -*-
"""Пакетная подготовка чертежей и DXF из папки заказа SolidWorks.

Пример:
    python swfab.py "C:\\...\\ТБ 300х80"
    python swfab.py "C:\\...\\ТБ 300х80" --dxf-only
"""
import argparse
import glob
import os
import re
import sys

from swcom import DOC_ASSEMBLY, DOC_PART, SolidWorks
from swdrawing import build_assembly_drawing, build_part_drawing
from swdxf import export_dxf
from swmodel import (
    active_config,
    clean_stem,
    component_quantities,
    part_info,
    safe_filename,
)

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

DEFAULT_TEMPLATE_NAME = "NEW SappFire 25.DRWDOT"
OUTPUT_DIR_NAME = "Выпуск"
DRAWINGS_DIR_NAME = "Чертежи"


def find_template(explicit=None):
    if explicit:
        if not os.path.exists(explicit):
            raise SystemExit("Шаблон не найден: %s" % explicit)
        return explicit
    roots = [
        os.path.join(os.environ.get("PROGRAMDATA", r"C:\ProgramData"), "SOLIDWORKS"),
        os.path.join(os.environ.get("APPDATA", ""), "SolidWorks"),
    ]
    matches = []
    for root in roots:
        matches.extend(
            glob.glob(os.path.join(root, "SOLIDWORKS *", "templates", DEFAULT_TEMPLATE_NAME))
        )
        matches.extend(
            glob.glob(os.path.join(root, "*", "templates", DEFAULT_TEMPLATE_NAME))
        )
    if not matches:
        raise SystemExit(
            "Не найден шаблон %s. Укажите его через --template." % DEFAULT_TEMPLATE_NAME
        )
    matches.sort(reverse=True)
    return matches[0]


def discover(folder):
    parts, assemblies = [], []
    for name in os.listdir(folder):
        if name.startswith("~$"):
            continue
        path = os.path.join(folder, name)
        if not os.path.isfile(path):
            continue
        low = name.lower()
        if low.endswith(".sldprt"):
            parts.append(path)
        elif low.endswith(".sldasm"):
            assemblies.append(path)
    return sorted(parts, key=str.lower), sorted(assemblies, key=str.lower)


def gather_quantities(sw, assemblies):
    totals = {}
    for path in assemblies:
        model = None
        try:
            model = sw.open(path, DOC_ASSEMBLY)
            config = active_config(model)
            counts = component_quantities(model, config)
            for key, value in counts.items():
                totals[key] = totals.get(key, 0) + value
            print("  %-50s компонентов: %d" % (os.path.basename(path), sum(counts.values())))
        except Exception as exc:
            print("  предупреждение: не удалось посчитать компоненты %s: %s" % (path, exc))
        finally:
            if model is not None:
                sw.close(model)
    return totals


def assembly_base_name(assembly_path, folder):
    stem = os.path.splitext(os.path.basename(assembly_path))[0]
    if "ТБ" in stem:
        cleaned = clean_stem(stem)
        cleaned = re.sub(r"\s*Полная сборка\s*$", "", cleaned, flags=re.IGNORECASE).strip()
        if cleaned:
            return cleaned
    return os.path.basename(os.path.normpath(folder))


def dxf_filename(info, quantity):
    material = info["material"] or "материал"
    thickness = info["thickness"] or "?"
    stem = safe_filename(info["flat_stem"])
    return safe_filename(
        "%d шт _ %s _ %s _ %s.dxf" % (quantity, material, thickness, stem)
    )


def run(folder, template=None, out_root=None, do_pdf=True, do_dxf=True,
        visible=True, only=None):
    folder = os.path.abspath(folder)
    if not os.path.isdir(folder):
        raise SystemExit("Папка не найдена: %s" % folder)

    parts, assemblies = discover(folder)
    if only:
        mask = re.compile(only, re.IGNORECASE)
        parts = [p for p in parts if mask.search(os.path.basename(p))]
        assemblies = [a for a in assemblies if mask.search(os.path.basename(a))]
    if not parts and not assemblies:
        raise SystemExit("В папке нет файлов SLDPRT/SLDASM: %s" % folder)

    template_path = find_template(template) if do_pdf else None
    output_root = out_root or os.path.join(folder, OUTPUT_DIR_NAME)
    # PDF и DXF складываются в одну папку выпуска, без подпапок.
    pdf_dir = output_root
    dxf_dir = output_root
    raw_dir = os.path.join(output_root, "_raw")
    # Резерв: сами чертежи SolidWorks, из которых получены PDF.
    drawings_dir = os.path.join(output_root, DRAWINGS_DIR_NAME)
    os.makedirs(output_root, exist_ok=True)
    if do_pdf:
        os.makedirs(drawings_dir, exist_ok=True)
    if do_dxf:
        os.makedirs(raw_dir, exist_ok=True)

    print("Папка заказа : %s" % folder)
    print("Деталей      : %d" % len(parts))
    print("Сборок       : %d" % len(assemblies))
    if template_path:
        print("Шаблон A4    : %s" % template_path)
    print("Выпуск       : %s" % output_root)
    print()

    sw = SolidWorks(visible=visible)
    print("SolidWorks %s" % sw.revision)
    print()

    quantities = {}
    if assemblies:
        print("Подсчет деталей по сборке...")
        quantities = gather_quantities(sw, assemblies)
        print()

    produced, failures = [], []

    try:
        if parts and (do_pdf or do_dxf):
            print("Детали:")
            for part_path in parts:
                stem = os.path.splitext(os.path.basename(part_path))[0]
                key = os.path.normcase(os.path.abspath(part_path))
                quantity = quantities.get(key, 0)
                if not quantity:
                    quantity = 1
                    print("  ! %s: нет в сборке, принято 1 шт" % stem)
                model = None
                try:
                    model = sw.open(part_path, DOC_PART)
                    info = part_info(model)
                    if info["thickness"] is None:
                        print("  ! %s: толщина не определена" % stem)
                    if not info["material"]:
                        print("  ! %s: материал не задан в модели" % stem)

                    flat_size = None
                    if do_dxf:
                        try:
                            name = dxf_filename(info, quantity)
                            target = os.path.join(dxf_dir, name)
                            raw = os.path.join(raw_dir, safe_filename(stem) + ".raw.dxf")
                            stats = export_dxf(model, part_path, target, raw)
                            flat_size = (stats["width"], stats["height"])
                            produced.append(target)
                            print(
                                "  DXF  %-55s %sx%s мм, контуров: %d"
                                % (name, stats["width"], stats["height"],
                                   stats["closed"] + stats["open"])
                            )
                        except Exception as exc:
                            failures.append((stem + " (DXF)", str(exc)))
                            print("  ОШИБКА DXF %s: %s" % (stem, exc))

                    if do_pdf:
                        pdf_path = os.path.join(pdf_dir, "%s.pdf" % safe_filename(stem))
                        drawing_path = os.path.join(
                            drawings_dir, "%s.SLDDRW" % safe_filename(stem)
                        )
                        denominator = build_part_drawing(
                            sw, template_path, info, pdf_path, model=model,
                            flat_size_mm=flat_size, drawing_path=drawing_path,
                        )
                        produced.append(pdf_path)
                        if os.path.exists(drawing_path):
                            produced.append(drawing_path)
                        print("  PDF  %-55s 1:%s" % (os.path.basename(pdf_path), denominator))
                except Exception as exc:
                    failures.append((stem, str(exc)))
                    print("  ОШИБКА %s: %s" % (stem, exc))
                finally:
                    if model is not None:
                        sw.close(model)
            print()

        if assemblies and do_pdf:
            print("Сборки:")
            for asm_path in assemblies:
                stem = os.path.splitext(os.path.basename(asm_path))[0]
                try:
                    base = assembly_base_name(asm_path, folder)
                    pdf_path = os.path.join(pdf_dir, "%s_сборка.pdf" % safe_filename(base))
                    drawing_path = os.path.join(
                        drawings_dir, "%s_сборка.SLDDRW" % safe_filename(base)
                    )
                    denominator = build_assembly_drawing(
                        sw, template_path, asm_path, base, pdf_path,
                        drawing_path=drawing_path,
                    )
                    produced.append(pdf_path)
                    if os.path.exists(drawing_path):
                        produced.append(drawing_path)
                    print("  PDF  %-55s 1:%s" % (os.path.basename(pdf_path), denominator))
                except Exception as exc:
                    failures.append((stem, str(exc)))
                    print("  ОШИБКА %s: %s" % (stem, exc))
            print()
    finally:
        sw.close_all()
        if do_dxf:
            try:
                if os.path.isdir(raw_dir) and not os.listdir(raw_dir):
                    os.rmdir(raw_dir)
            except OSError:
                pass

    print("Готово. Файлов: %d, ошибок: %d" % (len(produced), len(failures)))
    if failures:
        for name, message in failures:
            print("  - %s: %s" % (name, message))
        return 1
    return 0


def main():
    parser = argparse.ArgumentParser(
        description="Чертежи A4 (гибка, сборка) и DXF для лазерной резки из папки SolidWorks."
    )
    parser.add_argument("folder", help="папка заказа с SLDPRT/SLDASM")
    parser.add_argument("--template", help="путь к шаблону A4 (.DRWDOT)")
    parser.add_argument("--out", help="корневая папка результата (по умолчанию <заказ>/Выпуск)")
    parser.add_argument("--pdf-only", action="store_true", help="только PDF")
    parser.add_argument("--dxf-only", action="store_true", help="только DXF")
    parser.add_argument("--hidden", action="store_true", help="запустить SolidWorks невидимым")
    parser.add_argument("--only", help="регулярное выражение для отбора файлов")
    args = parser.parse_args()

    if args.pdf_only and args.dxf_only:
        parser.error("нельзя одновременно --pdf-only и --dxf-only")

    sys.exit(
        run(
            args.folder,
            template=args.template,
            out_root=args.out,
            do_pdf=not args.dxf_only,
            do_dxf=not args.pdf_only,
            visible=not args.hidden,
            only=args.only,
        )
    )


if __name__ == "__main__":
    main()
