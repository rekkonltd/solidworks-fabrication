# -*- coding: utf-8 -*-
"""Смоук-тест скилла solidworks-fabrication (run.cmd --selftest ...).

Проверки:
  A. окружение и чистые функции — без SolidWorks;
  B. очистка DXF на синтетическом файле — без SolidWorks;
  C. SolidWorks: подключение к запущенному экземпляру и (если передана
     папка пробного заказа) полный выпуск на её временной копии.

Примеры:
    run.cmd --selftest --offline
    run.cmd --selftest
    run.cmd --selftest "C:\\...\\проба" --template "D:\\...\\SappFire.DRWDOT"
"""
import argparse
import os
import py_compile
import re
import shutil
import sys
import tempfile

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

DXF_NAME_RE = re.compile(r"^\d+ шт _ .+ _ .+ _ .+\.dxf$")
PDF_PAGE_RE = re.compile(rb"/Type\s*/Page\b")


class CheckFailed(Exception):
    """Проверка не прошла."""


class Skipped(Exception):
    """Проверка пропущена (нет условий)."""


def _expect(condition, message):
    if not condition:
        raise CheckFailed(message)


# --- A. окружение и чистые функции ---------------------------------------

def check_imports():
    import importlib.metadata as md

    import ezdxf
    import pythoncom  # noqa: F401
    import win32com.client  # noqa: F401

    try:
        pywin32_version = md.version("pywin32")
    except Exception:
        pywin32_version = "?"
    return "pywin32 %s, ezdxf %s" % (pywin32_version, ezdxf.__version__)


def check_compile():
    work = tempfile.mkdtemp(prefix="swfab_selftest_pyc_")
    try:
        count = 0
        for name in sorted(os.listdir(HERE)):
            if not name.endswith(".py"):
                continue
            py_compile.compile(
                os.path.join(HERE, name),
                cfile=os.path.join(work, name + ".pyc"),
                doraise=True,
            )
            count += 1
        _expect(count >= 5, "найдено мало скриптов: %d" % count)
        return "скомпилировано файлов: %d" % count
    finally:
        shutil.rmtree(work, ignore_errors=True)


def check_naming():
    from swfab import discover, dxf_filename
    from swmodel import clean_stem, part_labels, safe_filename

    stem = "Корпус ТБ 280х70х50 ANSI304 1 mm"
    _expect(clean_stem(stem) == "Корпус ТБ 280х70х50",
            "clean_stem(%r) = %r" % (stem, clean_stem(stem)))
    _expect(part_labels(stem) == ("Корпус", "ТБ 280х70х50"),
            "part_labels = %r" % (part_labels(stem),))
    name = dxf_filename(
        {"material": "AISI 304", "thickness": "1 mm", "flat_stem": "Боксушка ТБ 70х50"},
        2,
    )
    _expect(name == "2 шт _ AISI 304 _ 1 mm _ Боксушка ТБ 70х50.dxf",
            "имя DXF: %r" % name)
    cleaned = safe_filename('a/b\\c:d*e?"f<g>h|i')
    _expect(not any(ch in cleaned for ch in '<>:"/\\|?*'),
            "safe_filename оставил запрещённый символ: %r" % cleaned)

    work = tempfile.mkdtemp(prefix="swfab_selftest_disc_")
    try:
        for item in ("b.SLDPRT", "A.sldasm", "~$lock.SLDPRT"):
            open(os.path.join(work, item), "wb").close()
        os.makedirs(os.path.join(work, "sub"))
        open(os.path.join(work, "sub", "nested.SLDPRT"), "wb").close()
        parts, assemblies = discover(work)
        got = (
            [os.path.basename(p) for p in parts],
            [os.path.basename(a) for a in assemblies],
        )
        _expect(got == (["b.SLDPRT"], ["A.sldasm"]), "discover вернул %r" % (got,))
    finally:
        shutil.rmtree(work, ignore_errors=True)
    return "имена DXF, штамп, разбор папки — по правилам"


def check_template(template_arg):
    from swfab import find_template

    try:
        return find_template(template_arg)
    except SystemExit as exc:
        raise CheckFailed(str(exc))


# --- B. очистка DXF на синтетическом файле -------------------------------

def _expect_dxf(path):
    """Независимая проверка контракта лазерного DXF."""
    import ezdxf
    from ezdxf import bbox as ezbbox

    from swdxf import CUT_LAYER

    doc = ezdxf.readfile(path)
    msp = doc.modelspace()
    entities = list(msp)
    base = os.path.basename(path)
    _expect(entities, "DXF пуст: %s" % base)
    with open(path, "rb") as handle:
        raw = handle.read()
    # ezdxf при чтении сам добавляет стандартный слой Defpoints — в самом файле его быть не должно
    _expect(b"Defpoints" not in raw, "служебный слой Defpoints в файле: %s" % base)
    layers = {layer.dxf.name for layer in doc.layers} - {"Defpoints"}
    _expect(layers == {"0", CUT_LAYER},
            "лишние слои в %s: %s" % (base, sorted(layers - {"0", CUT_LAYER})))
    for entity in entities:
        kind = entity.dxftype()
        _expect(kind in ("LWPOLYLINE", "CIRCLE"),
                "лишняя сущность %s в %s" % (kind, base))
        _expect(entity.dxf.layer == CUT_LAYER,
                "%s не на слое %s в %s" % (kind, CUT_LAYER, base))
        if kind == "LWPOLYLINE":
            _expect(bool(entity.closed), "незамкнутый контур в %s" % base)
    try:
        insunits = doc.header["$INSUNITS"]
    except Exception:
        insunits = None
    _expect(insunits == 4, "единицы не мм ($INSUNITS=%r) в %s" % (insunits, base))
    extents = ezbbox.extents(msp)
    _expect(extents.has_data, "нет геометрии в %s" % base)
    _expect(abs(extents.extmin.x) <= 0.01 and abs(extents.extmin.y) <= 0.01,
            "начало координат не в левом нижнем углу (%.2f, %.2f) в %s"
            % (extents.extmin.x, extents.extmin.y, base))
    width = round(extents.extmax.x - extents.extmin.x, 2)
    height = round(extents.extmax.y - extents.extmin.y, 2)
    _expect(width > 0 and height > 0, "нулевой габарит в %s" % base)
    return {"width": width, "height": height, "entities": len(entities)}


def check_dxf_clean():
    import ezdxf

    from swdxf import CUT_LAYER, _bulge_radii, clean_dxf

    work = tempfile.mkdtemp(prefix="swfab_selftest_dxf_")
    try:
        path = os.path.join(work, "probe.raw.dxf")
        doc = ezdxf.new("R2010")
        if "Defpoints" in doc.layers:
            doc.layers.remove("Defpoints")  # в сыром экспорте SolidWorks его нет
        doc.layers.add("BEND", color=3)
        msp = doc.modelspace()
        # контур 100x60 со скруглённым углом R10, смещён от начала координат
        msp.add_line((50, 30), (150, 30))
        msp.add_line((150, 30), (150, 80))
        msp.add_arc((140, 80), 10, 0, 90)
        msp.add_line((140, 90), (50, 90))
        msp.add_line((50, 90), (50, 30))
        # дубль первого отрезка, отверстие и текст — как в сыром экспорте
        msp.add_line((150, 30), (50, 30))
        msp.add_circle((90, 60), 6)
        msp.add_text("note", dxfattribs={"layer": "BEND", "height": 2.5}).set_placement((60, 100))
        doc.saveas(path)

        stats = clean_dxf(path)
        _expect(stats["entities"] == 2, "сущностей %d, ожидали 2" % stats["entities"])
        _expect(stats["closed"] == 2 and stats["open"] == 0,
                "замкнутых %d, незамкнутых %d (ожидали 2 и 0)"
                % (stats["closed"], stats["open"]))
        _expect((stats["width"], stats["height"]) == (100.0, 60.0),
                "габарит %sx%s, ожидали 100.0x60.0" % (stats["width"], stats["height"]))

        inspected = _expect_dxf(path)
        _expect((inspected["width"], inspected["height"]) == (100.0, 60.0),
                "после сохранения габарит %sx%s" % (inspected["width"], inspected["height"]))

        saved = ezdxf.readfile(path)
        polylines = [e for e in saved.modelspace() if e.dxftype() == "LWPOLYLINE"]
        _expect(len(polylines) == 1 and polylines[0].dxf.layer == CUT_LAYER,
                "контур не на слое %s" % CUT_LAYER)
        _expect(_bulge_radii(polylines[0]) == [10.0],
                "радиус дуги %r, ожидали [10.0]" % (_bulge_radii(polylines[0]),))
        return "2 замкнутых контура, 100x60 мм, дуга R10, слой CUT один"
    finally:
        shutil.rmtree(work, ignore_errors=True)


# --- C. SolidWorks --------------------------------------------------------

def check_sw_connect():
    import win32com.client as wc

    try:
        raw = wc.GetActiveObject("SldWorks.Application")
    except Exception as exc:
        detail = str(exc)
        args = getattr(exc, "args", None)
        if args and len(args) > 1 and isinstance(args[1], str):
            detail = args[1]
        raise CheckFailed(
            "SolidWorks не запущен (%s). Запустите SolidWorks и повторите." % detail
        )
    try:
        revision = wc.dynamic.DumbDispatch(raw._oleobj_).RevisionNumber
    except Exception as exc:
        raise CheckFailed("не удалось прочитать RevisionNumber: %s" % exc)
    return "SolidWorks %s" % revision


def check_e2e(order_folder, template, keep):
    if not order_folder:
        raise Skipped(
            'пробный заказ не передан (run.cmd --selftest "<папка с копией заказа>")'
        )
    import swfab
    from swmodel import safe_filename

    folder = os.path.abspath(order_folder)
    _expect(os.path.isdir(folder), "папка не найдена: %s" % folder)
    parts, assemblies = swfab.discover(folder)
    _expect(bool(parts or assemblies), "в папке нет файлов SLDPRT/SLDASM: %s" % folder)
    _expect(bool(template), "шаблон A4 не найден — PDF не построить")

    work = tempfile.mkdtemp(prefix="swfab_selftest_run_")
    try:
        order_copy = os.path.join(work, "order")
        os.makedirs(order_copy)
        for src in parts + assemblies:
            shutil.copy2(src, os.path.join(order_copy, os.path.basename(src)))
        out_root = os.path.join(work, "out")
        rc = swfab.run(
            order_copy,
            template=template,
            out_root=out_root,
            do_pdf=True,
            do_dxf=True,
            visible=True,
            only=None,
        )
        _expect(
            rc == 0,
            "swfab.run завершился с ошибками (код %s), см. вывод выше; "
            "если у деталей нет листового металла/развёртки (SheetMetal, FlatPattern), "
            "это неподходящий пробный заказ, а не ошибка скилла" % rc,
        )

        produced = []
        for root, dirs, files in os.walk(out_root):
            if os.path.basename(root) in (swfab.DRAWINGS_DIR_NAME, "_raw"):
                continue
            for name in files:
                produced.append(os.path.join(root, name))
        pdfs = [p for p in produced if p.lower().endswith(".pdf")]
        dxfs = [p for p in produced if p.lower().endswith(".dxf")]

        expected_pdfs = len(parts) + len(assemblies)
        _expect(len(pdfs) == expected_pdfs,
                "PDF: ожидали %d (детали + сборки), получили %d" % (expected_pdfs, len(pdfs)))
        _expect(len(dxfs) == len(parts),
                "DXF: ожидали %d (по деталям), получили %d" % (len(parts), len(dxfs)))

        pdf_names = {os.path.basename(p).lower() for p in pdfs}
        for part in parts:
            stem = os.path.splitext(os.path.basename(part))[0]
            wanted = ("%s.pdf" % safe_filename(stem)).lower()
            _expect(wanted in pdf_names, "нет PDF детали: %s" % wanted)
        for pdf in pdfs:
            size = os.path.getsize(pdf)
            with open(pdf, "rb") as handle:
                head = handle.read(5)
                handle.seek(0)
                body = handle.read()
            _expect(head == b"%PDF-", "не PDF: %s" % os.path.basename(pdf))
            _expect(size > 5000, "PDF слишком мал (%d байт): %s" % (size, os.path.basename(pdf)))
            _expect(len(PDF_PAGE_RE.findall(body)) >= 1,
                    "в PDF нет страниц: %s" % os.path.basename(pdf))

        dxf_notes = []
        for dxf_path in dxfs:
            name = os.path.basename(dxf_path)
            _expect(bool(DXF_NAME_RE.match(name)), "имя DXF не по шаблону: %s" % name)
            info = _expect_dxf(dxf_path)
            dxf_notes.append("%s %sx%s" % (name, info["width"], info["height"]))

        detail = "PDF: %d, DXF: %d (слой CUT один, контуры замкнуты, мм)" % (
            len(pdfs), len(dxfs),
        )
        if dxf_notes:
            detail += "; " + "; ".join(dxf_notes[:3])
        return detail
    finally:
        if keep:
            print("  временная папка сохранена: %s" % work, flush=True)
        else:
            shutil.rmtree(work, ignore_errors=True)


# --- запуск ---------------------------------------------------------------

def main(argv=None):
    parser = argparse.ArgumentParser(
        description="Смоук-тест скилла solidworks-fabrication."
    )
    parser.add_argument(
        "order", nargs="?",
        help="папка пробного заказа; копируется во временную папку и выпускается целиком",
    )
    parser.add_argument("--template", help="путь к шаблону A4 (.DRWDOT)")
    parser.add_argument("--offline", action="store_true", help="только проверки без SolidWorks")
    parser.add_argument("--keep", action="store_true", help="не удалять временную папку выпуска")
    args = parser.parse_args(argv)

    print("selftest solidworks-fabrication")
    results = []

    def run(label, fn):
        try:
            detail = fn()
        except Skipped as exc:
            status, detail = "SKIP", str(exc)
        except Exception as exc:
            status, detail = "FAIL", "%s: %s" % (type(exc).__name__, exc)
        else:
            status = "ok"
        print("%-4s %s: %s" % (status, label, detail), flush=True)
        results.append((label, status, detail))
        return status

    def skip(reason):
        raise Skipped(reason)

    template_holder = {}

    def template_check():
        path = check_template(args.template)
        template_holder["path"] = path
        return path

    run("модули pythoncom/win32com/ezdxf", check_imports)
    run("скрипты компилируются", check_compile)
    run("правила имён и разбор папки", check_naming)
    run("шаблон A4 найден", template_check)
    run("очистка DXF (синтетический файл)", check_dxf_clean)

    if args.offline:
        run("SolidWorks: подключение", lambda: skip("--offline"))
        run("E2E: выпуск пробного заказа", lambda: skip("--offline"))
    else:
        sw_status = run("SolidWorks: подключение", check_sw_connect)
        if sw_status != "ok":
            run("E2E: выпуск пробного заказа", lambda: skip("SolidWorks недоступен"))
        else:
            run(
                "E2E: выпуск пробного заказа",
                lambda: check_e2e(
                    args.order, template_holder.get("path") or args.template, args.keep
                ),
            )

    ok = sum(1 for _, status, _ in results if status == "ok")
    failed = sum(1 for _, status, _ in results if status == "FAIL")
    skipped = sum(1 for _, status, _ in results if status == "SKIP")
    print()
    print("Итог: %d ok, %d FAIL, %d SKIP" % (ok, failed, skipped))
    if failed:
        return 1
    if not args.offline and not args.order:
        print(
            'Совет: для полного E2E-прогона передайте копию пробного заказа: '
            'run.cmd --selftest "<папка>"'
        )
    return 0


if __name__ == "__main__":
    sys.exit(main())
