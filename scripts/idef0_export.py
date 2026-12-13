"""Экспорт IDEF0-диаграмм в SVG/PNG для отчётов по СТП БГУИР.

Вход – JSON-спецификация вида templates/idef0_spec.example.json.
Выход – по одному SVG/PNG на диаграмму, необязательный лист А4 с рамкой
и основной надписью, а также JSON с таблицами ICOM для переноса в content.json.

Пример:
    python scripts/idef0_export.py --spec templates/idef0_spec.example.json --out-dir intermediate/assets/idef0_example --poster

Ограничение редактора: внутренняя стрелка должна иметь один источник и один
приёмник. Ветвления поддерживаются только для внешних входов/управлений/
механизмов (одна стрелка – несколько блоков), слияния – только для внешних
выходов (несколько блоков – одна выходная стрелка).
"""
from __future__ import annotations

import argparse
import html as html_lib
import json
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import zlib
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
GENERATOR = ROOT / "tools" / "idef0_generator.html"
ICOM_COLUMNS = ["Код", "Название стрелки", "Тип", "Откуда", "Куда", "Связь"]
INPUT_ROLES = {"I", "C", "M"}
ROLE_NAMES = {"I": "вход", "C": "управление", "M": "механизм", "O": "выход"}

DUMP_TEMPLATE = """<script>
(() => {{
  const source = {spec_json};
  const out = {{}};
  source.diagrams.forEach((d, k) => {{
    const b = build(d, {{ uid: 'e' + k, fs: {font_size}, codes: {codes} }});
    out[d.id] = {{ svg: svgDoc(b), w: b.W, h: b.H, icom: icomRows(d) }};
  }});
  out.__poster = {{ svg: poster(source, {{ fs: {font_size}, codes: {codes} }}), w: 2480, h: 3508 }};
  const pre = document.createElement('pre');
  pre.id = 'idef0-dump';
  pre.textContent = JSON.stringify(out);
  document.body.appendChild(pre);
}})();
</script></body>"""


def endpoint_list(value):
    return value if isinstance(value, list) else [value]


def arrow_kind(arrow):
    frm = endpoint_list(arrow.get("from"))
    to = endpoint_list(arrow.get("to"))
    if "@" in frm:
        return "in"
    if "@" in to:
        return "out"
    return "int"


def normalize_spec(spec):
    """Убирает случайные пробелы вокруг технических идентификаторов.

    Спецификации часто правят вручную в textarea/HTML-редакторе; пробел в id
    блока или ICOM-коде почти всегда является опечаткой. Текстовые label/full
    специально не трогаем – там пробелы могут быть значимыми.
    """
    if not isinstance(spec, dict):
        return spec
    meta = spec.get("meta")
    if isinstance(meta, dict) and isinstance(meta.get("posterDiagrams"), list):
        meta["posterDiagrams"] = [x.strip() if isinstance(x, str) else x for x in meta["posterDiagrams"]]
    diagrams = spec.get("diagrams")
    for diagram in (diagrams if isinstance(diagrams, list) else []):
        if not isinstance(diagram, dict):
            continue
        for key in ("id", "node"):
            if isinstance(diagram.get(key), str):
                diagram[key] = diagram[key].strip()
        boxes = diagram.get("boxes")
        for box in (boxes if isinstance(boxes, list) else []):
            if isinstance(box, dict) and isinstance(box.get("id"), str):
                box["id"] = box["id"].strip()
        arrows = diagram.get("arrows")
        for arrow in (arrows if isinstance(arrows, list) else []):
            if not isinstance(arrow, dict):
                continue
            for key in ("code", "role"):
                if isinstance(arrow.get(key), str):
                    arrow[key] = arrow[key].strip()
            for key in ("from", "to"):
                if key not in arrow:
                    continue
                value = arrow[key]
                if isinstance(value, list):
                    arrow[key] = [x.strip() if isinstance(x, str) else x for x in value]
                elif isinstance(value, str):
                    arrow[key] = value.strip()
    return spec


def validate_spec(spec):
    """Проверяет структуру спецификации и согласованность границ декомпозиции.

    Возвращает (errors, warnings). Проверка границ работает для стандартной
    нумерации IDEF0: диаграмма A0 декомпозирует блок A0 контекстной A-0,
    диаграмма A4 – блок A4 родительской A0, диаграмма A42 – блок A42 из A4.
    """
    errors, warnings = [], []
    if not isinstance(spec, dict):
        return ["корень спецификации должен быть объектом"], []
    diagrams = spec.get("diagrams")
    if not isinstance(diagrams, list) or not diagrams:
        return ["в спецификации нужен непустой массив diagrams"], []

    meta = spec.get("meta", {})
    if meta is not None and not isinstance(meta, dict):
        errors.append("meta должен быть объектом")
        meta = {}
    poster_ids = (meta or {}).get("posterDiagrams", [])
    if poster_ids is None:
        poster_ids = []
    elif not isinstance(poster_ids, list) or any(not isinstance(x, str) for x in poster_ids):
        errors.append("meta.posterDiagrams должен быть массивом строк с id диаграмм")
        poster_ids = []

    by_id = {}
    for pos, diagram in enumerate(diagrams, 1):
        where = f"diagrams[{pos - 1}]"
        if not isinstance(diagram, dict):
            errors.append(f"{where}: диаграмма должна быть объектом")
            continue
        did = diagram.get("id")
        if not isinstance(did, str) or not did.strip():
            errors.append(f"{where}: нужен непустой строковый id")
            continue
        did = did.strip()
        if did in by_id:
            errors.append(f"{where}: повторяется id диаграммы {did!r}")
        by_id[did] = diagram

    seen_poster = set()
    for poster_id in poster_ids:
        if poster_id in seen_poster:
            warnings.append(f"meta.posterDiagrams: id {poster_id!r} повторяется")
        seen_poster.add(poster_id)
        if poster_id not in by_id:
            errors.append(f"meta.posterDiagrams: неизвестная диаграмма {poster_id!r}")

    for pos, diagram in enumerate(diagrams, 1):
        did = str(diagram.get("id", f"#{pos}")) if isinstance(diagram, dict) else f"#{pos}"
        where = f"диаграмма {did}"
        if not isinstance(diagram, dict):
            continue
        boxes = diagram.get("boxes")
        arrows = diagram.get("arrows")
        if not isinstance(boxes, list) or not boxes:
            errors.append(f"{where}: нужен непустой массив boxes")
            continue
        if not isinstance(arrows, list):
            errors.append(f"{where}: arrows должен быть массивом")
            continue

        box_ids = []
        for bpos, box in enumerate(boxes, 1):
            bw = f"{where}, boxes[{bpos - 1}]"
            if not isinstance(box, dict):
                errors.append(f"{bw}: блок должен быть объектом")
                continue
            bid = box.get("id")
            if not isinstance(bid, str) or not bid.strip():
                errors.append(f"{bw}: нужен непустой строковый id блока")
                continue
            bid = bid.strip()
            if bid in box_ids:
                errors.append(f"{where}: повторяется id блока {bid!r}")
            box_ids.append(bid)
            if not isinstance(box.get("label"), str) or not box.get("label", "").strip():
                errors.append(f"{where}, блок {bid}: нужна непустая подпись label")

        box_set = set(box_ids)
        if did == "A-0" and len(box_ids) != 1:
            warnings.append(f"{where}: контекстная диаграмма обычно содержит ровно один блок")
        if did != "A-0" and len(box_ids) > 6:
            warnings.append(f"{where}: в декомпозиции {len(box_ids)} блоков; по IDEF0 рекомендуется не более 6")

        codes = set()
        for apos, arrow in enumerate(arrows, 1):
            aw = f"{where}, arrows[{apos - 1}]"
            if not isinstance(arrow, dict):
                errors.append(f"{aw}: стрелка должна быть объектом")
                continue
            code = arrow.get("code")
            if not isinstance(code, str) or not code.strip():
                errors.append(f"{aw}: нужен непустой ICOM-код code")
                code = f"?{apos}"
            else:
                code = code.strip()
                if code in codes:
                    errors.append(f"{where}: повторяется ICOM-код {code!r}")
                codes.add(code)
            if not isinstance(arrow.get("label"), str) or not arrow.get("label", "").strip():
                errors.append(f"{aw} ({code}): нужна непустая подпись label")

            if "from" not in arrow or "to" not in arrow:
                errors.append(f"{aw} ({code}): нужны поля from и to")
                continue
            frm, to = endpoint_list(arrow["from"]), endpoint_list(arrow["to"])
            if not frm or not to:
                errors.append(f"{aw} ({code}): from/to не должны быть пустыми массивами")
                continue
            bad_endpoints = [x for x in frm + to if not isinstance(x, str) or not x.strip()]
            if bad_endpoints:
                errors.append(f"{aw} ({code}): концы стрелки должны быть строками")
                continue
            frm, to = [x.strip() for x in frm], [x.strip() for x in to]
            unknown = [x for x in frm + to if x != "@" and x not in box_set]
            if unknown:
                errors.append(f"{aw} ({code}): неизвестные блоки {', '.join(sorted(set(unknown)))}")
            if "@" in frm and "@" in to:
                errors.append(f"{aw} ({code}): стрелка не может идти от границы к границе")
                continue

            kind = arrow_kind({"from": frm, "to": to})
            role = arrow.get("role")
            if kind == "in":
                if any(x != "@" for x in frm):
                    errors.append(f"{aw} ({code}): внешняя входящая стрелка должна начинаться только на границе '@'")
                if role not in INPUT_ROLES:
                    errors.append(f"{aw} ({code}): внешняя входящая стрелка должна иметь role I, C или M")
            elif kind == "out" and any(x != "@" for x in to):
                errors.append(f"{aw} ({code}): внешняя выходная стрелка должна заканчиваться только на границе '@'")
            elif kind == "int":
                if role not in {"I", "C"}:
                    errors.append(f"{aw} ({code}): внутренняя стрелка должна иметь role I или C")
                if len(frm) != 1 or len(to) != 1:
                    errors.append(
                        f"{aw} ({code}): ветвление/слияние внутренних стрелок не поддерживается; "
                        "разбейте её на отдельные стрелки"
                    )
            if kind == "out" and role not in (None, "O"):
                warnings.append(f"{aw} ({code}): роль выходной стрелки определяется как O, поле role игнорируется")

    if errors:
        return errors, warnings

    def parent_id_for(node):
        if node == "A0":
            return "A-0"
        if re.fullmatch(r"A\d+", node or ""):
            return "A0" if len(node) == 2 else node[:-1]
        return None

    def interface_of(parent, node):
        result = defaultdict(set)
        parent_arrows = parent.get("arrows")
        for arrow in (parent_arrows if isinstance(parent_arrows, list) else []):
            if not isinstance(arrow, dict) or "from" not in arrow or "to" not in arrow:
                continue
            frm, to = endpoint_list(arrow["from"]), endpoint_list(arrow["to"])
            code = str(arrow.get("code", "")).strip()
            if not code:
                continue
            kind = arrow_kind(arrow)
            if node in to and kind in {"in", "int"}:
                result[code].add(str(arrow.get("role")))
            if node in frm:
                result[code].add("O")
        return {(code, role) for code, roles in result.items() for role in roles}

    def boundary_of(diagram):
        result = set()
        diagram_arrows = diagram.get("arrows")
        for arrow in (diagram_arrows if isinstance(diagram_arrows, list) else []):
            if not isinstance(arrow, dict) or "from" not in arrow or "to" not in arrow:
                continue
            kind = arrow_kind(arrow)
            if kind not in {"in", "out"}:
                continue
            code = str(arrow.get("code", "")).strip()
            role = "O" if kind == "out" else str(arrow.get("role"))
            if code:
                result.add((code, role))
        return result

    def fmt_pairs(pairs):
        def key(item):
            code, role = item
            return (role, code)
        return ", ".join(f"{code} ({ROLE_NAMES.get(role, role)})" for code, role in sorted(pairs, key=key))

    for diagram in diagrams:
        if not isinstance(diagram, dict):
            continue
        did = str(diagram.get("id", ""))
        if did == "A-0":
            continue
        node = str(diagram.get("node") or did)
        parent_id = parent_id_for(node)
        parent = by_id.get(parent_id or "")
        if not parent:
            warnings.append(f"диаграмма {did}: родительская диаграмма для блока {node} не найдена, согласованность границ не проверялась")
            continue
        parent_box_list = parent.get("boxes")
        parent_boxes = {str(b.get("id")) for b in (parent_box_list if isinstance(parent_box_list, list) else []) if isinstance(b, dict)}
        if node not in parent_boxes:
            errors.append(f"диаграмма {did}: блок {node} отсутствует в родительской диаграмме {parent_id}")
            continue
        expected = interface_of(parent, node)
        actual = boundary_of(diagram)
        missing, extra = expected - actual, actual - expected
        if missing or extra:
            parts = []
            if missing:
                parts.append("нет на границе декомпозиции: " + fmt_pairs(missing))
            if extra:
                parts.append("лишние на границе декомпозиции: " + fmt_pairs(extra))
            errors.append(f"диаграмма {did}: граница не согласована с блоком {node} родителя {parent_id} – " + "; ".join(parts))

    return errors, warnings


def js_json(value):
    return json.dumps(value, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")


def find_chrome(explicit=None):
    candidates = []
    if explicit:
        candidates.append(Path(explicit))
    if os.environ.get("IDEF0_CHROME"):
        candidates.append(Path(os.environ["IDEF0_CHROME"]))
    for exe in ("chrome.exe", "chrome", "msedge.exe", "msedge"):
        found = shutil.which(exe)
        if found:
            candidates.append(Path(found))
    candidates.extend(Path(p) for p in (
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ))
    for path in candidates:
        if path.is_file():
            return path
    raise RuntimeError("не найден Chrome/Edge; укажите путь через --chrome или IDEF0_CHROME")


def chrome_run(chrome, profile, *args):
    cmd = [
        str(chrome), "--headless=new", "--disable-gpu", "--hide-scrollbars",
        "--no-first-run", "--disable-extensions", f"--user-data-dir={profile}", *args,
    ]
    result = subprocess.run(cmd, capture_output=True)
    if result.returncode != 0:
        stderr = result.stderr.decode("utf-8", "replace")[-1200:]
        raise RuntimeError(f"Chrome/Edge завершился с кодом {result.returncode}: {stderr}")
    return result


def inject_spec(page_html, spec, font):
    marker = "<script>\n/* ============================ СПЕЦИФИКАЦИЯ"
    injection = (
        f"<script>window.IDEF0_SPEC={js_json(spec)};"
        f"window.IDEF0_FONT={js_json(font)};</script>\n"
    )
    if marker not in page_html:
        raise RuntimeError("в tools/idef0_generator.html не найдена точка внедрения спецификации")
    return page_html.replace(marker, injection + marker, 1)


def png_size(path):
    with path.open("rb") as fh:
        head = fh.read(24)
    if len(head) >= 24 and head[:8] == b"\x89PNG\r\n\x1a\n" and head[12:16] == b"IHDR":
        return struct.unpack(">II", head[16:24])
    return None, None


def set_png_dpi(path, dpi):
    """Прописывает pHYs в PNG без перекодирования пикселей.

    Chrome при headless-screenshot не пишет плотность. Для листа А4 это важно:
    2480×3508 px при 300 dpi даёт ровно 210×297 мм; для диаграмм python-docx
    тоже получает разумный исходный размер до масштабирования в generate.py.
    """
    data = path.read_bytes()
    signature = b"\x89PNG\r\n\x1a\n"
    if len(data) < 8 or data[:8] != signature:
        raise RuntimeError(f"{path} не является PNG")
    ppm = int(round(dpi / 0.0254))
    payload = struct.pack(">IIB", ppm, ppm, 1)

    def chunk(chunk_type, chunk_payload):
        return (struct.pack(">I", len(chunk_payload)) + chunk_type + chunk_payload +
                struct.pack(">I", zlib.crc32(chunk_type + chunk_payload) & 0xffffffff))

    phys = chunk(b"pHYs", payload)
    pos = 8
    parts = [data[:8]]
    inserted = False
    while pos + 8 <= len(data):
        length = struct.unpack(">I", data[pos:pos + 4])[0]
        chunk_type = data[pos + 4:pos + 8]
        end = pos + 12 + length
        if end > len(data):
            raise RuntimeError(f"повреждён PNG {path}")
        raw = data[pos:end]
        if chunk_type != b"pHYs":
            parts.append(raw)
        if chunk_type == b"IHDR":
            parts.append(phys)
            inserted = True
        pos = end
        if chunk_type == b"IEND":
            break
    if not inserted:
        raise RuntimeError(f"в PNG {path} не найден IHDR")
    path.write_bytes(b"".join(parts))


def safe_name(text):
    name = re.sub(r"[^0-9A-Za-z_.-]+", "_", str(text)).strip("_")
    return name or "diagram"


def write_png(chrome, profile, tmp, svg_path, png_path, width, height, scale, dpi):
    wrapper = tmp / f"{svg_path.stem}_wrap.html"
    wrapper.write_text(
        '<html><body style="margin:0;background:#fff">'
        f'<img src="{svg_path.as_uri()}" style="display:block;width:{width}px;height:{height}px">'
        "</body></html>",
        encoding="utf-8",
    )
    chrome_run(
        chrome, profile,
        f"--window-size={width},{height}",
        f"--force-device-scale-factor={scale:g}",
        f"--screenshot={png_path}",
        wrapper.as_uri(),
    )
    if not png_path.is_file() or png_path.stat().st_size == 0:
        raise RuntimeError(f"Chrome/Edge не создал PNG {png_path}")
    set_png_dpi(png_path, dpi)


def export_idef0(args):
    spec_path = args.spec.resolve()
    spec = normalize_spec(json.loads(spec_path.read_text(encoding="utf-8")))
    errors, warnings = validate_spec(spec)
    for warning in warnings:
        print("warning:", warning, file=sys.stderr)
    if errors:
        for error in errors:
            print("error:", error, file=sys.stderr)
        raise SystemExit(2)
    if args.validate_only:
        print("спецификация корректна")
        return None
    if args.out_dir is None:
        raise SystemExit("--out-dir обязателен без --validate-only")
    out_dir = args.out_dir.resolve()

    wanted = None
    if args.diagrams:
        wanted = [x.strip() for x in args.diagrams.split(",") if x.strip()]
        known = {d["id"] for d in spec["diagrams"]}
        unknown = [x for x in wanted if x not in known]
        if unknown:
            raise SystemExit("неизвестные диаграммы в --diagrams: " + ", ".join(unknown))

    chrome = find_chrome(args.chrome)
    out_dir.mkdir(parents=True, exist_ok=True)
    page_html = inject_spec(GENERATOR.read_text(encoding="utf-8"), spec, args.font)
    dump = DUMP_TEMPLATE.format(
        spec_json=js_json(spec),
        font_size=args.font_size,
        codes="true" if args.codes else "false",
    )
    page_html = page_html.replace("</body>", dump, 1)

    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td)
        profile = tmp / "chrome-profile"
        page = tmp / "idef0_dump.html"
        page.write_text(page_html, encoding="utf-8")
        result = chrome_run(chrome, profile, "--dump-dom", page.as_uri())
        dom = result.stdout.decode("utf-8", "replace")
        match = re.search(r'<pre id="idef0-dump">(.*?)</pre>', dom, re.S)
        if not match:
            raise RuntimeError("не удалось получить SVG из генератора: в DOM нет idef0-dump")
        exported = json.loads(html_lib.unescape(match.group(1)))

        prefix = safe_name(args.prefix)
        used_names = set()
        manifest = {
            "spec": str(spec_path),
            "generator": str(GENERATOR),
            "font": args.font,
            "font_size": args.font_size,
            "dpi": args.dpi,
            "codes": args.codes,
            "diagrams": [],
            "poster": None,
            "icom": f"{prefix}_icom.json",
        }
        icom_doc = {"columns": ICOM_COLUMNS, "diagrams": []}

        for diagram in spec["diagrams"]:
            did = diagram["id"]
            if wanted and did not in wanted:
                continue
            item = exported.get(did)
            if not item:
                raise RuntimeError(f"генератор не вернул диаграмму {did}")
            base = f"{prefix}_{safe_name(did)}"
            if base in used_names:
                raise RuntimeError(f"конфликт имён файлов для диаграммы {did}: {base}")
            used_names.add(base)
            svg_path = out_dir / f"{base}.svg"
            png_path = out_dir / f"{base}.png"
            svg_path.write_text(item["svg"], encoding="utf-8")
            width, height = int(item["w"]), int(item["h"])
            png_wh = None
            if not args.no_png:
                write_png(chrome, profile, tmp, svg_path, png_path, width, height, args.scale, args.dpi)
                png_wh = png_size(png_path)
            manifest["diagrams"].append({
                "id": did,
                "title": diagram.get("title", did),
                "svg": svg_path.name,
                "png": None if args.no_png else png_path.name,
                "width": width,
                "height": height,
                "png_width": png_wh[0] if png_wh else None,
                "png_height": png_wh[1] if png_wh else None,
                "icom_rows": len(item.get("icom", [])),
            })
            icom_doc["diagrams"].append({
                "id": did,
                "title": diagram.get("title", did),
                "rows": item.get("icom", []),
            })
            print("сохранено:", svg_path.name + ("" if args.no_png else "/" + png_path.name))

        if args.poster:
            item = exported.get("__poster")
            if not item:
                raise RuntimeError("генератор не вернул лист А4")
            base = f"{prefix}_poster"
            svg_path = out_dir / f"{base}.svg"
            png_path = out_dir / f"{base}.png"
            svg_path.write_text(item["svg"], encoding="utf-8")
            png_wh = None
            if not args.no_png:
                write_png(chrome, profile, tmp, svg_path, png_path, 2480, 3508, 1, args.dpi)
                png_wh = png_size(png_path)
            manifest["poster"] = {
                "svg": svg_path.name,
                "png": None if args.no_png else png_path.name,
                "width": 2480,
                "height": 3508,
                "png_width": png_wh[0] if png_wh else None,
                "png_height": png_wh[1] if png_wh else None,
                "paper": "A4 portrait, рамка 20/5 мм, основная надпись 185x55 мм",
            }
            print("сохранено:", svg_path.name + ("" if args.no_png else "/" + png_path.name))

        icom_path = out_dir / manifest["icom"]
        icom_path.write_text(json.dumps(icom_doc, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        manifest_path = out_dir / f"{prefix}_manifest.json"
        manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print("сохранено:", icom_path.name, "и", manifest_path.name)
        return manifest


def build_parser():
    parser = argparse.ArgumentParser(description="Экспорт IDEF0-диаграмм из JSON-спецификации в SVG/PNG")
    parser.add_argument("--spec", type=Path, required=True, help="JSON-спецификация IDEF0")
    parser.add_argument("--out-dir", type=Path, help="каталог для SVG/PNG/ICOM (не нужен при --validate-only)")
    parser.add_argument("--prefix", default="idef0", help="префикс имён выходных файлов (по умолчанию idef0)")
    parser.add_argument("--diagrams", help="список id через запятую, если нужны не все диаграммы")
    parser.add_argument("--validate-only", action="store_true", help="только проверить спецификацию, не запускать Chrome и не писать файлы")
    parser.add_argument("--poster", action="store_true", help="также выгрузить лист А4 с рамкой и основной надписью")
    parser.add_argument("--no-png", action="store_true", help="выгружать только SVG")
    parser.add_argument("--scale", type=float, default=2.0, help="коэффициент растрирования диаграмм (по умолчанию 2)")
    parser.add_argument("--dpi", type=int, default=300, help="плотность PNG для печати/Word (по умолчанию 300)")
    parser.add_argument("--font", default="Arial, Helvetica, sans-serif", help="шрифт подписей на диаграмме")
    parser.add_argument("--font-size", type=int, default=14, help="размер шрифта в единицах чертежа (по умолчанию 14)")
    parser.add_argument("--codes", action="store_true", help="добавлять ICOM-коды в подписи стрелок")
    parser.add_argument("--chrome", type=Path, help="путь к chrome.exe/msedge.exe, если не найден автоматически")
    return parser


def main(argv=None):
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    args = build_parser().parse_args(argv)
    if args.scale <= 0:
        raise SystemExit("--scale должен быть положительным")
    if not 50 <= args.dpi <= 1200:
        raise SystemExit("--dpi должен быть в диапазоне 50..1200")
    if not 8 <= args.font_size <= 24:
        raise SystemExit("--font-size должен быть в диапазоне 8..24")
    try:
        export_idef0(args)
    except (OSError, json.JSONDecodeError, RuntimeError) as exc:
        print("error:", exc, file=sys.stderr)
        raise SystemExit(1) from exc


if __name__ == "__main__":
    main()
