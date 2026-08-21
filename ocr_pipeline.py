import argparse
import json
import re
import shutil
import subprocess
from pathlib import Path

import cv2
import numpy as np
from rapidocr import RapidOCR


def find_executable(name, explicit=None, required=True):
    if explicit:
        path = Path(explicit)
        if path.exists():
            return str(path)
        raise FileNotFoundError(f"Executable not found: {path}")
    found = shutil.which(name)
    if found:
        return found
    if required:
        raise FileNotFoundError(f"{name} is not in PATH; install Poppler or pass --pdftoppm")
    return None


def render_pdf(pdf, pages_dir, dpi, pdftoppm=None):
    pages_dir.mkdir(parents=True, exist_ok=True)
    exe = find_executable("pdftoppm", pdftoppm, required=False)
    if exe:
        subprocess.run([exe, "-r", str(dpi), "-png", str(pdf), str(pages_dir / "page")], check=True)
        return sorted(pages_dir.glob("page-*.png"))

    # Portable fallback: pypdfium2 bundles PDFium and does not require Poppler.
    import pypdfium2 as pdfium

    document = pdfium.PdfDocument(str(pdf))
    digits = max(2, len(str(len(document))))
    scale = dpi / 72.0
    for index in range(len(document)):
        page = document[index]
        bitmap = page.render(scale=scale)
        image = bitmap.to_pil()
        image.save(pages_dir / f"page-{index + 1:0{digits}d}.png")
        bitmap.close()
        page.close()
    document.close()
    return sorted(pages_dir.glob("page-*.png"))


def run_ocr(images, ocr_dir, force=False):
    ocr_dir.mkdir(parents=True, exist_ok=True)
    engine = RapidOCR()
    for index, image in enumerate(images, 1):
        target = ocr_dir / f"{image.stem}.json"
        if target.exists() and not force:
            print(f"[{index}/{len(images)}] reuse {target.name}", flush=True)
            continue
        result = engine(str(image))
        rows = []
        if result.boxes is not None:
            rows = [
                {"box": box.tolist(), "text": text, "score": float(score)}
                for box, text, score in zip(result.boxes, result.txts, result.scores)
            ]
        target.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[{index}/{len(images)}] {image.name}: {len(rows)} items", flush=True)


def export_plain_text(ocr_dir, output):
    chunks = []
    for path in sorted(ocr_dir.glob("page-*.json")):
        items = json.loads(path.read_text(encoding="utf-8"))
        items.sort(key=lambda x: (min(p[1] for p in x["box"]), min(p[0] for p in x["box"])))
        chunks.append("\n".join(x["text"] for x in items))
    output.write_text("\n\f\n".join(chunks), encoding="utf-8")


def grouped_peaks(values, threshold):
    idx = np.where(values >= threshold)[0]
    groups = []
    for n in idx:
        n = int(n)
        if not groups or n > groups[-1][-1] + 1:
            groups.append([n])
        else:
            groups[-1].append(n)
    return [(round(sum(g) / len(g)), int(values[g].max())) for g in groups]


def detect_table(image_path):
    gray = cv2.imread(str(image_path), cv2.IMREAD_GRAYSCALE)
    bw = cv2.threshold(gray, 205, 255, cv2.THRESH_BINARY_INV)[1]
    vertical = cv2.morphologyEx(
        bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, 120))
    )
    values = (vertical > 0).sum(axis=0)
    candidates = [(x, h) for x, h in grouped_peaks(values, 250) if 100 < x < gray.shape[1] - 100]
    xs = []
    for x, height in candidates:
        if not xs or x - xs[-1][0] > 18:
            xs.append((x, height))
        elif height > xs[-1][1]:
            xs[-1] = (x, height)
    xvals = [x for x, _ in xs]
    if len(xvals) > 7:
        left, right = xvals[0], xvals[-1]
        interior = xvals[1:-1]
        chosen = []
        for q in np.linspace(left, right, 6)[1:-1]:
            candidate = min(interior, key=lambda x: abs(x - q))
            if candidate not in chosen:
                chosen.append(candidate)
        xvals = [left] + sorted(chosen) + [right]
    if len(xvals) < 2:
        xvals = [int(gray.shape[1] * 0.12), int(gray.shape[1] * 0.88)]
    edge = np.zeros(gray.shape[0], dtype=bool)
    for x in (xvals[0], xvals[-1]):
        edge |= (vertical[:, max(0, x - 3):min(vertical.shape[1], x + 4)] > 0).any(axis=1)
    yy = np.where(edge)[0]
    top, bottom = (int(yy.min()), int(yy.max())) if len(yy) else (120, gray.shape[0] - 150)
    return xvals, top, bottom, gray.shape


def column_mapping(interval_count):
    if interval_count >= 5:
        return list(range(5))
    if interval_count == 4:
        return [0, 1, 3, 4]
    if interval_count == 3:
        return [0, 2, 3]
    if interval_count == 2:
        return [1, 3]
    return [3]


def page_section(page, sections):
    for section in sections:
        if section["page_start"] <= page <= section["page_end"]:
            return section["name"]
    return "未分组"


def structure_tables(pages_dir, ocr_dir, config, output):
    ignore = set(config.get("ignore_text", []))
    threshold = float(config.get("confidence_threshold", 0.8))
    sections = config.get("sections") or [{"name": "全部内容", "title": "全部内容", "page_start": 1, "page_end": 999999}]
    page_files = sorted(pages_dir.glob("page-*.png"))
    pages = []
    for page, image_path in enumerate(page_files, 1):
        items = json.loads((ocr_dir / f"{image_path.stem}.json").read_text(encoding="utf-8"))
        xs, table_top, table_bottom, shape = detect_table(image_path)
        height, width = shape
        left, right = xs[0], xs[-1]
        intervals = max(1, len(xs) - 1)
        mapping = column_mapping(intervals)
        usable = []
        for item in items:
            text = item["text"].strip()
            if not text or text in ignore or "合同签订地" in text or "合同签署地" in text:
                continue
            box = item["box"]
            x0, x1 = min(p[0] for p in box), max(p[0] for p in box)
            y0, y1 = min(p[1] for p in box), max(p[1] for p in box)
            cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
            if cy < table_top + 3 or cy > min(table_bottom + 3, height - 150):
                continue
            if cx < left - 20 or cx > right + 20:
                continue
            if re.fullmatch(r"\d{1,3}", text) and cy > height * 0.75:
                continue
            anchor = max(left + 1, min(right - 1, x0 + 4))
            interval = max(0, min(intervals - 1, int(np.searchsorted(xs, anchor, side="right") - 1)))
            column = mapping[min(interval, len(mapping) - 1)]
            usable.append({"cy": cy, "x": x0, "column": column, "text": text, "score": float(item["score"])})
        usable.sort(key=lambda x: (x["cy"], x["x"]))
        bands = []
        for item in usable:
            if not bands or item["cy"] - bands[-1]["cy"] > 18:
                bands.append({"cy": item["cy"], "items": [item]})
            else:
                bands[-1]["items"].append(item)
                bands[-1]["cy"] = sum(x["cy"] for x in bands[-1]["items"]) / len(bands[-1]["items"])
        rows = []
        for band in bands:
            cells = [[] for _ in range(5)]
            scores = []
            for item in sorted(band["items"], key=lambda x: x["x"]):
                text = item["text"]
                if item["score"] < threshold:
                    text = "【待核对】" + text
                cells[item["column"]].append(text)
                scores.append(item["score"])
            values = [" ".join(x) for x in cells]
            if any(values):
                rows.append({"cells": values, "confidence": round(min(scores, default=1), 3)})
        pages.append({
            "page": page,
            "section": page_section(page, sections),
            "boundaries": xs,
            "table_top": table_top,
            "table_bottom": table_bottom,
            "rows": rows,
        })
    payload = {"config": config, "pages": pages}
    output.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def main():
    parser = argparse.ArgumentParser(description="Local PDF OCR and structured table extraction")
    sub = parser.add_subparsers(dest="command", required=True)
    basic = sub.add_parser("basic", help="PDF/image OCR to JSON and text")
    table = sub.add_parser("table", help="PDF OCR plus table structure JSON")
    for p in (basic, table):
        p.add_argument("--input", required=True, type=Path)
        p.add_argument("--work-dir", required=True, type=Path)
        p.add_argument("--dpi", type=int, default=240)
        p.add_argument("--pdftoppm")
        p.add_argument("--force", action="store_true")
    table.add_argument("--config", required=True, type=Path)
    args = parser.parse_args()
    pages_dir = args.work_dir / "pages"
    ocr_dir = args.work_dir / "ocr"
    images = render_pdf(args.input, pages_dir, args.dpi, args.pdftoppm)
    run_ocr(images, ocr_dir, args.force)
    export_plain_text(ocr_dir, args.work_dir / "full_text.txt")
    if args.command == "table":
        config = json.loads(args.config.read_text(encoding="utf-8"))
        config["dpi"] = args.dpi
        structure_tables(pages_dir, ocr_dir, config, args.work_dir / "structured.json")


if __name__ == "__main__":
    main()
