# -*- coding: utf-8 -*-
"""
OCR Worker cô lập cho CAPTCHA Hóa đơn điện tử (hoadondientu.gdt.gov.vn).

Kiến trúc học hỏi từ TAX_HELPER:
- Sử dụng model mã nguồn mở ddddocr (common_old.onnx + charset_old.json) trong ocr_assets/.
- Hỗ trợ chuyển đổi CAPTCHA SVG sang ảnh raster bằng Pillow + numpy thuần (không cần Cairo DLL).
- Cô lập suy luận OCR vào một subprocess riêng (OcrWorkerClient) qua JSON-lines stdin/stdout
  để tránh tràn RAM/crash giao diện chính và hỗ trợ tự khởi động lại khi timeout/lỗi.
"""

import base64
import io
import json
import math
import os
import re
import subprocess
import sys
import threading
import xml.etree.ElementTree as ET
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
from PIL import Image, ImageDraw

try:
    import onnxruntime as ort
except ImportError:
    ort = None


DEFAULT_ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ocr_assets")


def _parse_float_tokens(text: str) -> List[float]:
    return [float(x) for x in re.findall(r"[-+]?(?:\d*\.\d+|\d+)(?:[eE][-+]?\d+)?", text or "")]


def _cubic_bezier(p0: Tuple[float, float], p1: Tuple[float, float], p2: Tuple[float, float], p3: Tuple[float, float], steps: int = 10) -> List[Tuple[float, float]]:
    pts: List[Tuple[float, float]] = []
    for i in range(1, steps + 1):
        t = i / steps
        mt = 1.0 - t
        x = (mt ** 3) * p0[0] + 3 * (mt ** 2) * t * p1[0] + 3 * mt * (t ** 2) * p2[0] + (t ** 3) * p3[0]
        y = (mt ** 3) * p0[1] + 3 * (mt ** 2) * t * p1[1] + 3 * mt * (t ** 2) * p2[1] + (t ** 3) * p3[1]
        pts.append((x, y))
    return pts


def _quad_bezier(p0: Tuple[float, float], p1: Tuple[float, float], p2: Tuple[float, float], steps: int = 8) -> List[Tuple[float, float]]:
    pts: List[Tuple[float, float]] = []
    for i in range(1, steps + 1):
        t = i / steps
        mt = 1.0 - t
        x = (mt ** 2) * p0[0] + 2 * mt * t * p1[0] + (t ** 2) * p2[0]
        y = (mt ** 2) * p0[1] + 2 * mt * t * p1[1] + (t ** 2) * p2[1]
        pts.append((x, y))
    return pts


def _parse_svg_path(d: str) -> List[List[Tuple[float, float]]]:
    """Phân tích thuộc tính d của thẻ <path> thành danh sách các polyline."""
    tokens = re.findall(r"[MmLlHhVvCcSsQqTtZz]|[-+]?(?:\d*\.\d+|\d+)(?:[eE][-+]?\d+)?", d or "")
    subpaths: List[List[Tuple[float, float]]] = []
    current: List[Tuple[float, float]] = []
    pos = (0.0, 0.0)
    start = (0.0, 0.0)
    last_ctrl: Optional[Tuple[float, float]] = None
    last_cmd = ""
    idx = 0
    cmd = ""

    def next_num() -> float:
        nonlocal idx
        val = float(tokens[idx])
        idx += 1
        return val

    while idx < len(tokens):
        tok = tokens[idx]
        if re.match(r"^[MmLlHhVvCcSsQqTtZz]$", tok):
            cmd = tok
            idx += 1
        elif not cmd:
            break

        if cmd in ("M", "m"):
            if current:
                subpaths.append(current)
                current = []
            x, y = next_num(), next_num()
            if cmd == "m":
                x += pos[0]
                y += pos[1]
            pos = (x, y)
            start = pos
            current.append(pos)
            cmd = "L" if cmd == "M" else "l"
            last_ctrl = None
        elif cmd in ("L", "l"):
            x, y = next_num(), next_num()
            if cmd == "l":
                x += pos[0]
                y += pos[1]
            pos = (x, y)
            current.append(pos)
            last_ctrl = None
        elif cmd in ("H", "h"):
            x = next_num()
            if cmd == "h":
                x += pos[0]
            pos = (x, pos[1])
            current.append(pos)
            last_ctrl = None
        elif cmd in ("V", "v"):
            y = next_num()
            if cmd == "v":
                y += pos[1]
            pos = (pos[0], y)
            current.append(pos)
            last_ctrl = None
        elif cmd in ("C", "c"):
            x1, y1, x2, y2, x, y = next_num(), next_num(), next_num(), next_num(), next_num(), next_num()
            if cmd == "c":
                x1 += pos[0]; y1 += pos[1]
                x2 += pos[0]; y2 += pos[1]
                x += pos[0]; y += pos[1]
            pts = _cubic_bezier(pos, (x1, y1), (x2, y2), (x, y))
            current.extend(pts)
            last_ctrl = (x2, y2)
            pos = (x, y)
        elif cmd in ("S", "s"):
            if last_cmd in ("C", "c", "S", "s") and last_ctrl is not None:
                x1 = 2 * pos[0] - last_ctrl[0]
                y1 = 2 * pos[1] - last_ctrl[1]
            else:
                x1, y1 = pos
            x2, y2, x, y = next_num(), next_num(), next_num(), next_num()
            if cmd == "s":
                x2 += pos[0]; y2 += pos[1]
                x += pos[0]; y += pos[1]
            pts = _cubic_bezier(pos, (x1, y1), (x2, y2), (x, y))
            current.extend(pts)
            last_ctrl = (x2, y2)
            pos = (x, y)
        elif cmd in ("Q", "q"):
            x1, y1, x, y = next_num(), next_num(), next_num(), next_num()
            if cmd == "q":
                x1 += pos[0]; y1 += pos[1]
                x += pos[0]; y += pos[1]
            pts = _quad_bezier(pos, (x1, y1), (x, y))
            current.extend(pts)
            last_ctrl = (x1, y1)
            pos = (x, y)
        elif cmd in ("T", "t"):
            if last_cmd in ("Q", "q", "T", "t") and last_ctrl is not None:
                x1 = 2 * pos[0] - last_ctrl[0]
                y1 = 2 * pos[1] - last_ctrl[1]
            else:
                x1, y1 = pos
            x, y = next_num(), next_num()
            if cmd == "t":
                x += pos[0]; y += pos[1]
            pts = _quad_bezier(pos, (x1, y1), (x, y))
            current.extend(pts)
            last_ctrl = (x1, y1)
            pos = (x, y)
        elif cmd in ("Z", "z"):
            if current and pos != start:
                current.append(start)
            pos = start
            if current:
                subpaths.append(current)
                current = []
            last_ctrl = None
            cmd = ""
        else:
            break
        last_cmd = cmd

    if current:
        subpaths.append(current)
    return subpaths


def svg_to_pil_image(svg_text: str, scale: int = 2) -> Image.Image:
    """Chuyển chuỗi SVG CAPTCHA sang ảnh PIL RGB bằng Pillow thuần (không cần Cairo)."""
    root = ET.fromstring(svg_text.strip())
    w_str = root.attrib.get("width", "200")
    h_str = root.attrib.get("height", "40")
    vb = root.attrib.get("viewBox", "")

    def _num(s: str, default: float) -> float:
        m = re.search(r"[\d.]+", str(s))
        return float(m.group(0)) if m else default

    width = _num(w_str, 200.0)
    height = _num(h_str, 40.0)
    ox, oy = 0.0, 0.0
    if vb:
        nums = _parse_float_tokens(vb)
        if len(nums) == 4:
            ox, oy, vw, vh = nums
            if not root.attrib.get("width"):
                width = vw
            if not root.attrib.get("height"):
                height = vh

    img_w = max(16, int(math.ceil(width * scale)))
    img_h = max(16, int(math.ceil(height * scale)))
    img = Image.new("RGB", (img_w, img_h), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    def _tx(pt: Tuple[float, float]) -> Tuple[float, float]:
        return ((pt[0] - ox) * scale, (pt[1] - oy) * scale)

    for elem in root.iter():
        tag = elem.tag.split("}")[-1].lower()
        fill_attr = (elem.attrib.get("fill") or "").strip().lower()
        stroke_attr = (elem.attrib.get("stroke") or "").strip().lower()

        if tag == "path":
            d = elem.attrib.get("d", "")
            subpaths = _parse_svg_path(d)
            # Bỏ qua đường nhiễu nền quá mảnh nếu chỉ là stroke màu nhạt không fill
            is_noise = (fill_attr == "none" and stroke_attr in ("#ccc", "#ddd", "#eee", "gray", "grey"))
            if is_noise:
                continue
            for pts in subpaths:
                if len(pts) < 2:
                    continue
                spts = [_tx(p) for p in pts]
                if fill_attr and fill_attr != "none":
                    draw.polygon(spts, fill=(0, 0, 0))
                if (stroke_attr and stroke_attr != "none") or not fill_attr:
                    sw = max(1, int(round(_num(elem.attrib.get("stroke-width", "1.5"), 1.5) * scale)))
                    draw.line(spts, fill=(0, 0, 0), width=sw)
        elif tag == "line":
            x1 = _num(elem.attrib.get("x1", "0"), 0.0)
            y1 = _num(elem.attrib.get("y1", "0"), 0.0)
            x2 = _num(elem.attrib.get("x2", "0"), 0.0)
            y2 = _num(elem.attrib.get("y2", "0"), 0.0)
            sw = max(1, int(round(_num(elem.attrib.get("stroke-width", "1"), 1.0) * scale)))
            draw.line([_tx((x1, y1)), _tx((x2, y2))], fill=(60, 60, 60), width=sw)
        elif tag == "rect":
            if fill_attr in ("#fff", "#ffffff", "white", "none"):
                continue
            x = _num(elem.attrib.get("x", "0"), 0.0)
            y = _num(elem.attrib.get("y", "0"), 0.0)
            rw = _num(elem.attrib.get("width", "0"), 0.0)
            rh = _num(elem.attrib.get("height", "0"), 0.0)
            draw.rectangle([_tx((x, y)), _tx((x + rw, y + rh))], outline=(0, 0, 0))

    return img


class OcrEngine:
    """Bộ giải CAPTCHA sử dụng model common_old.onnx + charset_old.json."""

    def __init__(self, assets_dir: str = DEFAULT_ASSETS_DIR):
        self.assets_dir = assets_dir
        self.model_path = os.path.join(assets_dir, "common_old.onnx")
        self.charset_path = os.path.join(assets_dir, "charset_old.json")
        if not os.path.exists(self.model_path) or not os.path.exists(self.charset_path):
            raise FileNotFoundError(f"Thiếu file model OCR trong {assets_dir}")

        with open(self.charset_path, "r", encoding="utf-8") as f:
            self.charset: List[str] = json.load(f)

        if ort is None:
            raise RuntimeError("Thiếu thư viện onnxruntime để chạy common_old.onnx")

        opts = ort.SessionOptions()
        opts.intra_op_num_threads = 1
        opts.inter_op_num_threads = 1
        self.session = ort.InferenceSession(
            self.model_path,
            sess_options=opts,
            providers=["CPUExecutionProvider"],
        )
        self.input_name = self.session.get_inputs()[0].name
        self.output_name = self.session.get_outputs()[0].name

    @staticmethod
    def preprocess_image(img: Image.Image) -> np.ndarray:
        """Chuẩn hóa ảnh về tensor float32 shape [1, 1, 64, W] bằng numpy."""
        w, h = img.size
        target_h = 64
        target_w = max(8, int(round(w * (target_h / max(1, h)))))
        resized = img.convert("L").resize((target_w, target_h), Image.Resampling.BILINEAR)
        arr = np.asarray(resized, dtype=np.float32) / 255.0
        arr = (arr - 0.5) / 0.5
        return arr[np.newaxis, np.newaxis, :, :]

    def decode_ctc(self, seq: np.ndarray) -> str:
        """Giải mã chuỗi CTC greedy từ mảng chỉ số đầu ra."""
        chars: List[str] = []
        last_idx = 0
        for raw_idx in seq.reshape(-1):
            idx = int(raw_idx)
            if idx != 0 and idx != last_idx and 0 <= idx < len(self.charset):
                chars.append(self.charset[idx])
            last_idx = idx
        return "".join(chars)

    def recognize_pil(self, img: Image.Image, alnum_only: bool = True) -> str:
        tensor = self.preprocess_image(img)
        out = self.session.run([self.output_name], {self.input_name: tensor})[0]
        text = self.decode_ctc(np.asarray(out))
        if alnum_only:
            text = re.sub(r"[^A-Za-z0-9]", "", text)
        return text

    def recognize_content(self, content: str, alnum_only: bool = True) -> str:
        """Nhận diện từ chuỗi SVG, data URL base64, hoặc base64 ảnh raster."""
        raw = (content or "").strip()
        if not raw:
            return ""
        if raw.lstrip().startswith("<svg") or "<svg" in raw[:200]:
            img = svg_to_pil_image(raw)
            return self.recognize_pil(img, alnum_only=alnum_only)

        if raw.startswith("data:image"):
            raw = raw.split(",", 1)[1]
        img_bytes = base64.b64decode(raw)
        img = Image.open(io.BytesIO(img_bytes))
        return self.recognize_pil(img, alnum_only=alnum_only)


class OcrWorkerClient:
    """
    Client quản lý subprocess OCR Worker cô lập.
    Tự khởi động lại worker nếu process chết hoặc vượt timeout.
    """

    def __init__(self, assets_dir: str = DEFAULT_ASSETS_DIR, timeout_sec: float = 15.0):
        self.assets_dir = assets_dir
        self.timeout_sec = timeout_sec
        self._proc: Optional[subprocess.Popen] = None
        self._lock = threading.Lock()

    def _ensure_worker(self) -> subprocess.Popen:
        if self._proc is not None and self._proc.poll() is None:
            return self._proc
        worker_script = os.path.abspath(__file__)
        creationflags = 0x08000000 if os.name == "nt" else 0  # CREATE_NO_WINDOW
        self._proc = subprocess.Popen(
            [sys.executable, worker_script, "--worker", "--assets-dir", self.assets_dir],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            bufsize=1,
            creationflags=creationflags,
        )
        return self._proc

    def close(self) -> None:
        with self._lock:
            if self._proc is not None:
                try:
                    self._proc.terminate()
                    self._proc.wait(timeout=2)
                except Exception:
                    try:
                        self._proc.kill()
                    except Exception:
                        pass
                self._proc = None

    def solve_captcha(self, content: str, alnum_only: bool = True) -> str:
        with self._lock:
            proc = self._ensure_worker()
            payload = json.dumps({"content": content, "alnum_only": alnum_only}, ensure_ascii=False)
            result_box: Dict[str, Any] = {}

            def _communicate() -> None:
                try:
                    assert proc.stdin is not None and proc.stdout is not None
                    proc.stdin.write(payload + "\n")
                    proc.stdin.flush()
                    line = proc.stdout.readline()
                    if not line:
                        result_box["error"] = "OCR worker đóng luồng đột ngột"
                        return
                    result_box["resp"] = json.loads(line)
                except Exception as exc:
                    result_box["error"] = str(exc)

            t = threading.Thread(target=_communicate, daemon=True)
            t.start()
            t.join(timeout=self.timeout_sec)
            if t.is_alive() or "error" in result_box:
                try:
                    proc.kill()
                except Exception:
                    pass
                self._proc = None
                raise TimeoutError(result_box.get("error", f"OCR worker quá thời gian ({self.timeout_sec}s)"))

            resp = result_box.get("resp", {})
            if not resp.get("ok"):
                raise RuntimeError(resp.get("error", "OCR worker trả về lỗi không xác định"))
            return str(resp.get("text", ""))


def _run_worker_loop(assets_dir: str) -> int:
    engine = OcrEngine(assets_dir=assets_dir)
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
            text = engine.recognize_content(
                req.get("content", ""),
                alnum_only=bool(req.get("alnum_only", True)),
            )
            sys.stdout.write(json.dumps({"ok": True, "text": text}, ensure_ascii=False) + "\n")
            sys.stdout.flush()
        except Exception as exc:
            sys.stdout.write(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False) + "\n")
            sys.stdout.flush()
    return 0


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="VAT Reconciliation OCR Worker")
    parser.add_argument("--worker", action="store_true", help="Chạy ở chế độ worker JSON-lines")
    parser.add_argument("--assets-dir", default=DEFAULT_ASSETS_DIR, help="Thư mục chứa common_old.onnx và charset_old.json")
    args = parser.parse_args()
    if args.worker:
        sys.exit(_run_worker_loop(args.assets_dir))
