"""Draw PNG figures from the TensorBoard logs and fixed-seed eval results."""

from __future__ import annotations

import struct
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "report_figures"
EXPERIMENTS = [
    "baseline", "num_envs_1024", "box_target_strong", "qpos_strong", "box_target_zero"
]
EVAL = {
    "baseline": [824.37, 679.93, 645.18, 693.94, 678.20, 755.73, 677.80, 664.76, 685.01, 679.10],
    "num_envs_1024": [485.94, 496.01, 460.07, 490.18, 494.05, 495.52, 469.05, 473.08, 495.76, 488.67],
    "box_target_strong": [552.67, 655.06, 641.91, 674.73, 663.17, 730.98, 664.02, 640.36, 667.78, 648.69],
    "qpos_strong": [106.97, 106.13, 110.27, 109.21, 101.25, 107.80, 105.25, 108.33, 112.99, 100.66],
    "box_target_zero": [828.77, 683.61, 652.76, 698.42, 678.10, 760.52, 681.95, 666.60, 689.92, 682.24],
}
MEAN = {name: sum(values) / len(values) for name, values in EVAL.items()}


def _varint(buf: bytes, pos: int) -> tuple[int, int]:
    value = shift = 0
    while True:
        byte = buf[pos]
        pos += 1
        value |= (byte & 0x7F) << shift
        if byte < 0x80:
            return value, pos
        shift += 7


def _fields(buf: bytes):
    pos = 0
    while pos < len(buf):
        key, pos = _varint(buf, pos)
        number, wire = key >> 3, key & 7
        if wire == 0:
            value, pos = _varint(buf, pos)
        elif wire == 1:
            value, pos = buf[pos:pos + 8], pos + 8
        elif wire == 2:
            size, pos = _varint(buf, pos)
            value, pos = buf[pos:pos + size], pos + size
        elif wire == 5:
            value, pos = buf[pos:pos + 4], pos + 4
        else:
            raise ValueError(f"Unsupported protobuf wire type {wire}")
        yield number, wire, value


def read_scalars(event_file: Path) -> dict[str, list[tuple[int, float]]]:
    """Read scalar Summary.Value entries from TensorBoard TFRecord framing."""
    buf = event_file.read_bytes()
    pos = 0
    series: dict[str, list[tuple[int, float]]] = {}
    while pos + 12 <= len(buf):
        size = struct.unpack_from("<Q", buf, pos)[0]
        if pos + 12 + size > len(buf):
            break
        pos += 12  # length and masked CRC
        record = buf[pos:pos + size]
        pos += size + 4  # payload and trailing masked CRC
        event = list(_fields(record))
        step = next((v for f, w, v in event if f == 2 and w == 0), None)
        summary = next((v for f, w, v in event if f == 5 and w == 2), None)
        if step is None or summary is None:
            continue
        for field, wire, value in _fields(summary):
            if field != 1 or wire != 2:
                continue
            value_fields = list(_fields(value))
            tag = next((v.decode("utf-8", "replace") for f, w, v in value_fields if f == 1 and w == 2), None)
            scalar = next((struct.unpack("<f", v)[0] for f, w, v in value_fields if f == 2 and w == 5), None)
            if tag is not None and scalar is not None:
                series.setdefault(tag, []).append((int(step), float(scalar)))
    return series


def font(size: int, bold: bool = False):
    path = "/System/Library/Fonts/Supplemental/Arial Bold.ttf" if bold else "/System/Library/Fonts/Supplemental/Arial.ttf"
    try:
        return ImageFont.truetype(path, size)
    except OSError:
        return ImageFont.load_default()


def draw_training_chart() -> None:
    width, height = 1800, 1250
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)
    draw.text((60, 28), "PandaPickCube: PPO training mean reward", font=font(34, True), fill="#172B4D")
    draw.text((60, 76), "Raw TensorBoard scalar and 25-iteration moving average; each panel has its own y scale", font=font(20), fill="#44546A")

    panel_w, panel_h = 790, 335
    lefts, tops = [70, 940], [145, 520, 895]
    colors = {"raw": "#A9C6E8", "smooth": "#145DA0", "grid": "#D9E2F0", "axis": "#52667A"}
    for index, name in enumerate(EXPERIMENTS):
        col, row = index % 2, index // 2
        x0, y0 = lefts[col], tops[row]
        graph = (x0 + 65, y0 + 44, x0 + panel_w - 20, y0 + panel_h - 45)
        gx0, gy0, gx1, gy1 = graph
        file = max((ROOT / "logs" / name).glob("events.out.tfevents.*"), key=lambda p: p.stat().st_size)
        values = sorted(read_scalars(file).get("Train/mean_reward", []))
        if not values:
            continue
        xs = [x for x, _ in values]
        ys = [y for _, y in values]
        lo, hi = min(ys), max(ys)
        pad = max((hi - lo) * 0.12, abs(hi) * 0.04, 1)
        lo, hi = lo - pad, hi + pad
        draw.text((x0 + 10, y0 + 4), name, font=font(24, True), fill="#172B4D")
        for tick in range(5):
            yy = gy1 - (gy1 - gy0) * tick / 4
            value = lo + (hi - lo) * tick / 4
            draw.line((gx0, yy, gx1, yy), fill=colors["grid"], width=1)
            draw.text((x0 + 2, yy - 10), f"{value:.0f}", font=font(13), fill=colors["axis"])
        draw.line((gx0, gy0, gx0, gy1), fill=colors["axis"], width=2)
        draw.line((gx0, gy1, gx1, gy1), fill=colors["axis"], width=2)
        raw_points = []
        for step, value in values:
            px = gx0 + (gx1 - gx0) * (step - min(xs)) / max(max(xs) - min(xs), 1)
            py = gy1 - (gy1 - gy0) * (value - lo) / (hi - lo)
            raw_points.append((px, py))
        if len(raw_points) > 1:
            draw.line(raw_points, fill=colors["raw"], width=1)
        window = 25
        smooth = []
        for i in range(len(values)):
            segment = ys[max(0, i - window + 1):i + 1]
            step = xs[i]
            val = sum(segment) / len(segment)
            px = gx0 + (gx1 - gx0) * (step - min(xs)) / max(max(xs) - min(xs), 1)
            py = gy1 - (gy1 - gy0) * (val - lo) / (hi - lo)
            smooth.append((px, py))
        if len(smooth) > 1:
            draw.line(smooth, fill=colors["smooth"], width=3)
        draw.text((gx0, gy1 + 8), "iteration 0", font=font(13), fill=colors["axis"])
        draw.text((gx1 - 75, gy1 + 8), "1000", font=font(13), fill=colors["axis"])
        draw.text((gx1 - 180, gy0 + 4), f"final {ys[-1]:.1f}", font=font(15, True), fill=colors["smooth"])
    draw.line((70, 1213, 110, 1213), fill=colors["raw"], width=4)
    draw.text((118, 1202), "Raw", font=font(16), fill="#44546A")
    draw.line((200, 1213, 240, 1213), fill=colors["smooth"], width=4)
    draw.text((248, 1202), "25-iteration rolling mean", font=font(16), fill="#44546A")
    OUT.mkdir(exist_ok=True)
    image.save(OUT / "training_mean_reward.png")


def draw_eval_chart() -> None:
    width, height = 1650, 860
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)
    draw.text((60, 30), "Deterministic policy evaluation: 10 fixed-seed episodes", font=font(34, True), fill="#172B4D")
    colors = ["#2D6A9F", "#6E9F42", "#E09F3E", "#9B5DE5", "#D1495B"]
    names = EXPERIMENTS
    x0, y0, x1, y1 = 115, 145, width - 70, height - 130
    lo, hi = 0, 900
    for tick in range(6):
        value = tick * 180
        yy = y1 - (y1 - y0) * value / hi
        draw.line((x0, yy, x1, yy), fill="#D9E2F0", width=1)
        draw.text((55, yy - 10), str(value), font=font(16), fill="#52667A")
    draw.line((x0, y0, x0, y1), fill="#52667A", width=2)
    draw.line((x0, y1, x1, y1), fill="#52667A", width=2)
    for i in range(10):
        xx = x0 + (x1 - x0) * i / 9
        draw.text((xx - 6, y1 + 16), str(i + 1), font=font(16), fill="#52667A")
    for name, color in zip(names, colors):
        vals = EVAL[name]
        points = []
        for i, val in enumerate(vals):
            xx = x0 + (x1 - x0) * i / 9
            yy = y1 - (y1 - y0) * val / hi
            points.append((xx, yy))
        draw.line(points, fill=color, width=4)
        for x, y in points:
            draw.ellipse((x - 5, y - 5, x + 5, y + 5), fill=color)
        mean = MEAN[name]
        yy = y1 - (y1 - y0) * mean / hi
        draw.line((x0, yy, x1, yy), fill=color, width=1)
    legend_y = height - 76
    for i, (name, color) in enumerate(zip(names, colors)):
        xx = 80 + (i % 3) * 520
        yy = legend_y + (i // 3) * 28
        draw.line((xx, yy + 10, xx + 38, yy + 10), fill=color, width=4)
        draw.text((xx + 48, yy), f"{name}: mean {MEAN[name]:.2f}, SR 0/10", font=font(16), fill="#344563")
    OUT.mkdir(exist_ok=True)
    image.save(OUT / "evaluation_episodes.png")


if __name__ == "__main__":
    draw_training_chart()
    draw_eval_chart()
    print(f"Created figures in {OUT}")
