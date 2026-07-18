#!/usr/bin/env python3
import argparse
import sys
from pathlib import Path
from PIL import Image
from pygerber.gerberx3.api.v2 import GerberFile, ColorScheme, PixelFormatEnum

def parse_args():
    p = argparse.ArgumentParser(
        description="Berechnet den Kupferanteil einer Gerber-Kupferlage innerhalb der Board-Outline."
    )
    p.add_argument("copper", help="Pfad zur Kupfer-Gerberdatei, z.B. F_Cu.gbr")
    p.add_argument("outline", help="Pfad zur Outline-Gerberdatei, z.B. Edge_Cuts.gbr / GM1 / GKO")
    p.add_argument(
        "--dpmm",
        type=int,
        default=10,
        help="Rasterauflösung in dots per mm, z.B. 10 = 0,1 mm Raster (Default: 10)",
    )
    p.add_argument(
        "--threshold-alpha",
        type=int,
        default=1,
        help="Pixel mit Alpha >= diesem Wert gelten als gesetzt (Default: 1)",
    )
    p.add_argument(
        "--save-debug",
        action="store_true",
        help="Speichert gerenderte PNGs und eine Overlay-Kontrollgrafik",
    )
    p.add_argument(
        "--outdir",
        default="debug_output",
        help="Ausgabeverzeichnis für Debug-PNGs (Default: debug_output)",
    )
    return p.parse_args()

def render_gerber_to_rgba(input_path: Path, output_path: Path, dpmm: float):
    GerberFile.from_file(input_path).parse().render_raster(
        str(output_path),
        dpmm=dpmm,
        color_scheme=ColorScheme.COPPER_ALPHA,
        pixel_format=PixelFormatEnum.RGBA,
    )
    return Image.open(output_path).convert("RGBA")

def bbox_from_alpha(img: Image.Image, threshold_alpha: int):
    alpha = img.getchannel("A")
    bbox = alpha.point(lambda a: 255 if a >= threshold_alpha else 0).getbbox()
    return bbox

def paste_into_canvas(src: Image.Image, canvas_size, offset_xy):
    canvas = Image.new("RGBA", canvas_size, (0, 0, 0, 0))
    canvas.paste(src, offset_xy)
    return canvas

def main():
    args = parse_args()

    copper_path = Path(args.copper)
    outline_path = Path(args.outline)

    if not copper_path.exists():
        print(f"Fehler: Kupferdatei nicht gefunden: {copper_path}", file=sys.stderr)
        sys.exit(1)
    if not outline_path.exists():
        print(f"Fehler: Outline-Datei nicht gefunden: {outline_path}", file=sys.stderr)
        sys.exit(1)

    outdir = Path(args.outdir)
    if args.save_debug:
        outdir.mkdir(parents=True, exist_ok=True)

    copper_png = outdir / f"{copper_path.stem}_copper.png"
    outline_png = outdir / f"{outline_path.stem}_outline.png"

    copper_img = render_gerber_to_rgba(copper_path, copper_png, args.dpmm)
    outline_img = render_gerber_to_rgba(outline_path, outline_png, args.dpmm)

    copper_bbox = bbox_from_alpha(copper_img, args.threshold_alpha)
    outline_bbox = bbox_from_alpha(outline_img, args.threshold_alpha)

    if copper_bbox is None:
        print("Fehler: In der Kupferdatei wurden keine gesetzten Pixel gefunden.", file=sys.stderr)
        sys.exit(2)
    if outline_bbox is None:
        print("Fehler: In der Outline-Datei wurden keine gesetzten Pixel gefunden.", file=sys.stderr)
        sys.exit(3)

    min_x = min(copper_bbox[0], outline_bbox[0])
    min_y = min(copper_bbox[1], outline_bbox[1])
    max_x = max(copper_bbox[2], outline_bbox[2])
    max_y = max(copper_bbox[3], outline_bbox[3])

    canvas_w = max_x - min_x
    canvas_h = max_y - min_y

    copper_canvas = paste_into_canvas(copper_img, (canvas_w, canvas_h), (copper_bbox[0] - min_x, copper_bbox[1] - min_y))
    outline_canvas = paste_into_canvas(outline_img, (canvas_w, canvas_h), (outline_bbox[0] - min_x, outline_bbox[1] - min_y))

    copper_alpha = copper_canvas.getchannel("A")
    outline_alpha = outline_canvas.getchannel("A")

    copper_data = copper_alpha.load()
    outline_data = outline_alpha.load()

    board_pixels = 0
    copper_inside_board_pixels = 0

    for y in range(canvas_h):
        inside = False
        for x in range(canvas_w):
            if outline_data[x, y] >= args.threshold_alpha:
                inside = not inside
            if inside:
                board_pixels += 1
                if copper_data[x, y] >= args.threshold_alpha:
                    copper_inside_board_pixels += 1

    if board_pixels == 0:
        print("Fehler: Keine Boardfläche innerhalb der Outline erkannt.", file=sys.stderr)
        sys.exit(4)

    copper_percent = 100.0 * copper_inside_board_pixels / board_pixels
    pixel_pitch_mm = 1.0 / args.dpmm
    pixel_area_mm2 = pixel_pitch_mm * pixel_pitch_mm
    board_area_mm2 = board_pixels * pixel_area_mm2
    copper_area_mm2 = copper_inside_board_pixels * pixel_area_mm2

    print(f"Kupferdatei:                   {copper_path}")
    print(f"Outline-Datei:                 {outline_path}")
    print(f"Auflösung:                     {args.dpmm:.4f} dpmm")
    print(f"Rasterweite:                   {pixel_pitch_mm:.4f} mm/Pixel")
    print(f"Gemeinsame Auswertefläche:     {canvas_w} x {canvas_h} px")
    print(f"Board-Pixel innerhalb Outline: {board_pixels}")
    print(f"Kupfer-Pixel im Board:         {copper_inside_board_pixels}")
    print(f"Boardfläche:                   {board_area_mm2:.4f} mm²")
    print(f"Kupferfläche im Board:         {copper_area_mm2:.4f} mm²")
    print(f"Kupferanteil im Board:         {copper_percent:.4f} %")

    if args.save_debug:
        overlay = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 255))
        ov = overlay.load()
        for y in range(canvas_h):
            inside = False
            for x in range(canvas_w):
                if outline_data[x, y] >= args.threshold_alpha:
                    inside = not inside
                    ov[x, y] = (255, 255, 0, 255)
                    continue

                if inside and copper_data[x, y] >= args.threshold_alpha:
                    ov[x, y] = (255, 140, 0, 255)
                elif inside:
                    ov[x, y] = (40, 40, 40, 255)
                else:
                    ov[x, y] = (0, 0, 0, 255)

        overlay_path = outdir / "overlay_board_copper.png"
        overlay.save(overlay_path)
        print(f"Debug-Bilder gespeichert in:   {outdir}")

if __name__ == "__main__":
    main()