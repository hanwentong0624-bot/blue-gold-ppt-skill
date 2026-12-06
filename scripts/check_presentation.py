"""Export PowerPoint slide previews and check the visible text fits."""
from pathlib import Path
import argparse
import json

import win32com.client


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("pages", nargs="*", type=int)
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=True)
    app = win32com.client.Dispatch("PowerPoint.Application")
    deck = app.Presentations.Open(str(args.source.resolve()), True, False, False)
    text_boxes = []
    try:
        width, height = deck.PageSetup.SlideWidth, deck.PageSetup.SlideHeight
        pages = args.pages or range(1, deck.Slides.Count + 1)
        print(f"Opened {deck.Slides.Count} slides in PowerPoint", flush=True)
        for number in pages:
            slide = deck.Slides.Item(number)
            slide.Export(str(args.output.resolve() / f"slide_{number:02d}.png"), "PNG", 1280, 720)
            for shape in slide.Shapes:
                if not shape.HasTextFrame or not shape.TextFrame2.HasText:
                    continue
                text = shape.TextFrame2.TextRange
                text_boxes.append(dict(slide=number, name=shape.Name, text=text.Text,
                    width=shape.Width, height=shape.Height, x=text.BoundLeft,
                    y=text.BoundTop, w=text.BoundWidth, h=text.BoundHeight))
    finally:
        deck.Close()
    (args.output / "text-bounds.json").write_text(
        json.dumps(text_boxes, ensure_ascii=False, indent=2), encoding="utf-8")
    violations = [
        b for b in text_boxes if b["w"] > b["width"] + 1 or b["h"] > b["height"] + 1
        or min(b["x"], b["y"]) < -.5 or b["x"] + b["w"] > width + .5
        or b["y"] + b["h"] > height + .5
    ]
    for b in violations:
        print(b)
    print(f"Checked {len(text_boxes)} text boxes, {len(violations)} bound violations")
    return bool(violations)


if __name__ == "__main__":
    raise SystemExit(main())
