import os
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.util import Inches
from playwright.sync_api import sync_playwright


def main() -> None:
    root = Path(__file__).resolve().parent
    output_name = "Nutrilink-PitchDeck.pptx"
    slides = sorted(root.glob("slide*.html"), key=lambda p: int(p.stem.replace("slide", "")))
    if not slides:
        raise SystemExit("No slide*.html files found.")

    render_dir = root / "rendered"
    render_dir.mkdir(exist_ok=True)

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport={"width": 1920, "height": 1080})
        for slide in slides:
            file_url = slide.resolve().as_uri()
            page.goto(file_url, wait_until="networkidle")
            # Give fonts and images a moment to settle.
            page.wait_for_timeout(300)
            png_path = render_dir / f"{slide.stem}.png"
            slide_container = page.query_selector(".slide-container")
            if slide_container is None:
                page.screenshot(path=str(png_path), full_page=False)
            else:
                box = slide_container.bounding_box()
                if box:
                    page.screenshot(path=str(png_path), clip=box)
                else:
                    page.screenshot(path=str(png_path), full_page=False)
        browser.close()

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    blank_layout = prs.slide_layouts[6]

    for slide in slides:
        png_path = render_dir / f"{slide.stem}.png"
        if not png_path.exists():
            continue
        # Ensure 1920x1080; some renders may include extra area.
        with Image.open(png_path) as img:
            if img.size != (1920, 1080):
                img = img.resize((1920, 1080))
                img.save(png_path)

        ppt_slide = prs.slides.add_slide(blank_layout)
        ppt_slide.shapes.add_picture(str(png_path), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

    output_path = root / output_name
    prs.save(output_path)
    print(f"Saved {output_path}")


if __name__ == "__main__":
    main()
