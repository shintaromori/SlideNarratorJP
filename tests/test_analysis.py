from __future__ import annotations

import base64
import io
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation

from slidenarrator.analysis import analyze_presentation


_PIXEL_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/lWQAAAAASUVORK5CYII="
)


class AnalysisTests(unittest.TestCase):
    def test_picture_without_embedded_image_is_recorded_without_aborting(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            input_path = root / "missing-image.pptx"
            presentation = Presentation()
            slide = presentation.slides.add_slide(presentation.slide_layouts[6])
            picture = slide.shapes.add_picture(io.BytesIO(_PIXEL_PNG), 0, 0)
            blip = picture._element.xpath(".//a:blip")[0]
            blip.getparent().remove(blip)
            presentation.save(input_path)

            analysis = analyze_presentation(input_path, root / "Work")

            image_shapes = [
                shape for shape in analysis["slides"][0]["shapes"] if "image" in shape
            ]
            self.assertEqual(len(image_shapes), 1)
            self.assertEqual(
                image_shapes[0]["image"]["status"],
                "unavailable",
            )


if __name__ == "__main__":
    unittest.main()
