import io
import unittest
from pathlib import Path

from PIL import Image
from pptx import Presentation

import style_template


TEMPLATE = Path(__file__).resolve().parents[1] / "template.pptx"


def make_slide(layout_name="Two Content"):
    deck = Presentation(TEMPLATE)
    layout = next(layout for layout in deck.slide_layouts if layout.name == layout_name)
    slide = deck.slides.add_slide(layout)
    return deck, slide


def add_picture(slide, column_index):
    column = slide.slide_layout.placeholders[column_index]
    stream = io.BytesIO()
    Image.new("RGB", (200, 100), "red").save(stream, format="PNG")
    stream.seek(0)
    return slide.shapes.add_picture(stream, column.left, column.top,
                                    width=column.width, height=column.width // 2)


class ColumnWidthTests(unittest.TestCase):
    def test_two_columns_resize_text_and_image_and_are_idempotent(self):
        deck, slide = make_slide()
        left = slide.shapes.placeholders[1]
        right = slide.shapes.placeholders[2]
        picture = add_picture(slide, 1)
        old_image_width, old_image_height = picture.width, picture.height
        original_text_vertical = right.top, right.height
        slide.notes_slide.notes_text_frame.text = "column-widths: 20/80\n\nMy notes"
        original_title = slide.shapes.title.left, slide.shapes.title.width

        style_template._patch_column_widths(slide, 1)
        self.assertAlmostEqual(left.width / (left.width + right.width), 0.2, places=5)
        self.assertLess(picture.width, old_image_width)
        self.assertAlmostEqual(picture.width / picture.height, old_image_width / old_image_height, places=5)
        self.assertEqual(original_title, (slide.shapes.title.left, slide.shapes.title.width))
        self.assertEqual(original_text_vertical, (right.top, right.height))
        self.assertIn("My notes", slide.notes_slide.notes_text_frame.text)
        geometry = [(shape.left, shape.top, shape.width, shape.height) for shape in slide.shapes]

        stream = io.BytesIO()
        deck.save(stream)
        stream.seek(0)
        slide = Presentation(stream).slides[-1]
        style_template._patch_column_widths(slide, 1)
        self.assertEqual(geometry, [(shape.left, shape.top, shape.width, shape.height) for shape in slide.shapes])

    def test_comparison_layout(self):
        _, slide = make_slide("Comparison")
        picture = add_picture(slide, 2)
        slide.notes_slide.notes_text_frame.text = "column-widths: 70/30"
        style_template._patch_column_widths(slide, 1)
        left = slide.shapes.placeholders[1]
        right = slide.shapes.placeholders[3]
        self.assertAlmostEqual(left.width / (left.width + right.width), 0.7, places=3)
        self.assertGreaterEqual(picture.left, left.left)
        self.assertLessEqual(picture.left + picture.width, right.left)

    def test_unmarked_slide_is_unchanged(self):
        _, slide = make_slide()
        geometry = [(shape.left, shape.width) for shape in slide.shapes]
        style_template._patch_column_widths(slide, 1)
        self.assertEqual(geometry, [(shape.left, shape.width) for shape in slide.shapes])
        self.assertFalse(slide.has_notes_slide)

    def test_invalid_or_changed_directives_raise(self):
        for directive in ("column-widths: 20/70", "column-widths: 0/100",
                          "column-widths: nope", "column-widths: 20/80\ncolumn-widths: 50/50",
                          "column-widths: 20/80\ncolumn-widths-applied: 50/50"):
            with self.subTest(directive=directive):
                _, slide = make_slide()
                slide.notes_slide.notes_text_frame.text = directive
                with self.assertRaises(ValueError):
                    style_template._patch_column_widths(slide, 1)

    def test_directive_on_unsupported_layout_raises(self):
        _, slide = make_slide("Title and Content")
        slide.notes_slide.notes_text_frame.text = "column-widths: 20/80"
        with self.assertRaisesRegex(ValueError, "Two Content or Comparison"):
            style_template._patch_column_widths(slide, 1)


if __name__ == "__main__":
    unittest.main()
