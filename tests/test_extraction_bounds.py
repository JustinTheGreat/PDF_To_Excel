"""Exercise the extractor on a small, searchable PDF using only pdfplumber."""

import unittest
from io import BytesIO

from Components.GeneralInfo import extract_serial_data


def sample_pdf(media_box="0 0 200 120", crop_box=None, text=None):
    """Construct a one-page, text-only PDF without a PDF writer dependency."""
    if text is None:
        text = b"BT /F1 10 Tf 10 60 Td (OUTSIDE) Tj 140 0 Td (KEY 42) Tj ET"
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        (f"<< /Type /Page /Parent 2 0 R /MediaBox [{media_box}] "
         f"/CropBox [{crop_box or media_box}] /Contents 4 0 R "
         "/Resources << /Font << /F1 5 0 R >> >> >>").encode("ascii"),
        b"<< /Length %d >>\nstream\n%s\nendstream" % (len(text), text),
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    data = bytearray(b"%PDF-1.4\n")
    offsets = []
    for i, obj in enumerate(objects, 1):
        offsets.append(len(data))
        data.extend(b"%d 0 obj\n%s\nendobj\n" % (i, obj))
    start = len(data)
    data.extend(b"xref\n0 6\n0000000000 65535 f \n")
    for offset in offsets:
        data.extend(b"%010d 00000 n \n" % offset)
    data.extend(b"trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % start)
    return BytesIO(data)


class ExtractionBoundsTest(unittest.TestCase):
    def test_oversized_margin_stops_at_page_edge(self):
        for margin in (50, 100):
            with self.subTest(margin=margin):
                text = extract_serial_data(sample_pdf(), start_keyword="KEY", horiz_margin=margin)
                self.assertEqual(text, "KEY 42")

    def test_nonzero_page_origin(self):
        pdf = sample_pdf("10 10 210 130", "20 20 200 120")
        self.assertEqual(extract_serial_data(pdf, start_keyword="KEY", horiz_margin=60), "KEY 42")

    def test_vertical_overflow(self):
        text = extract_serial_data(sample_pdf(), start_keyword="KEY", horiz_margin=50, vertical_margin=200)
        self.assertEqual(text, "KEY 42")

    def test_reversed_margin(self):
        text = extract_serial_data(sample_pdf(), start_keyword="KEY", left_move=-40, horiz_margin=-100)
        self.assertEqual(text, "KEY 42")

    def test_empty_intersection_does_not_return_full_page_text(self):
        for move, margin in [(0, 0), (210, 40), (-50, 20)]:
            with self.subTest(move=move, margin=margin):
                text = extract_serial_data(sample_pdf(), start_keyword="KEY", left_move=move, horiz_margin=margin)
                self.assertEqual(text, "No text found in the specified area")

    def test_clipped_blank_strip_does_not_return_full_page_text(self):
        # The intersection is nonempty, but x=190..200 contains no text.
        text = extract_serial_data(sample_pdf(), start_keyword="KEY", left_move=-40, horiz_margin=100)
        self.assertEqual(text, "No text found in the specified area")

    def test_end_keyword_below_page_is_not_restored_after_clipping(self):
        pdf = sample_pdf(text=b"BT /F1 10 Tf 150 60 Td (KEY 42) Tj 0 -80 Td (STOP) Tj ET")
        text = extract_serial_data(pdf, start_keyword="KEY", end_keyword="STOP", horiz_margin=50)
        self.assertEqual(text, "KEY 42")

    def test_in_bounds_crop_keeps_keyword_fallback(self):
        # This crop only includes KEY. The existing fallback finds 42 to its right.
        text = extract_serial_data(sample_pdf(), start_keyword="KEY", end_keyword="42", horiz_margin=21)
        self.assertEqual(text, "KEY 42")
