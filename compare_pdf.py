"""Compare saved PDF pages locally without reporting their contents."""
from math import ceil, isfinite

DPI = 144
MAX_PIXELS = 8_000_000
MAX_PAGES = 200
MAX_BYTES = 50 * 1024 * 1024


def compare(reference, actual):
    """Yield page number, property and an optional raster bounding box."""
    import fitz
    from PIL import Image, ImageChops

    def open_pdf(path):
        if path.stat().st_size > MAX_BYTES:
            raise ValueError('Ограничение сравнения PDF составляет 50 МиБ на файл.')
        return fitz.open(str(path))

    def check(doc):
        if not doc.is_pdf or doc.is_repaired or doc.needs_pass or not 1 <= doc.page_count <= MAX_PAGES:
            raise ValueError('Нужны PDF без пароля, не более 200 страниц на файл.')
        scale = DPI / 72
        for page in doc:
            width, height = page.rect.width, page.rect.height
            if not (isfinite(width) and isfinite(height) and width > 0 and height > 0
                    and ceil(width * scale + 1) * ceil(height * scale + 1) <= MAX_PIXELS):
                raise ValueError('Размер страницы превышает допустимый для растровой сверки.')

    def geometry(page):
        return (tuple(page.mediabox), tuple(page.cropbox), page.rotation)

    def words(page):
        return [(word[4], tuple(round(coord, 2) for coord in word[:4]))
                for word in page.get_text('words', sort=True)]

    def pixels(page):
        pm = page.get_pixmap(dpi=DPI, colorspace=fitz.csRGB, alpha=False, annots=True)
        return Image.frombytes('RGB', (pm.width, pm.height), pm.samples)

    with open_pdf(reference) as before, open_pdf(actual) as after:
        check(before)
        check(after)
        if before.page_count != after.page_count:
            yield (0, 'page_count', (before.page_count, after.page_count))
        for i, (a, b) in enumerate(zip(before, after), 1):
            if geometry(a) != geometry(b):
                yield (i, 'page_geometry', ())
            left, right = words(a), words(b)
            if [value for value, _ in left] != [value for value, _ in right]:
                yield (i, 'text', ())
            if [coords for _, coords in left] != [coords for _, coords in right]:
                yield (i, 'text_geometry', ())
            with pixels(a) as baseline, pixels(b) as candidate:
                if baseline.size != candidate.size:
                    yield (i, 'raster_size', ())
                    continue
                with ImageChops.difference(baseline, candidate) as diff:
                    bounds = diff.getbbox()
                    if bounds:
                        yield (i, 'raster_pixels', bounds)
        for number in range(min(before.page_count, after.page_count) + 1,
                            max(before.page_count, after.page_count) + 1):
            yield (number, 'missing_page' if before.page_count > after.page_count else 'extra_page', ())
