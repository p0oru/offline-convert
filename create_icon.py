"""Make the Windows icon from the two-arrow mark used in the app."""

from pathlib import Path
from PIL import Image, ImageDraw


size = 256
image = Image.new("RGBA", (size, size))
draw = ImageDraw.Draw(image)
draw.rounded_rectangle((8, 8, 248, 248), radius=48, fill="#0b5b50")
for points in (
    ((67, 92), (175, 92), (146, 62)),
    ((175, 92), (146, 122)),
    ((189, 164), (81, 164), (110, 134)),
    ((81, 164), (110, 194)),
):
    draw.line(points, fill="white", width=12, joint="curve")
    for x, y in (points[0], points[-1]):
        draw.ellipse((x - 5, y - 5, x + 5, y + 5), fill="white")
image.save(Path(__file__).with_name("converter.ico"), sizes=[(n, n) for n in (16, 24, 32, 48, 64, 128, 256)])
