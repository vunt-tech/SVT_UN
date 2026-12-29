"""Generate 16 crisp 16x16 and 32x32 commercial Ribbon icons for SVT_UN."""
import os
from PIL import Image, ImageDraw

OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Images")
os.makedirs(OUT_DIR, exist_ok=True)
SIZE = 128


def new_badge(bg_rgb):
    img = Image.new("RGBA", (SIZE, SIZE), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([8, 8, SIZE - 8, SIZE - 8], radius=26, fill=bg_rgb + (255,))
    d.rounded_rectangle([12, 12, SIZE - 12, 34], radius=14, fill=(255, 255, 255, 42))
    return img, d


def save_pair(name, img):
    img.resize((32, 32), Image.LANCZOS).save(os.path.join(OUT_DIR, f"{name}32.png"))
    img.resize((16, 16), Image.LANCZOS).save(os.path.join(OUT_DIR, f"{name}16.png"))


def make_app():
    img, d = new_badge((0, 82, 204))
    bolt = [(72, 20), (36, 70), (62, 70), (54, 108), (94, 56), (68, 56)]
    d.polygon(bolt, fill=(255, 255, 255, 255))
    save_pair("App", img)


def make_sql_viewer():
    img, d = new_badge((30, 64, 175))
    # Database cylinder + code brackets
    d.ellipse([24, 22, 104, 42], fill=(255, 255, 255, 255))
    d.rectangle([24, 32, 104, 92], fill=(255, 255, 255, 255))
    d.ellipse([24, 82, 104, 102], fill=(255, 255, 255, 255))
    d.arc([24, 44, 104, 62], 0, 180, fill=(30, 64, 175, 255), width=6)
    d.arc([24, 64, 104, 82], 0, 180, fill=(30, 64, 175, 255), width=6)
    # Small blue code eye badge
    d.ellipse([72, 70, 114, 112], fill=(14, 165, 233, 255), outline=(255, 255, 255, 255), width=5)
    d.line([(87, 84), (80, 91), (87, 98)], fill=(255, 255, 255, 255), width=5)
    d.line([(99, 84), (106, 91), (99, 98)], fill=(255, 255, 255, 255), width=5)
    save_pair("SqlViewer", img)


def make_excel_viewer():
    img, d = new_badge((22, 101, 52))
    # Grid table
    d.rounded_rectangle([24, 24, 104, 104], radius=10, fill=(255, 255, 255, 255))
    # Header bar
    d.rounded_rectangle([24, 24, 104, 48], radius=8, fill=(21, 128, 61, 255))
    # Grid lines
    for y in (66, 84):
        d.line([(24, y), (104, y)], fill=(22, 101, 52, 255), width=4)
    for x in (52, 78):
        d.line([(x, 48), (x, 104)], fill=(22, 101, 52, 255), width=4)
    # Crisp white X accent in corner badge
    d.ellipse([74, 74, 114, 114], fill=(16, 185, 129, 255), outline=(255, 255, 255, 255), width=5)
    d.line([(86, 86), (102, 102)], fill=(255, 255, 255, 255), width=6)
    d.line([(102, 86), (86, 102)], fill=(255, 255, 255, 255), width=6)
    save_pair("ExcelViewer", img)


def make_schema():
    img, d = new_badge((3, 105, 161))
    d.ellipse([28, 24, 100, 44], fill=(255, 255, 255, 255))
    d.rectangle([28, 34, 100, 88], fill=(255, 255, 255, 255))
    d.ellipse([28, 78, 100, 98], fill=(255, 255, 255, 255))
    d.arc([28, 44, 100, 64], 0, 180, fill=(3, 105, 161, 255), width=6)
    d.arc([28, 62, 100, 82], 0, 180, fill=(3, 105, 161, 255), width=6)
    d.ellipse([74, 72, 114, 112], fill=(5, 150, 105, 255), outline=(255, 255, 255, 255), width=5)
    d.line([(84, 92), (91, 100), (105, 83)], fill=(255, 255, 255, 255), width=6, joint="curve")
    save_pair("Schema", img)


def make_profiler():
    img, d = new_badge((13, 148, 136))
    d.rounded_rectangle([26, 20, 88, 104], radius=10, fill=(255, 255, 255, 255))
    for y in (40, 56, 72):
        d.line([(38, y), (76, y)], fill=(13, 148, 136, 255), width=6)
    d.ellipse([66, 62, 106, 102], fill=(13, 148, 136, 255), outline=(255, 255, 255, 255), width=6)
    d.ellipse([74, 70, 98, 94], fill=(204, 251, 241, 255))
    d.line([(101, 97), (114, 110)], fill=(255, 255, 255, 255), width=9)
    save_pair("Profiler", img)


def make_mapping():
    img, d = new_badge((79, 70, 229))
    d.rounded_rectangle([22, 26, 52, 54], radius=8, fill=(255, 255, 255, 255))
    d.rounded_rectangle([22, 72, 52, 100], radius=8, fill=(255, 255, 255, 205))
    d.rounded_rectangle([76, 48, 106, 78], radius=8, fill=(255, 255, 255, 255))
    d.line([(54, 40), (74, 58)], fill=(255, 255, 255, 255), width=7)
    d.line([(54, 86), (74, 68)], fill=(255, 255, 255, 255), width=7)
    save_pair("Mapping", img)


def make_loader():
    img, d = new_badge((217, 119, 6))
    d.line([(26, 78), (26, 98), (102, 98), (102, 78)], fill=(255, 255, 255, 255), width=9, joint="curve")
    d.line([(64, 24), (64, 74)], fill=(255, 255, 255, 255), width=11)
    d.polygon([(38, 56), (90, 56), (64, 84)], fill=(255, 255, 255, 255))
    save_pair("Loader", img)


def make_verifier():
    img, d = new_badge((5, 150, 105))
    shield = [(64, 20), (102, 34), (98, 72), (64, 108), (30, 72), (26, 34)]
    d.polygon(shield, fill=(255, 255, 255, 255))
    d.line([(46, 62), (59, 77), (84, 48)], fill=(5, 150, 105, 255), width=10, joint="curve")
    save_pair("Verifier", img)


if __name__ == "__main__":
    make_app()
    make_sql_viewer()
    make_excel_viewer()
    make_schema()
    make_profiler()
    make_mapping()
    make_loader()
    make_verifier()
    files = sorted(os.listdir(OUT_DIR))
    print(f"Generated {len(files)} icons in {OUT_DIR}: {files}")
