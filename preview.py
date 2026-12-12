from pathlib import Path

from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageFont

from reconcile import COLORS


def render(path):
    book = load_workbook(path, data_only=True)
    rows = list(book["Reconciliation"].iter_rows(min_row=5, values_only=True))
    summary = book["Summary"]
    im = Image.new("RGB", (2160, 2 * (220 + 43 * len(rows))), "#F0F5F8")
    d = ImageDraw.Draw(im)
    navy = "#13334B"

    def rect(x, y, w, h, col, r=0):
        d.rounded_rectangle((x * 2, y * 2, 2 * (x + w), 2 * (y + h)), 2 * r, col)

    def label(x, y, s, size=17, bold=False, color=navy, anchor="lm"):
        font = ImageFont.truetype(
            "C:/Windows/Fonts/segoeui" + ("b" if bold else "") + ".ttf", size * 2
        )
        d.text((x * 2, y * 2), str(s), font=font, fill=color, anchor=anchor)

    rect(0, 0, 1080, 96, navy)
    label(28, 32, "Payout reconciliation", 28, True, "white")
    label(30, 68, "Synthetic data   /   Requests vs. transfers", 16, False, "#A4DFDC")
    for i, (k, key) in enumerate(
        [
            ("Requests", "D5"),
            ("Transfers", "D6"),
            ("Matched", "D9"),
            ("Flagged rows", "D8"),
        ]
    ):
        x = 544 + i * 136
        label(x, 31, summary[key].value, 27, True, "white", "mm")
        label(x, 66, k, 16, True, "#A4DFDC", "mm")
    for x, s in [
        (30, "Hash / index"),
        (189, "Network"),
        (310, "Token"),
        (477, "Request"),
        (584, "Transfer"),
        (693, "Delta"),
        (806, "Fee delta"),
        (845, "Status"),
    ]:
        label(x, 129, s, 16, True, navy, "rm" if 477 <= x <= 806 else "lm")
    for i, r in enumerate(rows):
        y = 155 + i * 43
        rect(14, y, 1052, 43, "white" if not i % 2 else "#E4EDF3")
        label(30, y + 20, r[0] + " / " + (r[1] or r[2] or "-"))
        for x, a, b in [(189, 10, 11), (310, 12, 13)]:
            v = r[a] or r[b]
            if r[a] and r[b] and r[a] != r[b]:
                v = r[a] + "→" + r[b]
            label(x, y + 20, v, 15)
        for x, j in [(477, 4), (584, 5), (693, 6), (806, 9)]:
            value = r[j]
            label(
                x,
                y + 20,
                "—" if value is None else f"{value:.2f}",
                17,
                False,
                navy,
                "rm",
            )
        rect(835, y + 6, 218, 31, "#" + COLORS[r[3]], 6)
        label(944, y + 20, r[3], 15, True, navy, "mm")
    label(
        28,
        im.height // 2 - 32,
        "Delta = transfer minus request. Fees are separate. Duplicate entries stay unpaired for review.",
        16,
    )
    Path("docs").mkdir(exist_ok=True)
    im.save("docs/preview.png", optimize=True)
    im.resize((972, im.height * 972 // 2160), Image.Resampling.LANCZOS).save(
        "out/check.png"
    )


if __name__ == "__main__":
    render("out/reconciliation.xlsx")
