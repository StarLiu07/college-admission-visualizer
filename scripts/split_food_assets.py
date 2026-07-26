from pathlib import Path

import cv2
import numpy as np
from PIL import Image, ImageFilter


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "assets" / "food" / "regional-food-isolated-grid.png"
OUTPUT = ROOT / "assets" / "food" / "items"

ITEMS = (
    "tanghulu",
    "roujiamo",
    "biangbiang-noodles",
    "copper-hotpot",
    "xiaolongbao",
    "cantonese-dim-sum",
    "dongpo-pork",
    "guilin-noodles",
    "lamb-skewers",
    "jiangxi-rice-noodles",
    "steamed-fish",
    "beijing-roast-duck",
)


def transparent_sticker_sheet(image: Image.Image) -> Image.Image:
    pixels = np.asarray(image.convert("RGB"))
    hsv = cv2.cvtColor(pixels, cv2.COLOR_RGB2HSV)
    hue, saturation, value = cv2.split(hsv)

    # The generated sheet uses a pale mint chroma-key background. Restricting
    # removal to the edge-connected region protects green garnish inside dishes.
    candidate = (
        (hue >= 55)
        & (hue <= 90)
        & (saturation >= 20)
        & (saturation <= 105)
        & (value >= 145)
    ).astype("uint8")
    _, labels, _, _ = cv2.connectedComponentsWithStats(candidate, 8)
    edge_labels = np.unique(
        np.concatenate((labels[0], labels[-1], labels[:, 0], labels[:, -1]))
    )
    edge_labels = edge_labels[edge_labels != 0]
    background = np.isin(labels, edge_labels)

    alpha = Image.fromarray((~background).astype("uint8") * 255)
    alpha = alpha.filter(ImageFilter.GaussianBlur(0.7))
    result = image.convert("RGBA")
    result.putalpha(alpha)
    return result


def keep_primary_sticker(item: Image.Image) -> Image.Image:
    alpha = np.asarray(item.getchannel("A"))
    count, labels, stats, _ = cv2.connectedComponentsWithStats(
        (alpha >= 24).astype("uint8"), 8
    )
    if count <= 1:
        return item
    primary = 1 + int(np.argmax(stats[1:, cv2.CC_STAT_AREA]))
    keep = (labels == primary).astype("uint8")
    keep = cv2.dilate(keep, np.ones((5, 5), dtype="uint8"), iterations=1)
    cleaned_alpha = np.where(keep, alpha, 0).astype("uint8")
    item.putalpha(Image.fromarray(cleaned_alpha))
    return item


def split_sheet() -> None:
    source = transparent_sticker_sheet(Image.open(SOURCE))
    width, height = source.size
    x_edges = [round(width * column / 4) for column in range(5)]
    y_edges = [round(height * row / 3) for row in range(4)]
    OUTPUT.mkdir(parents=True, exist_ok=True)

    for index, name in enumerate(ITEMS):
        row, column = divmod(index, 4)
        item = source.crop(
            (
                x_edges[column],
                y_edges[row],
                x_edges[column + 1],
                y_edges[row + 1],
            )
        )
        item = keep_primary_sticker(item)
        bounds = item.getchannel("A").getbbox()
        if not bounds:
            raise RuntimeError(f"No visible artwork found for {name}")
        left, top, right, bottom = bounds
        padding = 5
        item = item.crop(
            (
                max(0, left - padding),
                max(0, top - padding),
                min(item.width, right + padding),
                min(item.height, bottom + padding),
            )
        )
        item.save(OUTPUT / f"{name}.png", optimize=True)


if __name__ == "__main__":
    split_sheet()
