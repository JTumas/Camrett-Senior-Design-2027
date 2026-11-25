
import io
import re
from hashlib import sha1
from pathlib import Path

import cv2
import numpy as np
import pandas as pd
import pytesseract
import streamlit as st
from openpyxl import load_workbook
from PIL import Image, ImageOps, ImageDraw, ImageFont
from pytesseract import Output

# -----------------------------------------
# FILE LOCATIONS AND SETTINGS
# -----------------------------------------

FOLDER = Path(__file__).resolve().parent

PARTS_FILE = FOLDER / "Part Numbers.xlsx"
LEFT_IMAGE = FOLDER / "Left Side.png"
RIGHT_IMAGE = FOLDER / "Right Side.png"

pytesseract.pytesseract.tesseract_cmd = (
    r"C:\Program Files\Tesseract-OCR\tesseract.exe"
)

st.set_page_config(
    page_title="Camrett Cart Audit",
    layout="wide"
)

st.title("Camrett Logistics - Cart Audit")
st.write("Upload a pick sheet to generate the cart map.")


# -----------------------------------------
# LOAD EXCEL PART REFERENCE
# -----------------------------------------

def load_master(path):
    wb = load_workbook(
        path,
        read_only=True,
        data_only=True
    )

    try:
        sheet = wb.active

        headers = [
            str(cell.value or "").strip()
            for cell in sheet[1]
        ]

        if "Part Number" not in headers:
            raise ValueError("Missing Part Number column.")

        def field(row, name):
            if name not in headers:
                return ""

            value = row[headers.index(name)]

            return str(value).strip() if value is not None else ""

        position_columns = {}

        for index, name in enumerate(headers):
            match = re.fullmatch(
                r"Cart Location Sequence\s+([123])_([RL])",
                name,
                re.I
            )

            if match:
                position_columns[index] = int(
                    match.group(1)
                )

        master = {}

        for row in sheet.iter_rows(
            min_row=2,
            values_only=True
        ):
            raw = row[headers.index("Part Number")]

            if raw is None or str(raw).strip() == "":
                continue

            number = (
                str(int(raw))
                if isinstance(raw, (int, float))
                else str(raw).strip()
            )

            locations = {1: [], 2: [], 3: []}

            for col, sequence in position_columns.items():
                value = row[col]

                if value is not None and str(value).strip():
                    position = str(value).strip().upper()

                    if position not in locations[sequence]:
                        locations[sequence].append(position)

            master[number] = {
                "description": field(
                    row, "Part Description"
                ),
                "color": field(row, "Color"),
                "spec": field(row, "Other Specs"),
                "locations": locations
            }

        return master

    finally:
        wb.close()


# -----------------------------------------
# AUTOMATIC PART NUMBER CORRECTION
# -----------------------------------------

def match_part(number, master):
    number = str(number).strip()

    if number in master:
        return number, "exact"

    if len(number) == 8 and number.isdigit():
        matches = [
            valid for valid in master
            if len(valid) == 8
            and sum(
                a != b for a, b in zip(number, valid)
            ) == 1
        ]

        if len(matches) == 1:
            return matches[0], "auto"

    return "CHECK", "review"


# -----------------------------------------
# CART POSITION LOOKUP
# -----------------------------------------

def get_positions(part, sequence, master):
    info = master.get(part)

    if not info:
        return []

    return info["locations"].get(sequence, [])


def position_text(part, sequence, master):
    positions = get_positions(
        part, sequence, master
    )

    if not positions:
        return "UNMAPPED"

    if set(positions) == {
        f"RD{sequence}",
        f"LD{sequence}"
    }:
        return f"RD{sequence} / LD{sequence}"

    return " / ".join(positions)


# -----------------------------------------
# DETECT TABLE ROWS
# -----------------------------------------

def line_positions(mask, start_x, end_x):
    height, width = mask.shape

    left = int(width * start_x)
    right = int(width * end_x)

    active = (
        (mask[:, left:right] > 0).mean(axis=1)
        > 0.30
    )

    positions = []
    start = None

    for y, found in enumerate(active):
        if found and start is None:
            start = y

        elif not found and start is not None:
            if 1 <= y - start <= 28:
                positions.append(
                    round((start + y - 1) / 2)
                )

            start = None

    return positions


def find_table_rows(header_y, lines, end_y):
    starts = [
        y for y in lines
        if header_y + 10 < y < min(
            header_y + 55,
            end_y
        )
    ]

    if not starts:
        return []

    candidates = [
        y for y in lines
        if starts[0] <= y < end_y
    ]

    gaps = [
        b - a
        for a, b in zip(
            candidates[:3],
            candidates[1:4]
        )
    ]

    gaps = [
        g for g in gaps
        if 23 <= g <= 48
    ]

    if not gaps:
        return []

    expected = float(np.median(gaps))
    borders = [candidates[0]]

    for y in candidates[1:]:
        gap = y - borders[-1]

        if (
            gap < expected * 0.70
            or gap > expected * 2.45
        ):
            break

        if gap > expected * 1.50:
            if gap > expected * 2.35:
                break

            borders.append(
                round(borders[-1] + gap / 2)
            )

        borders.append(y)

        if len(borders) >= 27:
            break

    return borders


def align_rows(reference, nearby):
    if not reference or not nearby:
        return reference

    closest = min(
        nearby,
        key=lambda y: abs(y - reference[0])
    )

    offset = closest - reference[0]

    if abs(offset) >= 18:
        offset = 0

    aligned = []

    for y in reference:
        nearest = min(
            nearby,
            key=lambda p: abs(p - (y + offset))
        )

        if abs(nearest - (y + offset)) < 10:
            new_y = nearest

            offset = (
                0.7 * offset
                + 0.3 * (new_y - y)
            )
        else:
            new_y = round(y + offset)

        aligned.append(int(new_y))

    return aligned


# -----------------------------------------
# READ OCR CELLS
# -----------------------------------------

def read_cell(cell, kind):
    if cell.size == 0:
        return "CHECK"

    cleaned = cell.copy()

    r, g, b = [
        cleaned[:, :, i].astype(np.int16)
        for i in range(3)
    ]

    orange = (
        (r > g + 22)
        & (r > b + 40)
        & (g > b + 7)
        & (r > 90)
    )

    cleaned[orange] = 255

    gray = cv2.cvtColor(
        cleaned,
        cv2.COLOR_RGB2GRAY
    )

    factor = 3 if kind == "part" else 4

    gray = cv2.resize(
        gray,
        None,
        fx=factor,
        fy=factor,
        interpolation=cv2.INTER_CUBIC
    )

    gray = cv2.convertScaleAbs(
        gray,
        alpha=1.5 if kind == "part" else 1.8,
        beta=-48 if kind == "part" else -60
    )

    if kind == "part":
        config = (
            "--psm 7 "
            "-c tessedit_char_whitelist=0123456789"
        )
    else:
        config = (
            "--psm 10 "
            "-c tessedit_char_whitelist=123"
        )

    text = pytesseract.image_to_string(
        gray,
        config=config
    )

    digits = re.sub(r"\D", "", text)

    if kind == "part":
        return digits if len(digits) == 8 else "CHECK"

    return digits if digits in ("1", "2", "3") else "CHECK"


# -----------------------------------------
# PROCESS PICK SHEET
# -----------------------------------------

@st.cache_data(show_spinner=False)
def process_sheet(file_bytes):
    photo = ImageOps.exif_transpose(
        Image.open(io.BytesIO(file_bytes))
    ).convert("RGB")

    scale = min(
        1.0,
        1000 / photo.width
    )

    width = round(photo.width * scale)
    height = round(photo.height * scale)

    rgb = cv2.resize(
        np.array(photo),
        (width, height),
        interpolation=cv2.INTER_AREA
    )

    gray = cv2.cvtColor(
        rgb,
        cv2.COLOR_RGB2GRAY
    )

    binary = cv2.adaptiveThreshold(
        gray,
        255,
        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY_INV,
        31,
        15
    )

    horizontal = cv2.morphologyEx(
        binary,
        cv2.MORPH_OPEN,
        cv2.getStructuringElement(
            cv2.MORPH_RECT,
            (50, 1)
        )
    )

    right_lines = line_positions(
        horizontal, 0.82, 0.87
    )

    part_lines = line_positions(
        horizontal, 0.26, 0.29
    )

    qty_lines = line_positions(
        horizontal, 0.72, 0.76
    )

    words = pytesseract.image_to_data(
        Image.fromarray(rgb),
        config="--psm 11",
        output_type=Output.DICT
    )

    headers = sorted(
        (
            words["top"][i],
            words["left"][i],
            words["width"][i]
        )
        for i, word in enumerate(words["text"])
        if "quantity" in word.lower()
    )

    centers = [
        words["left"][i]
        + words["width"][i] / 2
        for i, word in enumerate(words["text"])
        if "partnumber" in word.lower()
    ]

    part_x = (
        int(np.median(centers))
        if centers
        else int(width * 0.315)
    )

    sequences = []
    preview = rgb.copy()

    for index, (
        header_y,
        qty_x,
        qty_width
    ) in enumerate(headers):

        end_y = (
            headers[index + 1][0] - 15
            if index + 1 < len(headers)
            else height * 0.80
        )

        borders = find_table_rows(
            header_y,
            right_lines,
            end_y
        )

        part_borders = align_rows(
            borders,
            part_lines
        )

        qty_borders = align_rows(
            borders,
            qty_lines
        )

        qty_center = int(
            qty_x + qty_width / 2
        )

        rows = []

        for i in range(len(borders) - 1):
            pa, pb = part_borders[i:i + 2]
            qa, qb = qty_borders[i:i + 2]

            part_crop = rgb[
                max(0, pa + 3):max(0, pb - 3),
                max(0, part_x - 78):min(
                    width, part_x + 78
                )
            ]

            qty_crop = rgb[
                max(0, qa + 3):max(0, qb - 3),
                max(0, qty_center - 33):min(
                    width, qty_center + 33
                )
            ]

            rows.append({
                "Part Number": read_cell(
                    part_crop, "part"
                ),
                "Quantity": read_cell(
                    qty_crop, "quantity"
                )
            })

        for y in borders:
            cv2.line(
                preview,
                (int(width * 0.79), y),
                (int(width * 0.89), y),
                (255, 0, 0),
                2
            )

        sequences.append(rows)

    return sequences, preview


# -----------------------------------------
# CART COMPARTMENT LOCATION SEEDS
# -----------------------------------------
# These points identify the compartments.
# OpenCV determines their exact boundaries.

SLOT_SEEDS = {
    "left": {
        "LB0": (.076, .280, .155, .799),

        "LA1": (.176, .177, .419, .257),
        "LA2": (.438, .177, .657, .257),
        "LA3": (.680, .177, .895, .257),

        "LE1": (.269, .112, .344, .151),
        "LE2": (.519, .112, .588, .151),
        "LE3": (.762, .112, .828, .151),

        "LC1": (.177, .340, .270, .799),
        "LC2": (.287, .340, .378, .799),
        "LC3": (.396, .340, .484, .799),

        "LD1": (.501, .340, .574, .543),
        "LD2": (.592, .340, .663, .543),
        "LD3": (.681, .340, .748, .543),

        "FA2": (.762, .340, .897, .543)
    },

    "right": {
        "RB0": (.817, .281, .898, .801),

        "RA3": (.090, .177, .306, .257),
        "RA2": (.327, .177, .535, .257),
        "RA1": (.555, .177, .798, .257),

        "RE3": (.157, .112, .238, .151),
        "RE2": (.397, .112, .476, .151),
        "RE1": (.635, .112, .715, .151),

        "FA3": (.086, .340, .217, .543),

        "RD3": (.240, .340, .316, .543),
        "RD2": (.328, .340, .395, .543),
        "RD1": (.415, .340, .485, .543),

        "RC3": (.499, .340, .584, .799),
        "RC2": (.590, .340, .676, .799),
        "RC1": (.686, .340, .795, .799)
    }
}


# -----------------------------------------
# SLOT COLORS
# -----------------------------------------

def slot_color(spec):
    value = str(spec or "").strip().lower()

    if "gloss" in value:
        return (0, 0, 0), (255, 255, 255)

    if "matte" in value:
        return (115, 120, 128), (255, 255, 255)

    if "chrome" in value:
        return (230, 177, 43), (25, 25, 25)

    if "tall" in value:
        return (91, 211, 106), (12, 45, 22)

    if "short" in value:
        return (74, 162, 235), (10, 32, 61)

    return (218, 225, 231), (17, 35, 47)


# -----------------------------------------
# TEXT FONT
# -----------------------------------------

def read_font(size):
    choices = [
        r"C:\Windows\Fonts\arialbd.ttf",
        "DejaVuSans-Bold.ttf"
    ]

    for path in choices:
        try:
            return ImageFont.truetype(
                path,
                size
            )
        except OSError:
            continue

    return ImageFont.load_default()


# -----------------------------------------
# GENERATE A FITTED TEXT LABEL
# -----------------------------------------

def text_stamp(description, qty, spec, max_w, max_h):
    description = str(
        description or "PART"
    ).strip().upper()

    detail = str(spec or "").strip().upper()

    lines = [
        description,
        "QTY " + str(qty)
    ]

    # Show the type/finish where space permits
    if detail and max_h >= 60:
        lines.append(detail)

    dummy = ImageDraw.Draw(
        Image.new("RGBA", (10, 10))
    )

    for size in range(47, 11, -1):
        fonts = [
            read_font(size),
            read_font(max(12, int(size * 0.72)))
        ]

        if len(lines) > 2:
            fonts.append(
                read_font(max(11, int(size * 0.58)))
            )

        measurements = []

        for line, font in zip(lines, fonts):
            bbox = dummy.textbbox(
                (0, 0),
                line,
                font=font
            )

            measurements.append((
                bbox[2] - bbox[0],
                bbox[3] - bbox[1],
                bbox
            ))

        gap = max(2, int(size * 0.14))

        total_width = max(
            item[0] for item in measurements
        )

        total_height = (
            sum(item[1] for item in measurements)
            + gap * (len(lines) - 1)
        )

        if (
            total_width <= max_w - 6
            and total_height <= max_h - 5
        ):
            break

    else:
        # Minimal label for very small compartments
        lines = lines[:2]
        fonts = [
            read_font(12),
            read_font(11)
        ]

        measurements = []

        for line, font in zip(lines, fonts):
            bbox = dummy.textbbox(
                (0, 0),
                line,
                font=font
            )

            measurements.append((
                bbox[2] - bbox[0],
                bbox[3] - bbox[1],
                bbox
            ))

        gap = 2
        total_width = max(
            item[0] for item in measurements
        )
        total_height = (
            sum(item[1] for item in measurements)
            + gap
        )

    stamp = Image.new(
        "RGBA",
        (total_width + 4, total_height + 4),
        (0, 0, 0, 0)
    )

    pen = ImageDraw.Draw(stamp)
    current_y = 2

    for line, font, (text_w, text_h, bbox) in zip(
        lines,
        fonts,
        measurements
    ):
        x = (total_width + 4 - text_w) / 2

        pen.text(
            (x - bbox[0], current_y - bbox[1]),
            line,
            font=font,
            fill=(0, 0, 0, 255)
        )

        current_y += text_h + gap

    return stamp


# -----------------------------------------
# POSITION DESCRIPTION / QUANTITY TEXT
# -----------------------------------------

def label_with_color(background, part, cellbox, ink):
    description = part.get(
        "Description"
    ) or "PART"

    qty = part.get("Qty", "1")
    spec = part.get("Finish / Type", "")

    x, y, width, height = cellbox

    margin = 6

    # Rotate labels in narrow vertical compartments
    rotate = (
        height > width * 1.38
        and height >= 140
    )

    if rotate:
        max_width = height - 2 * margin
        max_height = width - 2 * margin
    else:
        max_width = width - 2 * margin
        max_height = height - 2 * margin

    stamp = text_stamp(
        description,
        qty,
        spec,
        max_width,
        max_height
    )

    # Apply the correct text color
    stamp_array = np.array(stamp)
    stamp_array[:, :, :3] = ink

    stamp = Image.fromarray(
        stamp_array
    )

    if rotate:
        stamp = stamp.rotate(
            270,
            expand=True
        )

    text_x = int(
        x + (width - stamp.width) / 2
    )

    text_y = int(
        y + (height - stamp.height) / 2
    )

    background.alpha_composite(
        stamp,
        (text_x, text_y)
    )


# -----------------------------------------
# PRECISE CART MAP DRAWING
# -----------------------------------------

def draw_cart(image_path, side, slots):
    original = np.asarray(
        Image.open(image_path).convert("RGB")
    )

    height, width = original.shape[:2]

    # Detect enclosed white compartments
    grayscale = cv2.cvtColor(
        original,
        cv2.COLOR_RGB2GRAY
    )

    white_mask = (
        grayscale > 210
    ).astype("uint8")

    _, regions, stats, _ = (
        cv2.connectedComponentsWithStats(
            white_mask,
            8
        )
    )

    colored = original.copy()
    labels_to_draw = []

    for code, coordinates in SLOT_SEEDS[side].items():
        items = slots.get(code, [])

        if not items:
            continue

        x1, y1, x2, y2 = coordinates

        # Locate a point inside the compartment
        center_x = int(
            (x1 + x2) * width / 2
        )

        center_y = int(
            (y1 + y2) * height / 2
        )

        region_id = int(
            regions[center_y, center_x]
        )

        x, y, w, h, area = map(
            int,
            stats[region_id]
        )

        # Avoid filling the exterior background
        if (
            region_id == 0
            or area < 800
            or w > width * 0.7
            or h > height * 0.85
        ):
            continue

        # Fill each occupied compartment.
        # Shared slots are divided into sections.
        for index, item in enumerate(items):
            top = y + round(
                h * index / len(items)
            )

            bottom = y + round(
                h * (index + 1) / len(items)
            )

            fill_color, ink_color = slot_color(
                item.get("Finish / Type", "")
            )

            # Only color pixels INSIDE the compartment
            # so the black cart rails remain visible.
            segment = regions[
                top:bottom,
                x:x + w
            ]

            inside = (
                segment == region_id
            )

            colored[
                top:bottom,
                x:x + w
            ][inside] = fill_color

            labels_to_draw.append((
                item,
                (x, top, w, bottom - top),
                ink_color
            ))

    result = Image.fromarray(
        colored
    ).convert("RGBA")

    # Put descriptions and quantities in the center
    for item, box, ink in labels_to_draw:
        label_with_color(
            result,
            item,
            box,
            ink
        )

    return result.convert("RGB")


# -----------------------------------------
# GROUP PARTS INTO PHYSICAL SLOTS
# -----------------------------------------

def slot_items(rows):
    slots = {}

    for item in rows:
        if (
            item["Part Number"] == "CHECK"
            or item["Cart Position"] in (
                "CHECK",
                "UNMAPPED"
            )
        ):
            continue

        # Through-cart items appear on both sides,
        # without doubling the original quantity.
        for code in item["Cart Position"].split("/"):
            code = code.strip().upper()

            slots.setdefault(
                code,
                []
            ).append(item)

    return slots


# -----------------------------------------
# CHECK SHARED-SLOT CAPACITY
# -----------------------------------------

def capacity_warnings(slots):
    warnings = []

    for code in (
        "RB0",
        "LB0",
        "FA1"
    ):
        total = sum(
            int(item["Qty"])
            for item in slots.get(code, [])
        )

        if total > 3:
            warnings.append(
                f"{code} has {total} units, "
                "exceeding its 3-part capacity."
            )

    return warnings


# -----------------------------------------
# DISPLAY CART MAP
# -----------------------------------------

def show_cart_map(rows):
    if any(
        item["Part Number"] == "CHECK"
        or item["Qty"] not in ("1", "2", "3")
        or item["Cart Position"] in (
            "CHECK",
            "UNMAPPED"
        )
        for item in rows
    ):
        st.warning(
            "Correct the flagged OCR values and "
            "unmapped positions to unlock the cart map."
        )
        return

    slots = slot_items(rows)

    known = (
        set(SLOT_SEEDS["left"])
        | set(SLOT_SEEDS["right"])
        | {"FA1"}
    )

    unknown = sorted(
        set(slots) - known
    )

    if unknown:
        st.error(
            "Unknown cart position(s): "
            + ", ".join(unknown)
        )
        return

    warnings = capacity_warnings(slots)

    if warnings:
        for warning in warnings:
            st.error(warning)
        return

    if not LEFT_IMAGE.is_file() or not RIGHT_IMAGE.is_file():
        st.error(
            "Save Left Side.png and Right Side.png "
            "in the same folder as app.py."
        )
        return

    st.header("Cart Map - Expected Parts")

    st.caption(
        "Light gray = Ordinary | "
        "Gray = Matte | "
        "Black = Glossy | "
        "Gold = Chrome | "
        "Green = Tall | "
        "Blue = Short"
    )

    left_column, right_column = st.columns(2)

    with left_column:
        st.subheader("Left Side")

        st.image(
            draw_cart(
                LEFT_IMAGE,
                "left",
                slots
            ),
            use_container_width=True
        )

    with right_column:
        st.subheader("Right Side")

        st.image(
            draw_cart(
                RIGHT_IMAGE,
                "right",
                slots
            ),
            use_container_width=True
        )

    # FA1 is at the front of the cart
    st.subheader("Front")

    if slots.get("FA1"):
        for part in slots["FA1"]:
            spec = str(
                part["Finish / Type"]
            ).strip()

            detail = (
                f" ({spec})"
                if spec
                else ""
            )

            st.write(
                f"**{part['Description']}**"
                f"{detail} — QTY {part['Qty']}"
            )
    else:
        st.caption(
            "No front parts required for this pick sheet."
        )

    # Keep part numbers accessible for checking
    with st.expander(
        "View all occupied positions and part numbers"
    ):
        details = []

        for code, items in sorted(slots.items()):
            for item in items:
                details.append({
                    "Cart Position": code,
                    "Part Number": item["Part Number"],
                    "Description": item["Description"],
                    "Quantity": item["Qty"],
                    "Finish / Type": item["Finish / Type"]
                })

        st.dataframe(
            pd.DataFrame(details),
            hide_index=True,
            use_container_width=True
        )

        st.caption(
            "Through-cart RD/LD parts appear on both "
            "sides but retain their original quantity."
        )


# -----------------------------------------
# LOAD EXCEL FILE
# -----------------------------------------

if not PARTS_FILE.exists():
    st.error(
        "Put Part Numbers.xlsx in the same folder as app.py."
    )
    st.stop()

try:
    master_parts = load_master(
        PARTS_FILE
    )

    if not master_parts:
        raise ValueError(
            "No part numbers found."
        )

except Exception as exc:
    st.error(
        f"Excel error: {exc}"
    )
    st.stop()

st.caption(
    f"Master reference: "
    f"{len(master_parts)} valid part numbers."
)


# -----------------------------------------
# UPLOAD PICK SHEET
# -----------------------------------------

uploaded = st.file_uploader(
    "Upload a pick sheet",
    type=["jpg", "jpeg", "png"]
)

if uploaded is not None:
    data = uploaded.getvalue()

    with st.spinner("Reading pick sheet..."):
        sequences, preview = process_sheet(data)

    if not sequences:
        st.error(
            "No tables detected. "
            "Try a clearer, upright photograph."
        )
        st.stop()

    st.header("OCR Results")

    columns = st.columns(
        min(2, len(sequences))
    )

    scan_id = sha1(
        data
    ).hexdigest()[:12]

    all_rows = []
    errors_found = False

    for index, raw_rows in enumerate(sequences):
        sequence = index + 1

        with columns[index % len(columns)]:
            st.subheader(
                f"Sequence {sequence}"
            )

            st.caption(
                f"{len(raw_rows)} rows detected"
            )

            if not raw_rows:
                st.error(
                    "No rows detected."
                )

                errors_found = True
                continue

            normalized = []
            auto_count = 0

            for row in raw_rows:
                part, status = match_part(
                    row["Part Number"],
                    master_parts
                )

                if status == "auto":
                    auto_count += 1

                normalized.append({
                    "Part Number": part,
                    "Quantity": row["Quantity"]
                })

            edited = st.data_editor(
                pd.DataFrame(normalized),
                key=(
                    f"audit_{scan_id}_"
                    f"sequence_{sequence}"
                ),
                hide_index=True,
                num_rows="fixed",
                use_container_width=True,
                height=min(
                    550,
                    40 + len(raw_rows) * 36
                ),
                column_config={
                    "Part Number": (
                        st.column_config.SelectboxColumn(
                            "Part Number",
                            options=(
                                ["CHECK"]
                                + sorted(master_parts)
                            ),
                            required=True
                        )
                    ),

                    "Quantity": (
                        st.column_config.TextColumn(
                            "Quantity"
                        )
                    )
                }
            )

            corrected = edited.to_dict(
                "records"
            )

            if auto_count:
                st.caption(
                    f"Automatically corrected "
                    f"{auto_count} part number(s)."
                )

            problems = []

            for i, row in enumerate(
                corrected,
                start=1
            ):
                part = str(
                    row["Part Number"]
                ).strip()

                qty = str(
                    row["Quantity"]
                ).strip()

                if part not in master_parts:
                    problems.append(
                        f"Row {i}: Invalid part number."
                    )

                if qty not in ("1", "2", "3"):
                    problems.append(
                        f"Row {i}: Check quantity."
                    )

                info = master_parts.get(
                    part,
                    {}
                )

                all_rows.append({
                    "Sequence": sequence,
                    "Part Number": part,
                    "Qty": qty,
                    "Cart Position": (
                        position_text(
                            part,
                            sequence,
                            master_parts
                        )
                        if part in master_parts
                        else "CHECK"
                    ),
                    "Finish / Type": (
                        info.get("color")
                        or info.get("spec")
                        or ""
                    ),
                    "Description": info.get(
                        "description",
                        ""
                    )
                })

            if problems:
                errors_found = True

                st.warning(
                    f"{len(problems)} value(s) need checking."
                )

                for problem in problems:
                    st.caption(problem)

            else:
                st.success(
                    "All values match the reference rules."
                )

    # -----------------------------------------
    # CART POSITION PREVIEW
    # -----------------------------------------

    st.header("Cart Position Preview")

    st.dataframe(
        pd.DataFrame(all_rows),
        hide_index=True,
        use_container_width=True,
        height=min(
            600,
            40 + len(all_rows) * 35
        )
    )

    # -----------------------------------------
    # VISUAL CART MAP
    # -----------------------------------------

    if errors_found:
        st.warning(
            "Correct the flagged OCR values "
            "to unlock the cart map."
        )

    show_cart_map(all_rows)

    # -----------------------------------------
    # DEBUGGING
    # -----------------------------------------

    with st.expander(
        "View Detected Row Boundaries"
    ):
        display_width = st.slider(
            "Image width",
            300,
            900,
            550,
            50
        )

        st.image(
            preview,
            width=display_width
        )
