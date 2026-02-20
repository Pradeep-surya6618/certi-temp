"""
Create sample data files for Certificate Builder.

Generates:
  sample/sample_data.xlsx  — Excel file with Name and Department columns
  sample/sample_template.png — Placeholder certificate template image

Usage:
    python create_sample.py
"""

import os

import pandas as pd
from PIL import Image, ImageDraw, ImageFont


def create_sample_excel(path: str):
    """Create a sample Excel file with student data."""
    data = {
        "Name": [
            "Alice Johnson",
            "Bob Smith",
            "Charlie Brown",
            "Diana Prince",
            "Edward Norton",
            "Fiona Apple",
            "George Lucas",
            "Hannah Montana",
            "Ivan Petrov",
            "Julia Roberts",
        ],
        "Department": [
            "Computer Science",
            "Electrical Engineering",
            "Mechanical Engineering",
            "Information Technology",
            "Civil Engineering",
            "Computer Science",
            "Electronics & Communication",
            "Mechanical Engineering",
            "Information Technology",
            "Civil Engineering",
        ],
        "Roll Number": [
            "CS001", "EE002", "ME003", "IT004", "CE005",
            "CS006", "EC007", "ME008", "IT009", "CE010",
        ],
    }
    df = pd.DataFrame(data)
    df.to_excel(path, index=False)
    print(f"  Created {path}")


def create_sample_template(path: str):
    """Create a placeholder certificate template image."""
    w, h = 1600, 1130
    img = Image.new("RGB", (w, h), "#FFF8E7")
    draw = ImageDraw.Draw(img)

    # Outer border
    draw.rectangle([30, 30, w - 30, h - 30], outline="#B8860B", width=4)
    # Inner border
    draw.rectangle([45, 45, w - 45, h - 45], outline="#B8860B", width=2)

    # Corner decorations (simple L-shapes)
    corner_len = 60
    for cx, cy, dx, dy in [
        (55, 55, 1, 1),
        (w - 55, 55, -1, 1),
        (55, h - 55, 1, -1),
        (w - 55, h - 55, -1, -1),
    ]:
        draw.line(
            [(cx, cy), (cx + corner_len * dx, cy)], fill="#B8860B", width=3
        )
        draw.line(
            [(cx, cy), (cx, cy + corner_len * dy)], fill="#B8860B", width=3
        )

    # Try to use a reasonable font for header text
    try:
        title_font = ImageFont.truetype("arial.ttf", 52)
        subtitle_font = ImageFont.truetype("arial.ttf", 28)
        body_font = ImageFont.truetype("arial.ttf", 20)
    except Exception:
        title_font = ImageFont.load_default()
        subtitle_font = title_font
        body_font = title_font

    # Header
    draw.text(
        (w // 2, 100),
        "CERTIFICATE",
        fill="#B8860B",
        font=title_font,
        anchor="mt",
    )
    draw.text(
        (w // 2, 165),
        "OF ACHIEVEMENT",
        fill="#8B7355",
        font=subtitle_font,
        anchor="mt",
    )

    # Decorative line under header
    draw.line([(200, 210), (w - 200, 210)], fill="#B8860B", width=2)

    # Body text
    draw.text(
        (w // 2, 270),
        "This is to certify that",
        fill="#555555",
        font=body_font,
        anchor="mt",
    )

    # Placeholder area for name (dotted line)
    draw.line([(400, 520), (w - 400, 520)], fill="#CCCCCC", width=1)

    # Placeholder text for department area
    draw.text(
        (w // 2, 650),
        "from the Department of",
        fill="#555555",
        font=body_font,
        anchor="mt",
    )
    draw.line([(400, 700), (w - 400, 700)], fill="#CCCCCC", width=1)

    # Footer
    draw.text(
        (w // 2, 900),
        "has successfully completed the program requirements.",
        fill="#555555",
        font=body_font,
        anchor="mt",
    )

    # Signature lines
    draw.line([(150, 1020), (450, 1020)], fill="#999999", width=1)
    draw.text((300, 1030), "Signature", fill="#999999", font=body_font, anchor="mt")

    draw.line([(w - 450, 1020), (w - 150, 1020)], fill="#999999", width=1)
    draw.text(
        (w - 300, 1030), "Date", fill="#999999", font=body_font, anchor="mt"
    )

    # Decorative line above footer
    draw.line([(200, 870), (w - 200, 870)], fill="#B8860B", width=2)

    img.save(path, quality=95)
    print(f"  Created {path}")


def main():
    sample_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sample")
    os.makedirs(sample_dir, exist_ok=True)

    print("Creating sample files...")
    create_sample_excel(os.path.join(sample_dir, "sample_data.xlsx"))
    create_sample_template(os.path.join(sample_dir, "sample_template.png"))
    print("Done! Upload these files in the Certificate Builder app.")


if __name__ == "__main__":
    main()
