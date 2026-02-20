"""
Certificate Builder
===================
Generate certificates in bulk from an Excel file and a template image.
Name fields use GreatVibes font; Department/class fields use Aloevera font.

Usage:
    streamlit run app.py
"""

import io
import os
import re
import zipfile

import pandas as pd
import streamlit as st
from PIL import Image, ImageDraw, ImageFont
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas as pdf_canvas


# ── Constants ────────────────────────────────────────────────────────────────

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
FONT_DIR = os.path.join(SCRIPT_DIR, "fonts")

# Available fonts: display_name -> (reportlab_name, filename)
FONTS = {
    "GreatVibes": ("GreatVibes", "GreatVibes-Regular.ttf"),
    "Aloevera-Light": ("AloeveraLight", "Aloevera-Light.otf"),
}


# ── Font helpers ─────────────────────────────────────────────────────────────


def _get_font_path(font_key: str) -> str | None:
    """Return the full path for a font key, or None if missing."""
    if font_key not in FONTS:
        return None
    _, filename = FONTS[font_key]
    path = os.path.join(FONT_DIR, filename)
    return path if os.path.exists(path) else None


def _check_all_fonts() -> list[str]:
    """Return list of font keys that are missing."""
    return [k for k in FONTS if _get_font_path(k) is None]



# ── Data helpers ─────────────────────────────────────────────────────────────


def load_excel(uploaded) -> tuple:
    """Parse uploaded .xlsx, clean data, return (DataFrame, error_string)."""
    try:
        df = pd.read_excel(uploaded, engine="openpyxl")
    except Exception as e:
        return None, str(e)
    df.dropna(how="all", inplace=True)
    if df.empty:
        return None, "The Excel file contains no data rows."
    for c in df.select_dtypes(include="object"):
        df[c] = df[c].astype(str).str.strip().replace("nan", "")
    return df, None


def _safe(text: str) -> str:
    """Sanitize text for use in filenames."""
    t = re.sub(r"[^\w\s-]", "", str(text))
    return re.sub(r"\s+", "_", t.strip()) or "cert"


def _guess(keywords: list[str], cols: list[str]) -> str:
    """Guess which column matches keywords."""
    for kw in keywords:
        for c in cols:
            if kw in c.lower():
                return c
    return cols[0]


# ── Preview (PIL) ────────────────────────────────────────────────────────────


def _draw_aligned_text(draw, text, x, y, font, alignment, color):
    """Draw text on PIL ImageDraw respecting alignment."""
    bbox = draw.textbbox((0, 0), text, font=font)
    tw = bbox[2] - bbox[0]
    if alignment == "center":
        x -= tw // 2
    elif alignment == "right":
        x -= tw
    draw.text((x, y), text, font=font, fill=color)


def _auto_fit_font(font_path: str, text: str, base_size: int, max_width: int):
    """Return a font scaled down so text fits within max_width."""
    if max_width <= 0:
        # No constraint — return font at base size
        try:
            return ImageFont.truetype(font_path, base_size)
        except Exception:
            return ImageFont.load_default()

    # Quick check: if text already fits at base size, skip shrinking loop
    try:
        font = ImageFont.truetype(font_path, base_size)
    except Exception:
        return ImageFont.load_default()
    bbox = font.getbbox(text)
    if (bbox[2] - bbox[0]) <= max_width:
        return font

    fs = base_size
    while fs > 10:
        try:
            font = ImageFont.truetype(font_path, fs)
        except Exception:
            return ImageFont.load_default()
        bbox = font.getbbox(text)
        tw = bbox[2] - bbox[0]
        if tw <= max_width:
            return font
        fs -= 2  # step down by 2px

    try:
        return ImageFont.truetype(font_path, fs)
    except Exception:
        return ImageFont.load_default()


def _preview(
    template: Image.Image, fields: list[dict], row: dict,
    overrides: dict | None = None,
) -> Image.Image:
    """Render preview image with text fields overlaid on the template.

    overrides: optional dict mapping field label -> {"font_size": int}
               to override font size for specific fields on this row.
    """
    img = template.copy()
    draw = ImageDraw.Draw(img)

    for f in fields:
        col = f.get("column")
        if not col or col not in row:
            continue
        text = str(row[col]).strip()
        if not text or text == "nan":
            continue

        x_pos = int(f["x"])
        y_pos = int(f["y"])
        fs = int(f["font_size"])
        max_width = int(f.get("max_width", 0))

        # Apply per-row overrides if present
        label = f.get("label", "")
        if overrides and label in overrides:
            ov = overrides[label]
            if "x" in ov:
                x_pos = int(ov["x"])
            if "y" in ov:
                y_pos = int(ov["y"])
            if "font_size" in ov:
                fs = int(ov["font_size"])
            if "max_width" in ov:
                max_width = int(ov["max_width"])

        font_path = _get_font_path(f.get("font", "GreatVibes"))
        font = _auto_fit_font(font_path, text, fs, max_width)

        _draw_aligned_text(
            draw,
            text,
            x_pos,
            y_pos,
            font,
            f.get("alignment", "center"),
            f.get("color", "#000000"),
        )

    return img


# ── PDF generation (ReportLab) ───────────────────────────────────────────────


def _make_pdf(
    tpl_bytes: bytes,
    size: tuple,
    fields: list[dict],
    row: dict,
    overrides: dict | None = None,
) -> bytes:
    """Generate one PDF certificate using PIL for text rendering."""
    w, h = size

    # Render text onto template using PIL (supports TTF + OTF)
    tpl_img = Image.open(io.BytesIO(tpl_bytes)).convert("RGB")
    rendered = _preview(tpl_img, fields, row, overrides)

    # Write rendered image into a PDF page
    img_buf = io.BytesIO()
    rendered.save(img_buf, format="PNG")
    img_buf.seek(0)

    pdf_buf = io.BytesIO()
    c = pdf_canvas.Canvas(pdf_buf, pagesize=(w, h))
    c.drawImage(ImageReader(img_buf), 0, 0, w, h)
    c.save()
    pdf_buf.seek(0)
    return pdf_buf.getvalue()


def _generate_zip(
    tpl_bytes: bytes,
    size: tuple,
    fields: list[dict],
    df: pd.DataFrame,
    name_col: str,
    dept_col: str,
    all_overrides: dict | None = None,
) -> bytes:
    """Generate all PDF certificates and return ZIP bytes.

    all_overrides: dict mapping row index -> {field_label: {"font_size": int}}
    """
    zbuf = io.BytesIO()
    total = len(df)
    bar = st.progress(0, text="Starting...")

    seen: dict[str, int] = {}

    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
        for i, (_, row) in enumerate(df.iterrows()):
            rd = row.to_dict()
            row_ov = all_overrides.get(i) if all_overrides else None
            pdf = _make_pdf(tpl_bytes, size, fields, rd, row_ov)

            # Build filename
            np = _safe(rd.get(name_col, f"cert_{i + 1}"))
            dp = _safe(rd.get(dept_col, ""))
            fname = f"{np}_{dp}.pdf" if dp else f"{np}.pdf"

            # Deduplicate
            if fname in seen:
                seen[fname] += 1
                base, ext = os.path.splitext(fname)
                fname = f"{base}_{seen[fname]}{ext}"
            else:
                seen[fname] = 0

            zf.writestr(fname, pdf)
            bar.progress((i + 1) / total, text=f"Generated {i + 1} / {total}")

    bar.progress(1.0, text=f"Done! {total} certificates generated.")
    zbuf.seek(0)
    return zbuf.getvalue()


# ── Streamlit UI ─────────────────────────────────────────────────────────────


def main():
    st.set_page_config(page_title="Certificate Builder", layout="wide")
    st.title("Certificate Builder")
    st.caption(
        "Generate certificates in bulk from an Excel file and a template image."
    )

    # ── Font check ────────────────────────────────────────────────────────
    missing = _check_all_fonts()
    if missing:
        st.error(
            f"Missing font files in `fonts/` folder: "
            f"{', '.join(FONTS[k][1] for k in missing)}"
        )
        st.info("Place the font .ttf files in the `fonts/` directory and reload.")
        st.stop()

    font_names = list(FONTS.keys())

    # ── Sidebar ───────────────────────────────────────────────────────────
    with st.sidebar:
        st.header("Workflow")
        st.markdown(
            "1. **Upload** template & Excel\n"
            "2. **Map** columns\n"
            "3. **Position** fields & preview\n"
            "4. **Generate** & download ZIP"
        )
        st.divider()
        st.markdown("**Fonts:** GreatVibes (Name), Aloevera (Class)")

    # ── Step 1 — Upload ───────────────────────────────────────────────────
    st.header("Step 1 — Upload Files")
    c1, c2 = st.columns(2)

    # Certificate template: upload or select built-in
    with c1:
        tpl_option = st.radio(
            "Certificate template",
            ["Select template", "Upload template"],
            horizontal=True,
        )
        tpl_bytes = None
        if tpl_option == "Select template":
            builtin_path = os.path.join(SCRIPT_DIR, "sample", "gvn_cert.png")
            if os.path.exists(builtin_path):
                tpl_bytes = open(builtin_path, "rb").read()
                st.image(tpl_bytes, caption="gvn_cert.png", width=300)
            else:
                st.error("gvn_cert.png not found in sample/ folder.")
        else:
            tpl_file = st.file_uploader(
                "Upload template (PNG / JPG)", type=["png", "jpg", "jpeg"]
            )
            if tpl_file:
                tpl_bytes = tpl_file.read()

    with c2:
        xl_file = st.file_uploader("Student data (.xlsx)", type=["xlsx"])

    if not tpl_bytes or not xl_file:
        st.info("Select/upload a template and upload Excel to continue.")
        st.stop()

    tpl_img = Image.open(io.BytesIO(tpl_bytes)).convert("RGB")
    W, H = tpl_img.size

    df, err = load_excel(xl_file)
    if err:
        st.error(f"Excel error: {err}")
        st.stop()

    st.success(
        f"Template **{W} x {H}** px  —  "
        f"Excel **{len(df)} rows**, columns: {', '.join(df.columns)}"
    )
    with st.expander("Preview Excel data"):
        st.dataframe(df.head(10), use_container_width=True)

    # ── Step 2 — Map Columns ──────────────────────────────────────────────
    st.header("Step 2 — Map Columns")
    cols = list(df.columns)
    mc1, mc2 = st.columns(2)
    with mc1:
        name_col = st.selectbox(
            "Name column",
            cols,
            index=cols.index(_guess(["name", "student"], cols)),
        )
    with mc2:
        dept_col = st.selectbox(
            "Department column",
            cols,
            index=cols.index(_guess(["department", "dept", "branch", "course"], cols)),
        )
    if name_col == dept_col:
        st.warning("Name and Department should map to different columns.")

    # ── Step 3 — Position & Preview ───────────────────────────────────────
    st.header("Step 3 — Position Fields & Preview")

    n_fields = st.number_input("Number of text fields", 1, 10, 2)
    tabs = st.tabs([f"Field {i + 1}" for i in range(n_fields)])

    fields: list[dict] = []
    for i, tab in enumerate(tabs):
        with tab:
            # Defaults: Field 1 = Name (GreatVibes), Field 2 = Dept (Aloevera)
            defaults = {
                0: ("Name", name_col, W // 2, int(H * 0.42), 70, "GreatVibes"),
                1: ("Department", dept_col, W // 2, int(H * 0.55), 45, "Aloevera-Light"),
            }
            lbl_d, col_d, x_d, y_d, fs_d, font_d = defaults.get(
                i, (f"Field {i + 1}", cols[0], W // 2, int(H * 0.5), 40, "Aloevera-Light")
            )

            a, b = st.columns(2)
            with a:
                lbl = st.text_input("Label", lbl_d, key=f"lbl{i}")
                column = st.selectbox(
                    "Excel column",
                    cols,
                    index=cols.index(col_d) if col_d in cols else 0,
                    key=f"col{i}",
                )
            with b:
                font_choice = st.selectbox(
                    "Font",
                    font_names,
                    index=font_names.index(font_d),
                    key=f"font{i}",
                )
                align = st.selectbox(
                    "Alignment",
                    ["center", "left", "right"],
                    key=f"al{i}",
                )
                color = st.color_picker("Text color", "#000000", key=f"clr{i}")

            max_fs = max(500, H // 5)  # scale with template resolution
            cx, cy, cfs = st.columns(3)
            with cx:
                x = st.slider("X position", 0, W, x_d, key=f"x{i}")
            with cy:
                y = st.slider("Y position", 0, H, y_d, key=f"y{i}")
            with cfs:
                fs = st.slider("Font size", 10, max_fs, fs_d, key=f"fs{i}")

            max_w = st.slider(
                "Max text width (decrease to constrain long names)",
                100, W, W, key=f"mw{i}",
            )

            fields.append(
                dict(
                    label=lbl,
                    column=column,
                    x=x,
                    y=y,
                    font_size=fs,
                    color=color,
                    alignment=align,
                    font=font_choice,
                    max_width=max_w,
                )
            )

    # Live preview
    st.subheader("Live Preview")
    prev_idx = st.slider("Preview row", 0, len(df) - 1, 0)
    row_data = df.iloc[prev_idx].to_dict()

    # Get per-row overrides from session state
    if "row_overrides" not in st.session_state:
        st.session_state.row_overrides = {}
    all_overrides = st.session_state.row_overrides

    current_ov = all_overrides.get(prev_idx)
    preview_img = _preview(tpl_img, fields, row_data, current_ov)
    st.image(preview_img, use_container_width=True)

    with st.expander("Selected row data"):
        st.json({k: str(v) for k, v in row_data.items()})

    # ── Step 4 — Per-Student Adjustments ──────────────────────────────────
    st.header("Step 4 — Per-Student Adjustments")
    st.caption(
        "Edit **X, Y, Font Size, Max Width** per student. "
        "Values start with the global defaults from Step 3. "
        "Changes override that student only."
    )

    name_field = next((f for f in fields if f["label"] == "Name"), None)
    if not name_field:
        st.warning("No field labelled **Name** found — add one in Step 3.")
    else:
        default_x = int(name_field["x"])
        default_y = int(name_field["y"])
        default_fs = int(name_field["font_size"])
        default_mw = int(name_field.get("max_width", W))

        edit_data = []
        for idx, (_, row) in enumerate(df.iterrows()):
            name_val = str(row.get(name_col, "")).strip()
            existing = all_overrides.get(idx, {}).get("Name", {})
            edit_data.append({
                "Row": idx + 1,
                "Name": name_val,
                "X": int(existing.get("x", default_x)),
                "Y": int(existing.get("y", default_y)),
                "Font Size": int(existing.get("font_size", default_fs)),
                "Max Width": int(existing.get("max_width", default_mw)),
            })

        edit_df = pd.DataFrame(edit_data)
        edited = st.data_editor(
            edit_df,
            column_config={
                "Row": st.column_config.NumberColumn(disabled=True),
                "Name": st.column_config.TextColumn(disabled=True),
                "X": st.column_config.NumberColumn(
                    min_value=0, max_value=W, step=10,
                ),
                "Y": st.column_config.NumberColumn(
                    min_value=0, max_value=H, step=10,
                ),
                "Font Size": st.column_config.NumberColumn(
                    min_value=10, max_value=max(500, H // 5), step=5,
                ),
                "Max Width": st.column_config.NumberColumn(
                    min_value=100, max_value=W, step=10,
                ),
            },
            use_container_width=True,
            hide_index=True,
            key="name_editor",
        )

        # Save overrides back to session state
        new_overrides = {}
        for _, erow in edited.iterrows():
            idx = int(erow["Row"]) - 1
            ov = {}
            if int(erow["X"]) != default_x:
                ov["x"] = int(erow["X"])
            if int(erow["Y"]) != default_y:
                ov["y"] = int(erow["Y"])
            if int(erow["Font Size"]) != default_fs:
                ov["font_size"] = int(erow["Font Size"])
            if int(erow["Max Width"]) != default_mw:
                ov["max_width"] = int(erow["Max Width"])
            if ov:
                new_overrides[idx] = {"Name": ov}
        st.session_state.row_overrides = new_overrides

        if new_overrides:
            st.info(f"{len(new_overrides)} student(s) have custom overrides.")

    # ── Step 5 — Generate & Download ──────────────────────────────────────
    st.header("Step 5 — Generate & Download")
    st.write(f"Ready to generate **{len(df)}** PDF certificates.")

    if st.button("Generate All Certificates", type="primary"):
        zip_data = _generate_zip(
            tpl_bytes, (W, H), fields, df, name_col, dept_col,
            all_overrides=st.session_state.row_overrides,
        )
        st.download_button(
            label="Download certificates.zip",
            data=zip_data,
            file_name="certificates.zip",
            mime="application/zip",
        )


if __name__ == "__main__":
    main()
