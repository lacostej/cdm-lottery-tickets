#!/usr/bin/env python3
"""
Propagate layout from the first ticket sheet to all other ticket sheets.

Copies column widths, row heights, and (optionally) font sizes from Config D column.

Usage:
    python propagate_layout.py loterie_2026_template_v5.xlsx
    python propagate_layout.py loterie.xlsx -o loterie_updated.xlsx
    python propagate_layout.py loterie.xlsx --fonts   # also apply font sizes from Config D
"""
import argparse, os, sys, zipfile, shutil, hashlib


def propagate(input_path, output_path, apply_fonts=False):
    from openpyxl import load_workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    print(f"  Loading {input_path}...")
    wb = load_workbook(input_path)

    ticket_sheets = [s for s in wb.sheetnames if s != 'Config']
    if len(ticket_sheets) < 2:
        print("  Only one ticket sheet — nothing to propagate.")
        return

    source = wb[ticket_sheets[0]]
    print(f"  Source sheet: '{ticket_sheets[0]}'")

    # Read column widths from source
    col_widths = {}
    for col_letter, dim in source.column_dimensions.items():
        if dim.width is not None:
            col_widths[col_letter] = dim.width
    print(f"  Columns with custom widths: {len(col_widths)}")

    # Read row heights from source
    row_heights = {}
    for row_num, dim in source.row_dimensions.items():
        if dim.height is not None:
            row_heights[row_num] = dim.height
    print(f"  Rows with custom heights: {len(row_heights)}")

    # Apply to all other sheets
    for i, sheet_name in enumerate(ticket_sheets[1:]):
        ws = wb[sheet_name]

        for col_letter, width in col_widths.items():
            ws.column_dimensions[col_letter].width = width

        for row_num, height in row_heights.items():
            ws.row_dimensions[row_num].height = height

        if (i + 1) % 10 == 0:
            print(f"    ...{i+1}/{len(ticket_sheets)-1} sheets done")

    print(f"  Propagated to {len(ticket_sheets)-1} sheets")

    # Optionally apply font sizes from Config
    if apply_fonts:
        print("  Applying font sizes from Config column D...")
        cfg = wb['Config']
        sizes = {}
        for row in range(4, 18):
            val = cfg.cell(row=row, column=4).value
            if val is not None:
                sizes[row] = int(val)

        if sizes:
            FONT_MAP = {
                4:  ("Arial",              True,  [(1, 0)]),
                5:  ("Arial",              True,  [(1, 4)]),
                6:  ("Arial",              False, [(3, 0)]),
                7:  ("Arial",              False, [(3, 4)]),
                8:  ("Arial",              False, [(4, 4)]),
                9:  ("Century Schoolbook", True,  [(6, 6)]),
                10: ("Arial",              False, [(6, 0)]),
                11: ("Arial",              False, [(6, 4)]),
                13: ("Arial",              False, [(4, 0)]),
                14: ("Arial",              False, [(5, 0)]),
                15: ("Arial",              False, [(4, 4)]),
                17: ("Arial",              True,  [(1, 3)]),
            }
            ROWS_PER_BLOCK = 8
            COLS_PER_TICKET = 8
            total_cells = 0
            for sheet_name in ticket_sheets:
                ws = wb[sheet_name]
                for block_row in range(8):
                    for col_pos in range(25):
                        br = block_row * ROWS_PER_BLOCK + 1
                        bc = col_pos * COLS_PER_TICKET + 1
                        for cfg_row, new_size in sizes.items():
                            if cfg_row not in FONT_MAP:
                                continue
                            font_name, bold, positions = FONT_MAP[cfg_row]
                            for row_off, col_off in positions:
                                cell = ws.cell(row=br+row_off, column=bc+col_off)
                                if cell.value is not None:
                                    cell.font = Font(
                                        name=font_name, bold=bold, size=new_size,
                                        italic=cell.font.italic if cell.font else False,
                                        color=cell.font.color if cell.font else None,
                                    )
                                    total_cells += 1
            print(f"  Updated {total_cells} font cells")

    print(f"  Saving to {output_path}...")
    wb.save(output_path)

    # Deduplicate images
    tmp_dir = output_path + '_dedup_tmp'
    if os.path.exists(tmp_dir):
        shutil.rmtree(tmp_dir)
    os.makedirs(tmp_dir)
    with zipfile.ZipFile(output_path, 'r') as z:
        z.extractall(tmp_dir)
    media_dir = os.path.join(tmp_dir, 'xl', 'media')
    if os.path.exists(media_dir):
        hash_map = {}
        file_to_canonical = {}
        for img_name in sorted(os.listdir(media_dir)):
            path = os.path.join(media_dir, img_name)
            h = hashlib.md5(open(path, 'rb').read()).hexdigest()
            if h not in hash_map:
                hash_map[h] = img_name
            file_to_canonical[img_name] = hash_map[h]
        deleted = 0
        for img_name, canonical in file_to_canonical.items():
            if img_name != canonical:
                os.remove(os.path.join(media_dir, img_name))
                deleted += 1
        rels_dir = os.path.join(tmp_dir, 'xl', 'drawings', '_rels')
        if os.path.exists(rels_dir):
            for rels_file in sorted(os.listdir(rels_dir)):
                if not rels_file.endswith('.rels'):
                    continue
                path = os.path.join(rels_dir, rels_file)
                content = open(path, 'r').read()
                new_content = content
                for img_name, canonical in file_to_canonical.items():
                    if img_name != canonical:
                        new_content = new_content.replace(
                            f'media/{img_name}', f'media/{canonical}')
                if new_content != content:
                    open(path, 'w').write(new_content)
        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for root, dirs, files in os.walk(tmp_dir):
                for f in files:
                    full = os.path.join(root, f)
                    arcname = os.path.relpath(full, tmp_dir)
                    zout.write(full, arcname)
        shutil.rmtree(tmp_dir)
        if deleted > 0:
            print(f"  Deduplicated {deleted} images → {len(hash_map)} unique")

    size_mb = os.path.getsize(output_path) / (1024 * 1024)
    print(f"  Done! ({size_mb:.1f} MB)")


def main():
    parser = argparse.ArgumentParser(
        description="Propagate layout from first ticket sheet to all others")
    parser.add_argument("input", help="Input .xlsx file")
    parser.add_argument("-o", "--output", default=None,
                        help="Output file (default: overwrites input)")
    parser.add_argument("--fonts", action="store_true",
                        help="Also apply font sizes from Config column D")
    args = parser.parse_args()
    output = args.output or args.input
    propagate(args.input, output, args.fonts)


if __name__ == "__main__":
    main()
