#!/usr/bin/env python3
"""
Apply font sizes from Config sheet column D to all lottery tickets.

Usage:
    python apply_formatting.py loterie_2026_template_v5.xlsx
    python apply_formatting.py loterie.xlsx -o loterie_updated.xlsx
"""
import argparse, os, sys

def apply(input_path, output_path):
    from openpyxl import load_workbook
    from openpyxl.styles import Font
    from copy import copy

    print(f"  Loading {input_path}...")
    wb = load_workbook(input_path)
    cfg = wb['Config']

    # Read font sizes from Config column D (rows 4-17)
    sizes = {}
    for row in range(4, 18):
        val = cfg.cell(row=row, column=4).value
        if val is not None:
            sizes[row] = int(val)
    print(f"  Font sizes from Config: {sizes}")

    if not sizes:
        print("  ERROR: No font sizes found in column D. Nothing to do.")
        return

    # Mapping: Config row → (font_name, bold, [(row_offset, col_offset), ...])
    # row_offset/col_offset are relative to ticket block base (br, bc)
    FONT_MAP = {
        4:  ("Arial",              True,  [(1, 0)]),              # School FR
        5:  ("Arial",              True,  [(1, 4)]),              # School NO
        6:  ("Arial",              False, [(3, 0)]),              # Desc FR
        7:  ("Arial",              False, [(3, 4)]),              # Desc NO
        8:  ("Arial",              False, [(4, 4)]),              # Trekning/Date
        9:  ("Century Schoolbook", True,  [(6, 6)]),              # Price
        10: ("Arial",              False, [(6, 0)]),              # Results FR
        11: ("Arial",              False, [(6, 4)]),              # Results NO
        13: ("Arial",              False, [(4, 0)]),              # Nom label
        14: ("Arial",              False, [(5, 0)]),              # Tel label
        15: ("Arial",              False, [(4, 4)]),              # Trekning prefix (same cell as 8)
        17: ("Arial",              True,  [(1, 3)]),              # "med" connector
    }

    TICKETS_PER_SHEET = 200
    TICKETS_ACROSS = 25
    TICKET_ROWS = 8
    ROWS_PER_BLOCK = 8
    COLS_PER_TICKET = 8

    ticket_sheets = [s for s in wb.sheetnames if s != 'Config']
    total_cells = 0

    print(f"  Applying to {len(ticket_sheets)} sheets...")
    for si, sheet_name in enumerate(ticket_sheets):
        ws = wb[sheet_name]

        for block_row in range(TICKET_ROWS):
            for col_pos in range(TICKETS_ACROSS):
                br = block_row * ROWS_PER_BLOCK + 1
                bc = col_pos * COLS_PER_TICKET + 1

                for cfg_row, new_size in sizes.items():
                    if cfg_row not in FONT_MAP:
                        continue
                    font_name, bold, positions = FONT_MAP[cfg_row]

                    for row_off, col_off in positions:
                        cell = ws.cell(row=br + row_off, column=bc + col_off)
                        if cell.value is not None:
                            old_font = cell.font
                            cell.font = Font(
                                name=font_name,
                                bold=bold,
                                size=new_size,
                                italic=old_font.italic if old_font else False,
                                color=old_font.color if old_font else None,
                            )
                            total_cells += 1

        if (si + 1) % 10 == 0 or si == len(ticket_sheets) - 1:
            print(f"    ...{si+1}/{len(ticket_sheets)} sheets done")

    print(f"  Updated {total_cells} cells across {len(ticket_sheets)} sheets")
    print(f"  Saving to {output_path}...")
    wb.save(output_path)

    # Deduplicate images (openpyxl re-embeds copies on save)
    import zipfile, shutil, hashlib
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
        description="Apply font sizes from Config column D to all lottery tickets")
    parser.add_argument("input", help="Input .xlsx file")
    parser.add_argument("-o", "--output", default=None,
                        help="Output file (default: overwrites input)")
    args = parser.parse_args()

    output = args.output or args.input
    apply(args.input, output)


if __name__ == "__main__":
    main()
