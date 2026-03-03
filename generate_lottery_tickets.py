#!/usr/bin/env python3
"""
Lottery Ticket Template Generator v2 — exact match to original layout
"""
import argparse, os, sys

def generate(total_tickets, start_number, logo_path, qr_url, output_path,
             logo_px=70, qr_px=55, logo_bw=False,
             margin_top=0.0, margin_bottom=0.0, margin_left=0.0, margin_right=0.0):
    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.drawing.image import Image as XlImage
    from copy import copy

    TICKETS_PER_SHEET = 200
    TICKETS_ACROSS = 25
    TICKET_ROWS = 8
    ROWS_PER_BLOCK = 8
    COLS_PER_TICKET = 11

    if total_tickets % TICKETS_PER_SHEET != 0:
        total_tickets = ((total_tickets // TICKETS_PER_SHEET) + 1) * TICKETS_PER_SHEET
        print(f"  Rounded up to {total_tickets}")

    end_number = start_number + total_tickets - 1

    # --- Prepare images ---
    qr_resized_path = None
    logo_resized_path = None

    # Check dependencies
    try:
        from PIL import Image as PILImage
    except ImportError:
        print("  ERROR: Pillow is required. Install with: pip install Pillow")
        sys.exit(1)
    try:
        import qrcode
    except ImportError:
        print("  ERROR: qrcode is required. Install with: pip install qrcode[pil]")
        sys.exit(1)

    # Generate QR code (high-res for print, displayed at qr_px)
    qr = qrcode.QRCode(version=1, box_size=12, border=1)
    qr.add_data(qr_url)
    qr.make(fit=True)
    qr_img = qr.make_image(fill_color="black", back_color="white")
    qr_resized_path = os.path.join(os.path.dirname(output_path) or ".", "_qr_small.png")
    qr_img.save(qr_resized_path)
    from PIL import Image as _PILCheck
    qr_actual = _PILCheck.open(qr_resized_path)
    print(f"  QR code: {qr_url} (file {qr_actual.size[0]}px, display {qr_px}px)")

    # Resize logo (keep high-res for print, max 300px; displayed at logo_px)
    PRINT_RES = 300
    if logo_path:
        if not os.path.exists(logo_path):
            print(f"  ERROR: Logo file not found: {logo_path}")
            sys.exit(1)
        logo_resized_path = os.path.join(os.path.dirname(output_path) or ".", "_logo_small.png")
        img = PILImage.open(logo_path).convert("RGBA")
        bg = PILImage.new("RGB", img.size, (255, 255, 255))
        bg.paste(img, mask=img.split()[3])
        # Resize to PRINT_RES (not display size) for crisp PDF output
        if max(bg.size) > PRINT_RES:
            bg = bg.resize((PRINT_RES, PRINT_RES), PILImage.LANCZOS)
        if logo_bw:
            gray = bg.convert('L')
            bg = gray.point(lambda x: 0 if x < 180 else 255, '1').convert('RGB')
        bg.save(logo_resized_path, optimize=True)
        bw_label = " [B&W]" if logo_bw else ""
        print(f"  Logo: {logo_path} (file {bg.size[0]}px, display {logo_px}px){bw_label}")
    else:
        print("  WARNING: No --logo provided. Tickets will have QR only, no sponsor logo.")

    wb = openpyxl.Workbook()

    # ========================
    # CONFIG SHEET
    # ========================
    cfg = wb.active
    cfg.title = "Config"
    cfg.sheet_properties.tabColor = "FF4472C4"

    h_font = Font(name="Arial", bold=True, size=14, color="1F4E79")
    l_font = Font(name="Arial", bold=True, size=11)
    v_font = Font(name="Arial", size=11, color="0000FF")
    n_font = Font(name="Arial", size=10, italic=True, color="666666")
    y_fill = PatternFill(start_color="FFFFF2CC", end_color="FFFFF2CC", fill_type="solid")

    cfg.column_dimensions['A'].width = 5
    cfg.column_dimensions['B'].width = 40
    cfg.column_dimensions['C'].width = 55
    cfg.column_dimensions['D'].width = 12
    cfg.column_dimensions['E'].width = 40

    cfg['B1'] = "LOTTERY TICKET TEMPLATE - CONFIGURATION"
    cfg['B1'].font = h_font
    cfg['B2'] = "Edit the BLUE values below. All tickets update automatically."
    cfg['B2'].font = n_font
    cfg['D3'] = "Font size"
    cfg['D3'].font = Font(name="Arial", bold=True, size=10, color="1F4E79")

    # Default font sizes per config row (matches original ticket layout)
    default_font_sizes = {
        4: 14, 5: 14, 6: 10, 7: 11, 8: 11, 9: 12,
        10: 9, 11: 9, 13: 10, 14: 10, 15: 11, 17: 9,
    }

    config_items = [
        (4,  "School name (French):",     "Lycée Français René Cassin"),
        (5,  "School name (Norwegian):",  "Den Franske Skolen"),
        (6,  "Lottery desc (French):",    'Loterie organisée pour la "Classe de mer CM1"'),
        (7,  "Lottery desc (Norwegian):", 'Lotteri "Skoletur til Frankrike 4. klasse"'),
        (8,  "Draw date:",                "30. avril 2026"),
        (9,  "Ticket price:",             "kr. 40,-"),
        (10, "Results text (French):",    "Résultats sur  www.lfo.no"),
        (11, "Results text (Norwegian):", "resultat på  www.lfo.no"),
        (12, "QR code URL:",             qr_url),
        (13, "Buyer name label:",         "Nom: __________________________________"),
        (14, "Buyer phone label:",        "Tel.: ___________________________________"),
        (15, "Draw label prefix:",        "Trekning  : "),
        (16, "Total tickets:",            total_tickets),
        (17, "Connector word:",           "med"),
    ]
    for row_num, label, value in config_items:
        cfg.cell(row=row_num, column=2, value=label).font = l_font
        c = cfg.cell(row=row_num, column=3, value=value)
        c.font = v_font
        c.fill = y_fill
        # Add font size in column D if applicable
        if row_num in default_font_sizes:
            d = cfg.cell(row=row_num, column=4, value=default_font_sizes[row_num])
            d.font = v_font
            d.fill = y_fill

    cfg['B19'] = "INSTRUCTIONS"
    cfg['B19'].font = Font(name="Arial", bold=True, size=12, color="1F4E79")
    instructions = [
        "1. Edit any BLUE value above → all tickets update instantly.",
        "2. To change font sizes: edit column D, then run:",
        "   python apply_formatting.py <this_file.xlsx>",
        "3. To change sponsor logo or QR: re-run generate_lottery_tickets.py",
        "4. Save as .xlsx to preserve formulas.",
        f"5. Generated: --tickets {total_tickets} --start {start_number}",
    ]
    for i, t in enumerate(instructions):
        cfg.cell(row=20 + i, column=2, value=t).font = n_font

    if logo_resized_path:
        try:
            cfg['E4'] = "Sponsor Logo:"
            cfg['E4'].font = l_font
            lr = XlImage(logo_resized_path)
            lr.width, lr.height = 120, 120
            cfg.add_image(lr, 'E5')
        except: pass
    if qr_resized_path:
        try:
            cfg['E12'] = "QR Code:"
            cfg['E12'].font = l_font
            qr = XlImage(qr_resized_path)
            qr.width, qr.height = 90, 90
            cfg.add_image(qr, 'E13')
        except: pass

    # ========================
    # FONTS — matched from original
    # ========================
    f_no_label  = Font(name="Century Schoolbook", bold=True, size=12)
    f_no_num    = Font(name="Century Schoolbook", bold=True, size=12)
    f_school    = Font(name="Arial", bold=True, size=14)
    f_desc_fr   = Font(name="Arial", size=10)
    f_desc_no   = Font(name="Arial", size=11)
    f_nom       = Font(name="Arial", size=10)
    f_trekning  = Font(name="Arial", size=11)
    f_tel       = Font(name="Arial", size=10)
    f_results   = Font(name="Arial", size=9)
    f_price     = Font(name="Century Schoolbook", bold=True, size=12)
    f_med       = Font(name="Arial", bold=True, size=9)

    # Alignments from original (hor: 0=general, 3=right, 2=center; vert: 2=center)
    a_right_vc  = Alignment(horizontal='right', vertical='center')
    a_gen_vc    = Alignment(vertical='center')
    a_center_vc = Alignment(horizontal='center', vertical='center')
    a_wrap_vc   = Alignment(vertical='center', wrap_text=True)

    # ========================
    # EXACT COLUMN WIDTHS from original (in chars)
    # Pattern per ticket: [34.7, 5.7, 6.5, 2.5, 34.7, 5.3, 6.5, 1.7]
    # ========================
    col_widths = [34.7, 4.5, 6.5, 3, 2, 2, 1.5, 11.4, 30, 4.5, 12, 1.7]

    # Row heights per block (in points)
    # Block 0: [16, 14.2, 1.5, 14, 14, 14, 16.5, 5.2]
    # Block 1+: [22.5, 14.2, 1.5, 14, 14, 14, 16.5, 3.8]
    row_heights_b0 = [22.5, 14.2, 1.5, 16.8, 16.8, 16.8, 20, 3.8]
    row_heights_bn = row_heights_b0

    # ========================
    # GENERATE SHEETS
    # ========================
    num_sheets = total_tickets // TICKETS_PER_SHEET
    print(f"  Generating {num_sheets} sheets × {TICKETS_PER_SHEET} tickets...")

    for sheet_idx in range(num_sheets):
        sheet_start = start_number + sheet_idx * TICKETS_PER_SHEET
        sheet_end = sheet_start + TICKETS_PER_SHEET - 1
        ws = wb.create_sheet(title=f"{sheet_start}-{sheet_end}")

        # Column widths
        for t in range(TICKETS_ACROSS):
            for i, w in enumerate(col_widths):
                ws.column_dimensions[get_column_letter(t * COLS_PER_TICKET + i + 1)].width = w

        # Row heights
        for block in range(TICKET_ROWS):
            heights = row_heights_b0 if block == 0 else row_heights_bn
            for i, h in enumerate(heights):
                ws.row_dimensions[block * ROWS_PER_BLOCK + i + 1].height = h

        # Generate each ticket
        for block_row in range(TICKET_ROWS):
            for col_pos in range(TICKETS_ACROSS):
                ticket_num = sheet_start + block_row * TICKETS_ACROSS + col_pos
                if ticket_num > end_number:
                    break

                br = block_row * ROWS_PER_BLOCK + 1  # 1-indexed base row
                bc = col_pos * COLS_PER_TICKET + 1    # 1-indexed base col

                # --- ROW 0: "No." + number (both stubs) ---
                ws.cell(row=br, column=bc+1, value="No.").font = f_no_label
                ws.cell(row=br, column=bc+1).alignment = a_right_vc
                ws.cell(row=br, column=bc+2, value=ticket_num).font = f_no_num
                ws.cell(row=br, column=bc+2).alignment = a_gen_vc

                ws.cell(row=br, column=bc+9, value="No.").font = f_no_label
                ws.cell(row=br, column=bc+9).alignment = a_right_vc
                ws.cell(row=br, column=bc+10, value=ticket_num).font = f_no_num
                ws.cell(row=br, column=bc+10).alignment = a_gen_vc

                # --- ROW 1: School names ---
                ws.cell(row=br+1, column=bc, value="=Config!C4").font = f_school
                ws.cell(row=br+1, column=bc).alignment = a_gen_vc
                ws.cell(row=br+1, column=bc+7, value="=Config!C17").font = f_med
                ws.cell(row=br+1, column=bc+7).alignment = a_center_vc
                ws.cell(row=br+1, column=bc+8, value="=Config!C5").font = f_school
                ws.cell(row=br+1, column=bc+8).alignment = a_gen_vc

                # --- ROW 2: tiny spacer (1.5pt) — empty ---

                # --- ROW 3: Descriptions ---
                ws.cell(row=br+3, column=bc, value="=Config!C6").font = f_desc_fr
                ws.cell(row=br+3, column=bc).alignment = a_gen_vc
                ws.cell(row=br+3, column=bc+8, value="=Config!C7").font = f_desc_no
                ws.cell(row=br+3, column=bc+8).alignment = a_gen_vc

                # --- ROW 4: Nom / Trekning (Trekning merges rows 4-5) ---
                ws.cell(row=br+4, column=bc, value="=Config!C13").font = f_nom
                ws.cell(row=br+4, column=bc).alignment = a_gen_vc

                trekning_cell = ws.cell(row=br+4, column=bc+8)
                trekning_cell.value = '=Config!C15&Config!C8'
                trekning_cell.font = f_trekning
                trekning_cell.alignment = a_wrap_vc
                ws.merge_cells(
                    start_row=br+4, start_column=bc+8,
                    end_row=br+5, end_column=bc+8
                )

                # --- ROW 5: Tel ---
                ws.cell(row=br+5, column=bc, value="=Config!C14").font = f_tel
                ws.cell(row=br+5, column=bc).alignment = a_gen_vc

                # --- ROW 6: Results + Price ---
                ws.cell(row=br+6, column=bc, value="=Config!C10").font = f_results
                ws.cell(row=br+6, column=bc).alignment = a_gen_vc
                ws.cell(row=br+6, column=bc+8, value="=Config!C11").font = f_results
                ws.cell(row=br+6, column=bc+8).alignment = a_gen_vc
                ws.cell(row=br+6, column=bc+10, value="=Config!C9").font = f_price
                ws.cell(row=br+6, column=bc+10).alignment = a_right_vc

                # --- ROW 7: separator border (thin bottom, black) ---
                for dc in range(COLS_PER_TICKET):
                    ws.cell(row=br, column=bc+dc).border = Border(
                        top=Side(style='thin'))
                    ws.cell(row=br+7, column=bc+dc).border = Border(
                        bottom=Side(style='thin'))

                # Cutting guide: dashed vertical line between stubs
                dashed_right = Side(style='dashed')
                for dr in range(ROWS_PER_BLOCK):
                    cell = ws.cell(row=br+dr, column=bc+4)
                    cell.border = Border(
                        top=cell.border.top,
                        bottom=cell.border.bottom,
                        left=cell.border.left,
                        right=dashed_right,
                    )

                # --- Images: logo + QR on every ticket (one-cell anchor) ---
                # 0-indexed base: row0 = br-1, col0 = bc-1
                r0 = br - 1
                c0 = bc - 1

                if logo_resized_path:
                    try:
                        logo_img = XlImage(logo_resized_path)
                        logo_img.width = logo_px
                        logo_img.height = logo_px
                        logo_cell = f"{get_column_letter(bc+7)}{br+2}"
                        ws.add_image(logo_img, logo_cell)
                    except: pass

                if qr_resized_path:
                    try:
                        qr_img = XlImage(qr_resized_path)
                        qr_img.width = qr_px
                        qr_img.height = qr_px
                        qr_cell = f"{get_column_letter(bc+10)}{br+1}"
                        ws.add_image(qr_img, qr_cell)
                    except: pass

        if (sheet_idx + 1) % 5 == 0:
            print(f"    ...{sheet_idx + 1}/{num_sheets} sheets done")

        # === PRINT SETUP ===
        from openpyxl.worksheet.page import PageMargins
        from openpyxl.worksheet.pagebreak import Break, RowBreak, ColBreak

        ws.page_setup.orientation = 'portrait'
        ws.page_setup.paperSize = 9  # A4
        ws.page_setup.scale = 92
        ws.page_margins = PageMargins(
            top=margin_top, bottom=margin_bottom,
            left=margin_left, right=margin_right,
            header=0.0, footer=0.0
        )
        ws.print_options.gridLines = False
        ws.print_options.headings = False

        # Hide gridlines in normal view too
        ws.views.sheetView[0].showGridLines = False

        # Vertical page breaks: every 8 columns (1 ticket pair per page)
        col_brks = ColBreak()
        for t in range(1, TICKETS_ACROSS):
            col_brks.append(Break(id=t * COLS_PER_TICKET))
        ws.col_breaks = col_brks

    print(f"  Saving to {output_path}...")
    wb.save(output_path)

    for p in [logo_resized_path, qr_resized_path]:
        if p and os.path.exists(p):
            os.remove(p)

    # --- Deduplicate images in xlsx (openpyxl embeds one copy per placement) ---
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

    size_mb = os.path.getsize(output_path) / (1024*1024)
    print(f"  Done! {total_tickets} tickets (#{start_number}–#{end_number})")
    print(f"  File: {output_path} ({size_mb:.1f} MB)")


def main():
    parser = argparse.ArgumentParser(
        description="Generate lottery ticket Excel template",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python generate_lottery_tickets.py
  python generate_lottery_tickets.py --tickets 5000
  python generate_lottery_tickets.py --tickets 3000 --start 5001
  python generate_lottery_tickets.py --logo sponsor.png --qr-url "https://vipps.no/..."
        """)
    parser.add_argument("--tickets", type=int, default=7600)
    parser.add_argument("--start", type=int, default=1)
    parser.add_argument("--logo", type=str, default=None)
    parser.add_argument("--qr-url", type=str, default="https://www.lfo.no")
    parser.add_argument("--output", "-o", type=str, default="loterie_2026_template.xlsx")
    parser.add_argument("--logo-px", type=int, default=80,
                        help="Logo thumbnail max dimension in pixels (default 80)")
    parser.add_argument("--qr-px", type=int, default=80,
                        help="QR code thumbnail max dimension in pixels (default 80)")
    parser.add_argument("--logo-bw", action="store_true",
                        help="Convert logo to pure black & white")
    parser.add_argument("--margin-top", type=float, default=0.0,
                        help="Top page margin in inches (default 0.0)")
    parser.add_argument("--margin-bottom", type=float, default=0.0,
                        help="Bottom page margin in inches (default 0.0)")
    parser.add_argument("--margin-left", type=float, default=0.0,
                        help="Left page margin in inches (default 0.0)")
    parser.add_argument("--margin-right", type=float, default=0.0,
                        help="Right page margin in inches (default 0.0)")
    args = parser.parse_args()

    print("Lottery Ticket Generator v2")
    print("===========================")
    generate(args.tickets, args.start, args.logo, args.qr_url, args.output,
             args.logo_px, args.qr_px, args.logo_bw,
             args.margin_top, args.margin_bottom, args.margin_left, args.margin_right)

if __name__ == "__main__":
    main()
