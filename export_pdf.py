#!/usr/bin/env python3
"""
Export lottery ticket sheets to PDF, skipping the Config sheet.

Usage:
    python export_pdf.py loterie_2026_template_v5.xlsx
    python export_pdf.py loterie.xlsx -o tickets_final.pdf
"""
import argparse, os, sys, subprocess, tempfile


def export(input_path, output_path):
    from openpyxl import load_workbook

    # Hide Config sheet
    print(f"  Loading {input_path}...")
    wb = load_workbook(input_path)
    if 'Config' in wb.sheetnames:
        wb['Config'].sheet_state = 'hidden'

    tmp = os.path.join(tempfile.gettempdir(), '_lottery_print.xlsx')
    wb.save(tmp)

    # Convert via LibreOffice
    print("  Converting to PDF via LibreOffice...")
    outdir = os.path.dirname(os.path.abspath(output_path)) or '.'
    result = subprocess.run([
        '/Applications/LibreOffice.app/Contents/MacOS/soffice', '--headless', '--calc',
        '-env:UserInstallation=file:///tmp/lo_pdf_export',
        '--convert-to', 'pdf',
        '--outdir', outdir,
        tmp
    ], capture_output=True, text=True, timeout=300)

    if result.returncode != 0:
        print(f"  ERROR: {result.stderr}")
        sys.exit(1)

    # Rename to desired output name
    tmp_pdf = os.path.join(outdir, '_lottery_print.pdf')
    if os.path.exists(tmp_pdf):
        os.rename(tmp_pdf, output_path)

    os.remove(tmp)

    size_mb = os.path.getsize(output_path) / (1024 * 1024)
    print(f"  Done! {output_path} ({size_mb:.1f} MB)")


def main():
    parser = argparse.ArgumentParser(
        description="Export lottery tickets to PDF (skips Config sheet)")
    parser.add_argument("input", help="Input .xlsx file")
    parser.add_argument("-o", "--output", default=None,
                        help="Output PDF path (default: same name as input)")
    args = parser.parse_args()
    output = args.output or args.input.rsplit('.', 1)[0] + '.pdf'
    export(args.input, output)


if __name__ == "__main__":
    main()
