START=6001
TICKETS=2000
if [ "$1" = "test" ]; then
	TICKETS=40
fi

uv run generate_lottery_tickets.py \
   --qr-url "https://lfo.no/resultat-de-la-loterie-classe-de-mer-2026/" \
   --tickets $TICKETS --start $START --logo "logo de la casa_small.png" --logo-bw \
   --margin-top 0 --margin-bottom 0 --margin-left 0.1 --margin-right 0

#uv run apply_formatting.py
#uv run propagate_layout.py

uv run export_pdf.py loterie_2026_template.xlsx