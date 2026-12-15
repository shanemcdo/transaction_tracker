#!/bin/sh

open_excel_sheet() {
	most_recent="$(ls -t transaction_reports/* | head -n1)"
	if [ -n "$most_recent" ]; then
		ln -f "$most_recent" "transaction_reports/active.xlsx"
		[ "$1" != "-d" ] && open "$most_recent"
	fi
}

read_dotenv() {
	awk -F= < .env "\$1 == \"$1\" { gsub(/ *#.*/, \"\") ;print \$2}"
}

LOAD_METHOD="$1"
if [ -z "$LOAD_METHOD" ]; then
	LOAD_METHOD="$(read_dotenv LOAD_METHOD)"
fi
DISPLAY_METHOD="$2"
if [ -z "$DISPLAY_METHOD" ]; then
	DISPLAY_METHOD="$(read_dotenv DISPLAY_METHOD)"
fi

. venv/bin/activate && \
	python3 -m src.transaction_tracker "$@" 2>&1
error_code="$?"
if [ "$error_code" -ne 0 ]; then
	exit "$error_code"
fi

if [ "$DISPLAY_METHOD" = "Excel" ] || [ "$DISPLAY_METHOD" = "Both" ]; then
	open_excel_sheet "$@"
fi
if [ "$DISPLAY_METHOD" = "Sheets" ] || [ "$DISPLAY_METHOD" = "Both" ]; then
	URL="$(read_dotenv SHEET_URL)"
	echo "Opening '$URL'"
	chrome "$URL"
fi
