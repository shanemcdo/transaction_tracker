#!/bin/sh

DUMP='src/transaction_tracker/dumpLoad.py'

"$DUMP" SQLite | sort > sqlite.txt && \
	"$DUMP" CSV | sort > csv.txt && \
	"$EDITOR" -d csv.txt sqlite.txt

[ "$1" != "-k" ] && \
	[ "$1" != "--keep" ] && \
	rm sqlite.txt csv.txt
