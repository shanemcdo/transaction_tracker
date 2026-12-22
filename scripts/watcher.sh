#!/bin/sh
# The purpose of this script is to continually run.sh and to
# create a new generated sheet when new raw input is detected

RUN='./scripts/run.sh'

trap "echo 'Exiting Watcher'; exit;" SIGINT SIGTERM
last_export="$(scripts/latest_export.sh)"
while true; do
	new_export="$(scripts/latest_export.sh)"
	if [ "$new_export" != "$last_export" ]; then
		if echo "$new_export" | grep 'backup_db_files' > /dev/null; then
			load_method='SQLite'
		else
			load_method='CSV'
		fi
		last_export="$new_export"
		echo "Updating last_export: '$last_export'"
		echo "using load method: $load_method"
		date
		echo "Running '$RUN' script"
		"$RUN" "$load_method" >output.txt 2>&1
		error_code="$?"
		if [ "$error_code" -eq 2 ]; then # if auth token is expired
			echo "Removing authorized user file"
			./scripts/rm_auth_user.sh # remove authorized user file
			echo "Re-Running '$RUN' script"
			"$RUN" "$load_method" >output.txt 2>&1
			error_code="$?"
		fi
		echo "Done"
		if [ "$error_code" -ne 0 ]; then
			echo "'$RUN' script failed"
			echo "Printing output log"
			cat output.txt
			exit 1
		fi
	fi
	sleep 2
done
