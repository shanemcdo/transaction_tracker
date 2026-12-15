#!/bin/sh
# The purpose of this script is to continually run.sh and to
# create a new generated sheet when new raw input is detected

get_most_recent_export() {
	ls -t input/raw_transactions | head -1
}

get_most_recent_backup() {
	ls -t input/backup_db_files/??-???-????* input/auto_backup_db_files/* | head -1
}

RUN='./scripts/run.sh'

trap "echo 'Exiting Watcher'; exit;" SIGINT SIGTERM
last_export="$(get_most_recent_export)"
last_backup="$(get_most_recent_backup)"
while true; do
	most_recent_export="$(get_most_recent_export)"
	most_recent_backup="$(get_most_recent_backup)"
	if [ "$most_recent_export" != "$last_export" -o "$most_recent_backup" != "$last_backup" ]; then
		if [ "$most_recent_export" != "$last_export" ]; then
			load_method='CSV'
			last_export="$most_recent_export"
			echo "Updating last_export: '$last_export'"
		else
			load_method='SQLite'
			last_backup="$most_recent_backup"
			echo "Updating last_backup: '$last_backup'"
		fi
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
