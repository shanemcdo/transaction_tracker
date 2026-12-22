#!/bin/sh

get_latest() {
	ls -t "$@" | head -1
}

case "$1" in
	-v|--verbose)
		echo "Latest CSV:"
		get_latest input/raw_transactions/*
		echo "Latest SQLite:"
		get_latest input/backup_db_files/??-???-????* input/auto_backup_db_files/*
		echo "Latest Overall:"
		;;
	*);;
esac
get_latest input/raw_transactions/* input/backup_db_files/??-???-????* input/auto_backup_db_files/*
