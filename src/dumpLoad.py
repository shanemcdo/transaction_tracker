#!/usr/bin/env python3

from transaction_tracker.loaders import get_loader_from_method
from transaction_tracker.utils import *
from sys import argv

STARTING_YEAR = int(getenv('STARTING_YEAR'))

def main() -> int:
	if len(argv) < 2:
		print('Not enough arguments: Must pass load type')
		return 1
	loader = get_loader_from_method(argv[1])
	loader.load(STARTING_YEAR)
	data = loader.get_all_data()
	for row in data.values:
		print(*row, sep = ',')
	return 0

if __name__ == '__main__':
	exit(main())
