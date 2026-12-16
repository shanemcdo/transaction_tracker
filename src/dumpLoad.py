#!/usr/bin/env python3

from transaction_tracker.loaders import get_loader_from_method
from sys import argv


def main() -> int:
	if len(argv) < 2:
		print('Not enough arguments: Must pass load type')
		return 1
	loader = get_loader_from_method(argv[1], verbose = False)
	loader.load(2024)
	data = loader.get_all_data()
	for row in data.values:
		print(*row, sep = ',')
	return 0

if __name__ == '__main__':
	exit(main())
