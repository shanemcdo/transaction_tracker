#!/usr/bin/env python3

from transaction_tracker.utils import *
from transaction_tracker.loaders import get_loader_from_method
from datetime import date
from sys import argv

LOAD_METHOD = getenv('LOAD_METHOD')
STARTING_YEAR = int(getenv('STARTING_YEAR'))

def get_target() -> float:
	while True:
		try:
			val = input('Enter target value> ')
			return float(val)
		except ValueError:
			pass

def main():
	'''Driver Code'''
	target = float(argv[1]) if len(argv) > 1 and argv[1] != '' else get_target()
	loader = get_loader_from_method(LOAD_METHOD)
	loader.load(STARTING_YEAR)
	today = date.today()
	data = loader.data[today.year][today.month].sort_values(by = 'Amount')
	amnts = data.Amount.values
	size = len(amnts)
	start = 0
	end = size - 1

	while start < end:
		check = round(amnts[start] + amnts[end], 2)
		if check < target:
			start += 1
		elif check > target:
			end -= 1
		else:
			notes = data.Note.values
			dates = data.Date.values
			print(dates[start], notes[start], amnts[start], sep=', ')
			print(dates[end], notes[end], amnts[end], sep=', ')
			break
	else:
		print('no TwoSum matches found')


if __name__ == '__main__':
	main()
