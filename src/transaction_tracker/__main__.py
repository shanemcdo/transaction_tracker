#!/usr/bin/env python3

from .utils import *
from .loaders import get_loader_from_method
from .writers import write_from_method
from sys import argv

STARTING_YEAR = int(getenv('STARTING_YEAR'))
DISPLAY_METHOD = getenv('DISPLAY_METHOD')
LOAD_METHOD = getenv('LOAD_METHOD')

def main():
	'''Driver Code'''
	load_method = argv[1] if len(argv) > 1 and argv[1] != '' else LOAD_METHOD
	loader = get_loader_from_method(load_method, verbose = True)
	loader.load(STARTING_YEAR)
	display_method = argv[2] if len(argv) > 2 and argv[2] != '' else DISPLAY_METHOD
	write_from_method(display_method, loader)

if __name__ == '__main__':
	main()
