from .CSVLoader import CSVLoader
from .SQLiteLoader import SQLiteLoader
from .Loader import Loader

def get_loader_from_method(load_method: str, verbose: bool = False) -> Loader:
	match load_method:
		case 'CSV':
			if verbose: print('Loading from CSV')
			return CSVLoader()
		case 'SQLite':
			if verbose: print('Loading from SQLite database')
			return SQLiteLoader()
		case method:
			raise ValueError(f'Unexpected LOAD_METHOD: "{method}"')
