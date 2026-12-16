from .CSVLoader import CSVLoader
from .SQLiteLoader import SQLiteLoader
from .Loader import Loader

def get_loader_from_method(load_method: str) -> Loader:
	match load_method:
		case 'CSV':
			print('Loading from CSV')
			return CSVLoader()
		case 'SQLite':
			print('Loading from SQLite database')
			return SQLiteLoader()
		case method:
			raise ValueError(f'Unexpected LOAD_METHOD: "{method}"')
