from ..loaders import Loader
from .ExcelWriter import ExcelWriter
from .SheetsWriter import SheetsWriter
import calendar

def write_excel(loader: Loader):
	calendar.setfirstweekday(calendar.SUNDAY)
	ExcelWriter(loader).write_excel()

def write_google_sheets(loader: Loader):
	SheetsWriter(loader).write_google_sheets()

def write_from_method(display_method: str, loader: Loader):
	match display_method:
		case 'Excel':
			print('Writing to Excel')
			write_excel(loader)
		case 'Sheets':
			print('Writing to Google Sheets')
			write_google_sheets(loader)
		case 'Both':
			print('Writing to Excel and Google Sheets')
			print('Writing to Excel')
			write_excel(loader)
			print('Writing to Google Sheets')
			write_google_sheets(loader)
		case method:
			raise ValueError(f'Unexpected DISPLAY_METHOD: "{method}"')
