# Transaction Tracker

This creates an excel file using the transactions from ["Spending Tracker"](https://apps.apple.com/us/app/spending-tracker/id548615579)

## Input

### .env

The `.env` file contains settings such as various directory paths, style counts, starting year, etc.

### Transactions

the account `$DEFAULT_ACCOUNT` is a monthly budget and other accounts are for earmarked categories such as "Emergency".

#### CSV Option

when `LOAD_METHOD` is set to `CSV`

Looks for raw CSV data in the `$RAW_TRANSACTION_DIR` directory.
The file name should match the `$RAW_TRANSACTION_FILENAME_FORMAT`.

Expects a CSV file with 4 columns representing date, category, amount, and note

```
Date,Category,Amount,Note,Account
01/01/2024,Eating Out,123.45,Wood Ranch,Default
```
optionally if note contains a `|` then it will be split and the right side will be read
as cashback percentage.

#### SQLite Option

when `LOAD_METHOD` is set to `SQLite`

Looks for backup file in `$BACKUP_DB_DIR` directory and `$AUTO_BACKUP_DB_DIR` directory.
The file name should match the `$BACKUP_FILENAME_FORMAT` and `$AUTO_BACKUP_FILENAME_FORMAT` respectively.

Expects a SQLite database file with `ZTRANSACTION`, `ZCATEGORY`, and `ZPROFILE`.
This structure is found in the IOS app named "Spending Tracker".
optionally if note contains a `|` then it will be split and the right side will be read
as cashback percentage.

### Budgets

Looks in the `$BUDGETS_DIR` folder.
The file name should match `YYYYMMbudget.csv`.

This program expects a 2 column format with Category and Expected spend.

example:
```
Category,Expected
Rent & Utilities,2000.0
Fuel,150.0
Groceries,500.0
Eating Out,300.0
Other,200.0
```

### Balances

Looks in the `$BALANCES_DIR` folder.
The file name should match `starting_balancesYYYY.json`.
A new one of these does not need to be created for every year.
Only when you start using this application you have already existing balances that need to be accounted for does this need to be created.

example:
```
{
    "Emergency": 1000,
    "Wedding": 2000,
    "Savings": 3000
}
```

## output

### Excel

Enabled when `$DISPLAY_METHOD` is `Excel` or `Both`.

writes files in the `$TRANSACTIONS_REPORTS_DIR` folder.

The output created is of the name `transactions YYYYmmdd HHMMSS.xlsx`.

An excel file is created.

### Google Sheets

Enabled when `$DISPLAY_METHOD` is `Sheets` or `Both`.

writes to a google sheet at the `$SHEET_URL` URL.

## Running

- Using [virtualenv](https://pypi.org/project/virtualenv/) run `virtualenv venv` to create a virtual environment.
- Then use `source /venv/bin/activate` to activate it.
- then use `pip3 install -r requirements.txt` to install the requirements.
- This is only required once.
- Modify the .env to customize paths and names.
- use `python3 -m src.transaction_tracker` or `scripts/run.sh` in order to run the program.

## Troubleshooting google sheests

[This](https://console.cloud.google.com/auth/overview?project=transactions-tracker-493305) is the google sheets OAuth dashboard.

[This](https://docs.gspread.org/en/latest/oauth2.html#enable-api-access) is the documentation for enabling api access for gspread.

The configuration and auth files are stored in `~/.config/gspread/` as `authorized_user.json` and `credentials.json`.

### Token expired Error

![error screenshot "google.auth.exceptions.RefreshError: ('invalid_grant: Token has been expired or revoked.', {'error': 'invalid_grant', 'error_description': 'Token has been expired or revoked.'})"](./assets/error.png)
`google.auth.exceptions.RefreshError: ('invalid_grant: Token has been expired or revoked.', {'error': 'invalid_grant', 'error_description': 'Token has been expired or revoked.'})`

run `rm ~/.config/gspread/authorized_user.json` (or `scripts/rm_auth_user.sh`)
and then re authenticate with google account which will recreate the deleted file.
