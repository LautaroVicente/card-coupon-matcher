import pandas as pd
sheets = ['8 American Express', 'MAESTRO', '2 y 4 CABAL', '5 MASTERCARD ', 'MC DEBIT', 'VISA', '3 VISA DEBITO', '10 Mercadopago', 'NARANJA']
file = 'sample_data/cards_workbook_sample.xlsx'
xl = pd.ExcelFile(file)
for sheet in sheets:
    if sheet in xl.sheet_names:
        df = pd.read_excel(file, sheet_name=sheet)
        print(f"{sheet}: {len(df.dropna(how='all'))} rows")
        if 'VTAS' in df.columns:
            print(f"  VTAS sum: {df['VTAS'].sum()}")
        elif 'IMPORTE' in df.columns:
            print(f"  IMPORTE sum: {df['IMPORTE'].sum()}")
    else:
        print(f'{sheet}: MISSING TAB')
