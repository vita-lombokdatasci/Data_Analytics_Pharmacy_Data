import pandas as pd

# Ganti 'file_excel.xlsx' dengan nama atau path file Excel kamu
data_trans = pd.read_excel('Transaksi.xlsx', engine='openpyxl')

# Ganti 'file_csv.csv' dengan nama file CSV yang ingin dibuat
data_trans.to_csv('transak_csv.csv', index=False)
