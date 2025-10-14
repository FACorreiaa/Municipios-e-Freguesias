import pandas as pd

df = pd.read_excel("Freguesias.xlsx")
print(df.head())

missing_phone = df['Telefone'].isnull().sum()
missing_email = df['Email'].isnull().sum()

print(f"Missing phone numbers: {missing_phone}")
print(f"Missing email addresses: {missing_email}")