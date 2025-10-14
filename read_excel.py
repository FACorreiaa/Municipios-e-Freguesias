
import pandas as pd

def inspect_excel_files():
    files = [
        "/Users/fernandocorreia/Documents/Projects/Municipios-e-Freguesias/Final Resume/freguesias_completa.xlsx",
        "/Users/fernandocorreia/Documents/Projects/Municipios-e-Freguesias/Final Resume/Freguesias.xlsx",
        "/Users/fernandocorreia/Documents/Projects/Municipios-e-Freguesias/Final Resume/complete_portugal_contactos.xlsx",
        "/Users/fernandocorreia/Documents/Projects/Municipios-e-Freguesias/Final Resume/Municipios.xlsx"
    ]
    for file in files:
        try:
            df = pd.read_excel(file)
            print(f"File: {file}")
            print(f"Columns: {df.columns.tolist()}")
            print("-" * 20)
        except Exception as e:
            print(f"Could not read file {file}: {e}")

if __name__ == "__main__":
    inspect_excel_files()
