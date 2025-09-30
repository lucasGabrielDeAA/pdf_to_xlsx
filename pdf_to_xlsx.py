import sys
import pdfplumber
import pandas as pd
from os.path import exists

def pdf_to_excel(pdf_file_name, excel_file_name):
    print(f"Processing '{pdf_file_name}'...")
    
    # Check if the input file exists
    if not exists(pdf_file_name):
        print(f"❌ Error: The file '{pdf_file_name}' was not found.")
        return

    try:
        all_tables = []
        with pdfplumber.open(pdf_file_name) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()
                for table in tables:
                    if table:
                        df = pd.DataFrame(table)
                        all_tables.append(df)

        if not all_tables:
            all_tables.append(pd.DataFrame([["No tables found"]]))

        with pd.ExcelWriter(excel_file_name, engine='openpyxl') as writer:
            for idx, df in enumerate(all_tables):
                df.to_excel(writer, sheet_name=f'Sheet{idx+1}', index=False)
        
        print(f"✅ Conversion complete! Output saved to '{excel_file_name}'.")

    except pdfplumber.PDFSyntaxError:
        print(f"❌ Error: The file '{pdf_file_name}' is not a valid or readable PDF.")
    except PermissionError:
        print(f"❌ Error: Permission denied. The script cannot write to the location for '{excel_file_name}'.")
    except Exception as e:
        print(f"❌ An unexpected error occurred: {e}")

def main():
    arguments = sys.argv[1:]
    
    if len(arguments) >= 2:
        path_input_file_name = arguments[0]
        path_output_file_name = arguments[1]
        pdf_to_excel(path_input_file_name, path_output_file_name)
    else:
        print('Please provide both input and output file names as arguments.')
        print('Example: python pdf_to_xlsx.py input.pdf output.xlsx')
          
if __name__ == '__main__':
    main()