# Refinitiv Invoice Reconciliation
A tool designed to find discrepancies between company data usage and Refinitiv billing

This Python script automates reconciliation between Refinitiv invoice data and internal SCM contract data using fuzzy matching, date validation, and difference calculations.

## How To Use:

### Install Required Packages
Before running the code, ensure that you have the necessary packages installed. You can install them using the pip package manager. Open your terminal or command prompt and execute the following commands:

pip install pandas
pip install fuzzywuzzy
pip install python-Levenshtein
pip install reportlab
pip install openpyxl

### Prepare Input Files

Update the file_location and file_location_2 variables with the correct paths to your input Excel files. These files should contain the data you want to process.

### Choose Where To Save Files
Set Output Directory:
Update the output_directory variable with the path to the directory where you want to save the output files. Make sure the directory exists before running the code.

### Run the Code

Save the code in a Python file, such as "invoice_reconciliation.py". Open your terminal or command prompt, navigate to the directory where the file is saved, and execute the following command:

python invoice_reconciliation.py

Provide Output Directory:
The code will prompt you to enter the directory path to save the output files. Enter the path to the desired output directory and press Enter.

### View Results
The code will process the input files, perform reconciliation, and save the merged Excel file in the specified output directory. The output file will have a name like "Refinitiv Code V2 Attempt [attempt_number] with Fuzzy Matching.xlsx". The program will display the path where the merged Excel file is saved.

Review the Output:
You can open the merged Excel file to review the reconciliation results. It will contain additional columns such as "Quantity Change", "Item Price Change", "Invoice Amount Change", and "Currency Conversion" that show the calculated changes and currency conversions.
