import os
import pandas as pd
import json
import subprocess  # used to open the file

EXCEL_FILE = r"C:\Users\Noor Almoqayad\OneDrive - almaqased\Files And Data\Jawaher alosaimi's files - aaa\الأسواق الخليجية\قطر\قطر2022"
keywords = ["التحليل", "الشرعي"]  # change these

# Allowed Excel extensions
extensions = (".xlsx", ".xls", ".xlsm")
COMPANY_ROW = 2   # row 3 in Excel (0-based index)
KEY_COL = 2       # column C in Excel (0-based index)
full_path = ""


def filtering_data(dict_data: dict):
    #Numbering the data for easier retrievel from the excel- starting from the first row of data: 6
    data_name_to_row_index = {
            name: i + 6 for i, name in enumerate(dict_data)
        }
    
    #cleaning NaN keys
    filtered_data = {
            k: v for k, v in data_name_to_row_index.items() 
            if pd.notna(k)
            }
    
    #Getting only the data names that are in the range of 0-75 and removing the headers
    sequential_values = list(range(0,75))
    delete_header = [25 , 46 , 52, 65]
    filtered_data = {
            key: value
            for key, value in data_name_to_row_index.items()
            #KEEP the data names that are in the range + delete the headers
                if value in sequential_values 
                if value not in delete_header
        
        } #End of cleanning

    return filtered_data
    

def excel_to_json_records():
     
    #Load the excel file
    for root, dirs, files in os.walk(EXCEL_FILE):
        for file in files:

            filename = file.lower()
            if filename.endswith(extensions) and all(keyword in filename for keyword in keywords):
                full_path = os.path.join(root, file)
                print("Found:", full_path)

                # Open excel file on Windows
                subprocess.Popen([full_path], shell=True)
        break

     # read the excel file into a dictionary for easy access
    all_sheets = pd.read_excel(full_path, sheet_name=None, header=None)
    print(type(all_sheets))
    
    
    #Initialize the sheet dictionary with sheet names
    sheetDict = {name: {} for name in all_sheets}
    sheet_names = list(all_sheets.keys())
    valid_sheet_names = sheet_names[2:-1]   # skip 1st, 2nd, last
    sheetDict = {name: {} for name in valid_sheet_names
                 if name not in ["Sheet1", "Sheet2"]}
    
    print(f"data sheets ________ : '{sheetDict}'\n")
    
    for sheet_name in valid_sheet_names:
        df = all_sheets[sheet_name]
        if sheet_name in ["Sheet1", "Sheet2"]:
            continue
        #retrieving companies names
        print ("current sheet name: ", sheet_name , "\n")
        company_names = df.iloc[2, 3:].tolist() #frpm after لتحليل الشرعي المالي

        #all the data cells that contains the data we need
        data_names_in_excel = df.iloc[5:, 2].tolist()
        filtered_data = filtering_data(data_names_in_excel)

        c = 3
        for company in company_names:
            dataDict = {}
            #getting the data names and index form data names 
            for datatitle, indexing in filtered_data.items():
                #value = df.iloc[2, 1] , 2 is row, 1 is column
                r = indexing - 1
                value = df.iloc[r, c]
                #for adding the values to the dict
                dataDict[datatitle] = value

            sheetDict[sheet_name][company] = dataDict
            c = c+1

            
    print("----------------Here is the result-----------")
    
            

    return sheetDict

# 4. Save the result to a JSON file
def main():
    
    sheetDict = excel_to_json_records()
    json_string = json.dumps(sheetDict, indent=4 , ensure_ascii=False)

    print(json_string)

    Json_output = os.path.join(EXCEL_FILE, "Qatar_2022.json")
    print(f"✅ Data successfully transformed and saved to **{Json_output}**\n")
    with open(Json_output, "w", encoding="utf-8") as f:
        f.write(json_string)
    
if __name__ == "__main__":
    main()