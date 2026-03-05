import pandas as pd
import re
from bs4 import BeautifulSoup
from openpyxl import load_workbook, Workbook
import os

columns = ["Solution ID", "Original Content (All FIelds Combined)", "Improved Content (All Fields Combined)"]

def split_sentences(text):
    if not text:
        return []

    soup = BeautifulSoup(text, "html.parser")
    paragraphs = soup.find_all("p")
    sentences = [p.get_text(strip=True) for p in paragraphs]
    return sentences

def split_cell(text):
    if not text:
        return {"Complaint/Symptom": "", "Problem/Situation": "", "Solution": ""}
    
    sections = re.split(r'\[(Complaint/Symptom|Problem/Situation|Solution)\]', text)
    result = {"Complaint/Symptom": [], "Problem/Situation": [], "Solution": []}
    
    for i in range(1, len(sections), 2):
        section_name = sections[i]
        section_content = sections[i + 1].strip() if i + 1 < len(sections) else ""
        result[section_name] = split_sentences(section_content)
    
    return result

def getNewRows(ori, proc):
    new_rows = []
    max_len = max(len(ori), len(proc))
    
    for i in range(max_len):
        new_row = {
            "ori": ori[i] if i < len(ori) else "",
            "proc": proc[i] if i < len(proc) else ""
        }
        new_rows.append(new_row)
    
    return new_rows

def read_and_transform_excel(input_file, output_file):
    # Read the Excel file
    try:
        df = pd.read_excel(input_file)
    except Exception as e:
        print(f"Error reading the Excel file: {e}")
        return


    dict_list = []
    # Iterate through each cell in the DataFrame
    for index, row in df.iterrows():        
            dict_list.append({"id": row[columns[0]], "original": split_cell(row[columns[1]]), "processed": split_cell(row[columns[2]])})


    # Write the modified DataFrame to the output file
    try:
        if os.path.exists(output_file):
            os.remove(output_file)
        # Create a new workbook
        wb = Workbook()
        ws = wb.active
        
        r = 2
        for row_idx, item in enumerate(dict_list, start=2):  # Start from row 2 to avoid overwriting headers
            iid = item["id"]
            icomplaint = getNewRows(item["original"]["Complaint/Symptom"], item["processed"]["Complaint/Symptom"])
            for x, ii in enumerate(icomplaint, start=1):
                ws[f"A{r}"] = iid
                ws[f"B{r}"] = "Complaint/Symptom"
                ws[f"C{r}"] = x
                ws[f"D{r}"] = "ORI"
                ws[f"E{r}"] = ii["ori"]
                ws[f"A{r+1}"] = iid
                ws[f"B{r+1}"] = "Complaint/Symptom"
                ws[f"C{r+1}"] = x
                ws[f"D{r+1}"] = "AI"
                ws[f"E{r+1}"] = ii["proc"]
                ws[f"F{r}"] = "SAME" if ii["ori"] == ii["proc"] else "DIFF"
                ws[f"F{r+1}"] = "SAME" if ii["ori"] == ii["proc"] else "DIFF"
                r += 2
            iproblem = getNewRows(item["original"]["Problem/Situation"], item["processed"]["Problem/Situation"])
            for x, ii in enumerate(iproblem, start=1):
                ws[f"A{r}"] = iid
                ws[f"B{r}"] = "Problem/Situation"
                ws[f"C{r}"] = x
                ws[f"D{r}"] = "ORI"
                ws[f"E{r}"] = ii["ori"]
                ws[f"A{r+1}"] = iid
                ws[f"B{r+1}"] = "Problem/Situation"
                ws[f"C{r+1}"] = x
                ws[f"D{r+1}"] = "AI"
                ws[f"E{r+1}"] = ii["proc"]
                ws[f"F{r}"] = "SAME" if ii["ori"] == ii["proc"] else "DIFF"
                ws[f"F{r+1}"] = "SAME" if ii["ori"] == ii["proc"] else "DIFF"
                r += 2
            isolution = getNewRows(item["original"]["Solution"], item["processed"]["Solution"])
            for x, ii in enumerate(isolution, start=1):
                ws[f"A{r}"] = iid
                ws[f"B{r}"] = "Solution"
                ws[f"C{r}"] = x
                ws[f"D{r}"] = "ORI"
                ws[f"E{r}"] = ii["ori"]
                ws[f"A{r+1}"] = iid
                ws[f"B{r+1}"] = "Solution"
                ws[f"C{r+1}"] = x
                ws[f"D{r+1}"] = "AI"
                ws[f"E{r+1}"] = ii["proc"]
                ws[f"F{r}"] = "SAME" if ii["ori"] == ii["proc"] else "DIFF"
                ws[f"F{r+1}"] = "SAME" if ii["ori"] == ii["proc"] else "DIFF"
                r += 2
            # ws[f"B{r}"] = str(item["original"])
            # ws[f"C{r}"] = str(item["processed"])
            r  += 1
        wb.save(output_file)
    except Exception as e:
        print(f"Error writing to the Excel file: {e}")

def main():
    input_file = "Reni_PodzialNaZdania_DoPorownania.xlsx"  # Replace with your input file path
    output_file = "output.xlsx"  # Replace with your output file path

    # Call the function as the default action
    read_and_transform_excel(input_file, output_file)

if __name__ == "__main__":
    main()