from pypdf import PdfReader
import fitz # PyMuPDF
import sys
import tkinter as tk
from tkinter import filedialog
import xlsxwriter
from xlsxwriter.color import Color
from fastapi import FastAPI, HTTPException
import base64
app = FastAPI()
import base64
import asyncio
import time
import datetime
import json

ts = time.time()

start_time = datetime.datetime.fromtimestamp(ts).strftime('%Y-%m-%dT%H:%M:%SZ')
#with open("symbols1.pdf", "rb") as pdf_file:
#    encoded_string = base64.b64encode(pdf_file.read())
@app.get("/")
def root():
    return {"message": "Fast API in Python"}


def select_file():
    root = tk.Tk()
    root.withdraw() # Hide the main window
    file_path = filedialog.askopenfilename(
        title="Select a file",
        filetypes=[("PDF Files", "*.pdf"), ("All files", "*.*")]
    )
    return file_path
def get_value(base64string,selected_file):
    keynotes=[]
    CFM=[]
    totalCFM=0
    keyednotes=[]
    avail_keynotes=[]
    miss_keynotes=[]
    miss_keys=[]
    srch=""
    #selected_file = select_file()
    #selected_file = sys.argv[1]
    
    if 1==1:
        if base64string == "":
            with open(selected_file, "rb") as pdf_file:
                encoded_string = base64.b64encode(pdf_file.read())
            data = base64.b64decode(encoded_string)
            #print(data)
            with open(selected_file, "wb") as f:
                f.write(data)
            doc = fitz.open(selected_file)
        else:
            #data = asyncio.run(decode_base64_data(base64string))
            with open(selected_file, "wb") as f:
                f.write(base64string)
            doc = fitz.open(selected_file)
        #doc = decode_base64_data(encoded_string)
        
        text = ""
        pages = 0
        for page in doc:
            text += page.get_text()
            pages+=1
        j=0
        for tx in text.splitlines():
        ##print(tx)
            if tx == "(TYP.)" or tx == "1ST FLR HVAC PLAN" or tx == "M-101" :
                ##print(text.splitlines()[j-1])
                if text.splitlines()[j-1] == "1" or text.splitlines()[j-1] == "2" or text.splitlines()[j-1] == "3" or text.splitlines()[j-1] == "4" or text.splitlines()[j-1] == "5" or text.splitlines()[j-1] == "6" or text.splitlines()[j-1] == "7" :
                    keynotes.append(text.splitlines()[j-1])
            if "CFM" in tx :
                ##print(text.splitlines()[j])
                CFM.append(text.splitlines()[j])
                totalCFM = totalCFM+int(tx.split(" ")[0])
            if "KEYED NOTES" in tx :
                k=j
                k=k+1
                mynumber=1    
                while k != j:
                    srch = str(mynumber) + "."
                    srch1 = text.splitlines()[k]
                    ##print(srch1 + " = " + srch)
                    if srch == srch1:
                        keyednotes.append(text.splitlines()[k] + " " + text.splitlines()[k+1])
                        k=k+2
                    else:
                        k=j
                    mynumber=mynumber+1
            j=j+1

        for x in keyednotes:
            fnd = 0
            for y in keynotes:
                srch = y+"."
                if srch == x.split(" ")[0]:
                    avail_keynotes.append(y)
                    fnd = 1
            if fnd == 0:
                miss_keynotes.append(x)
        for x in keynotes:
            fnd = 0
            for y in keyednotes:
                srch = x+'.'
                ##print(srch + ' ' + y+'.')
                if srch == y.split(" ")[0]:
                    fnd = 1
            if fnd == 0:
                miss_keys.append(x)
        
        ##print(text.Length)
        #print("Keynotes - ")# + str(keynotes))
        #for x in keynotes:
            #print(x)
        #print("Frequencies - ")# + str(CFM))
        #for x in CFM:
            #print(x)
        #print("Total Frequency - " + str(totalCFM))
        #print("Keyed Notes: ")# + str(keyednotes))
        #for x in keyednotes:
            #print(x)
        #print("Available Keynotes: ")# + str(avail_keynotes))
        #for x in avail_keynotes:
            #print(x)
        #print("Missed Keynotes: ")# + str(miss_keynotes))
        #for x in miss_keynotes:
            #print(x)
        #print("Missed Keys: ")# + str(miss_keynotes))
        #for x in miss_keys:
            #print(x)
        #print(selected_file.replace(".pdf",".xlsx"))
        #workbook = xlsxwriter.Workbook(selected_file.replace(".pdf",".xlsx"))
        #workbook = xlsxwriter.Workbook("symbols1.xlsx")
        #worksheet = workbook.add_worksheet('Results')
        
        #cell_format = workbook.add_format()
        #cell_format.set_bold()
        #cell_format.set_font_color('blue')
        #cell_format1 = workbook.add_format()
        #cell_format1.set_bold()
        #cell_format1.set_font_color('red')
        #worksheet.write(0,0,'Identified Keynote',cell_format)
        row_num=1
        for a in keynotes:
            #worksheet.write(row_num,0,a)
            row_num +=1
        #worksheet.write(0,1,'Identified CFM',cell_format)
        row_num=1
        for a in CFM:
            #worksheet.write(row_num,1,a)
            row_num +=1
        #for row_num, value in enumerate(CFM):
            #worksheet.write(row_num+1, 1, value)
        #row_num += 1
        #worksheet.write_number(row_num, 1, totalCFM,cell_format)
        #worksheet.write(0,2,'Keyed Notes',cell_format)
        row_num=1
        for a in keyednotes:
            #worksheet.write(row_num,2,a)
            row_num+=1

        #worksheet.write(0,3,'Available Keynotes',cell_format)
        row_num=1
        for a in avail_keynotes:
            #worksheet.write(row_num,3,a)
            row_num+=1
        #worksheet.write(0,4,'Missing Keynotes',cell_format)
        row_num=1
        errors = ""
        error_count = 0
        for a in miss_keynotes:
            #worksheet.write(row_num,4,a)
            row_num1=1
            for b in keyednotes:
                if a == b:
                    #worksheet.write(row_num1,2,a,cell_format1)
                    if errors == "":
                        errors = a
                    else:
                        errors = errors + '\\' + a
                    error_count+=1
                row_num1+=1
        #worksheet.write(0,5,'Missing Keys',cell_format)
        row_num=1
        for a in miss_keys:
            #worksheet.write(row_num,5,a)
            row_num1=1
            for b in keynotes:
                ##print(a + ' ' + b)
                if a == b:
                    #worksheet.write(row_num1,0,a,cell_format1)
                    if errors == "":
                        errors = a
                    else:
                        errors = errors + '\\' + a
                    error_count+=1
                row_num1+=1
        #workbook.close()
        ts = time.time()
        end_time = datetime.datetime.fromtimestamp(ts).strftime('%Y-%m-%dT%H:%M:%SZ')
        if errors=="":
            errors = "SUCCEEDED"
        to_json = '{\n' + '"' +'project_id' + '"' +':' + '"' +'2b7c9d5c-7a0b-4e6b-9a8a-5b2a1f0e4b11' + '"' +',\n ' + '"' +'document' + '"' +':{\n' + '"' +'name' + '"' +':' + '"' +selected_file + '"' +',\n  ' + '"' +'doc_type' + '"' +':' + '"' +'DRAWING' + '"' +',\n  ' + '"' +'discipline' + '"' +':' + '"' +'HVAC' + '"' +'\n },\n ' + '"' +'version' + '"' +':{\n  ' + '"' +'version_label' + '"' +':' + '"' +'A3' + '"' +',\n  ' + '"' +'storage_path' + '"' +':' + '"' +'s3://redmark/p2b7/docs/HVAC_Level3_A3.pdf' + '"' +',\n  ' + '"' +'mime_type' + '"' +':' + '"' +'application/pdf' + '"' +',\n  ' + '"' +'page_count' + '"' +':' + str(pages) + ',\n  ' + '"' +'uploaded_at' + '"' +':' + '"' +start_time + '"' +'\n },\n ' + '"' +'processing' + '"' +':{\n  ' + '"' +'stage' + '"' +':' + '"' +'RULES_CHECK' + '"' +',\n  ' + '"' +'status' + '"' +':' + '"' +  errors + '"'+ ',\n  ' + '"' +'started_at' + '"' +':' + '"' + start_time + '"' +',\n  ' + '"' +'completed_at' + '"' +':' + '"' +end_time + '"' +' },\n '"'summary'"':{  '"'errors'"':' + str(error_count) + '\n }\n}'
        convert_json = json.dumps(to_json)
        if base64string=="":
            print(to_json)
        else:
            return(convert_json)
        ##print(text)


@app.post("/readfile/")
async def readfile_data(encoded_string: str,file_name: str):
    try:
        # Decode the Base64 string. 
        # It's important to encode the string to bytes before decoding Base64.
        #decoded_bytes = base64.b64decode(encoded_string)#.encode('utf-8'))
        
        # You might want to further decode the bytes into a string if it represents text
        # Specify the correct encoding if known, e.g., 'utf-8', 'latin-1'
        #decoded_data = decoded_bytes.decode('utf-8') 
        decoded_data = base64.b64decode(encoded_string)
        json_output = get_value(decoded_data,file_name)
        return {json_output}
    except base64.binascii.Error:
        raise HTTPException(status_code=400, detail="Invalid Base64 string provided.")
    except UnicodeDecodeError:
        raise HTTPException(status_code=400, detail="Could not decode bytes to string using UTF-8. Try a different encoding if applicable.")
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"An unexpected error occurred: {str(e)}")


if __name__ == '__main__':
    get_value(sys.argv[1],sys.argv[2])