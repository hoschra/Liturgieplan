#-*- coding: utf-8 -*-
#if it's not working: 
#    del /s /q c:\Users\user\AppData\Local\Temp\gen_py 
#and restart kernel or restart spyder
# win32: pip install pywin32
"""
@author: Volker
- Improvment set automatic over the line if date is differt 1
+ add in seperator colum count of nominations --> implemented
+ check if person is allocated more than once for a cosequtive days --> implemented
+ generate a pdf
+ generate heading filename for pdf
"""

import win32com.client
from win32com.client import constants as constants
import os 
from datetime import datetime
import locale
from fpdf import FPDF

# (0) Setup

content=[]
wb=None;
ws=None;
kommunionhelfer={}
lektoren={}
skipline={}

def ExcelSummary(filename,sheet,file_month):
    global content,wb,ws,kommunionhelfer,lektoren,skipline
    print("ExcelZusammenfassung")
    #excel = win32com.client.gencache.EnsureDispatch('Excel.Application')
    excel = win32com.client.Dispatch('Excel.Application')
    
    #excel = win32com.client.dynamic.Dispatch('Excel.Application')
    excel.DisplayAlerts = False
    wb = excel.Workbooks.Open(filename)
    colstart=3
    line=4
    
    print("sheet:{}".format(sheet))
    ws = wb.Worksheets(sheet)
    if ws == None:
        error=True
        print ("Sheet not found")
    lektoren={}
    locale.setlocale(locale.LC_ALL, 'de_DE.UTF-8')
    col=colstart
    while ((ws.Cells(line,col).Value) is not None):
        if ("Spalte" in ws.Cells(line,col).Value):
            break
        print(ws.Cells(line,col).Value)
        lektoren[col]=ws.Cells(line,col).Value
        col+=1
    seperatorcol1=col
    col+=1
    kommunionhelfer={}
    while ((ws.Cells(line,col).Value) is not None):
        if ("Spalte" in ws.Cells(line,col).Value):
            break
        #print(ws.Cells(line,col).Value)
        kommunionhelfer[col]=ws.Cells(line,col).Value
        col+=1
    #last valid col
    seperatorcol2=col

    col=0    
    line+=1
    resultline=40
    ws.Range("A40:E100").ClearContents()
    ws.Range("A40:E100").Borders.Linestyle = -4142 #use magic number since always not found win32com.client.constants
    ws.Range("A5:AA39").Borders.Linestyle = -4142 #use magic number since always not found win32com.client.constants
    #write header
    ws.Cells(resultline,1).Value=file_month
    ws.Cells(resultline,2).Value="LektorInnen"    
    ws.Cells(resultline,4).Value="KommunionhelferInnen"
    resultline+=1        
    #find colored 
    error=False
    lastdate=None
    weekendstart=line
    while ((ws.Cells(line,1).Value) is not None):
        #print("line:{}".format(line))
        if len(ws.Cells(line,1).Value)==0:
            break
        date=ws.Cells(line,1).Value+"_"+ws.Cells(line,2).Value
        
        if lastdate is not None and lastdate!=date:
            #difference in date
            differencedate = datetime.strptime(date, "%Y-%m-%d_%H:%M") - datetime.strptime(lastdate, "%Y-%m-%d_%H:%M")
            #print("Difference in date {} for line {}".format(differencedate.days ,line))
            if differencedate.days>0:
                #print("Date {} is not continuous in line {}".format(date,line))
                print("Check for weekend from line {} to line {} and column{},{}".format(weekendstart,line-1,colstart,seperatorcol2))
                if not CheckWeekend(colstart,seperatorcol2,weekendstart,line-1):

                    error=True
                    break
                weekendstart=line
                #build a excel range constants.xlEdgeTop=8
                ws.Range(ws.Cells(line,1),ws.Cells(line,seperatorcol2)).Borders(8).ColorIndex = 0
                ws.Range(ws.Cells(line,1),ws.Cells(line,seperatorcol2)).Borders(8).Weight = 2
            
        lastdate=date


            
        date_object = datetime.strptime(date, "%Y-%m-%d_%H:%M")
        datestr=date_object.strftime("%a, %d.%b %H:%M")
        # print(datestr)
        lektor=None
        lektor2=None
        kommunion=None
        nomination1=0
        nomination2=0
        for col2 in range(colstart,seperatorcol2):
            if ws.Cells(line,col2).Interior.ColorIndex==6:
                if col2 in lektoren.keys():
                    if lektor==None :
                        #print("Lektor {} {}".format(datestr,lektoren[col2]))
                        lektor=lektoren[col2]
                        nomination1+=1
                    elif lektor2==None and datestr.find("8:15"):
                        lektor2=lektoren[col2]
                        nomination1+=1
                    else:    
                        print ("ERROR triple Lektor in line {}".format(line))
                        nomination1=0
                        error=True
                        lektor=None
                        lektor2=None
                        break
                if col2 in kommunionhelfer.keys():
                    if kommunion==None:
                        #print("Kommunion {} {}".format(datestr,kommunionhelfer[col2]))
                        kommunion=kommunionhelfer[col2]
                        nomination2+=1
                    else:    
                        print ("ERROR duplicate Kommunionhelfer in line {}".format(line))
                        nomination2=0
                        kommunion=None
                        error=True
                        break    
        ws.Cells(resultline,1).Value=datestr
        if lektor:
            ws.Cells(resultline,2).Value=lektor
            #print("write result {}".format(resultline))
        else:    
            #check if line is in skipline
            if line in skipline:
                print("Skip line {}".format(line))
                lektor=""
            else:
                print("Error for lektor in line {} on date:{}".format(line,datestr))    
                error=True
                break
        if lektor2:
            ws.Cells(resultline,3).Value=lektor2
        else:
            lektor2=""
        if kommunion:
            ws.Cells(resultline,4).Value=kommunion
        else:    
            kommunion=""
        print ("{}\t{};\t{}#\t{}".format(datestr,lektor,lektor2,kommunion)) 
        #for pdf
        row_data = [
            datestr,
            lektor,
            lektor2,
            kommunion]
        content.append(row_data)

        ws.Cells(line,seperatorcol1).Value=nomination1
        ws.Cells(line,seperatorcol2).Value=nomination2
        line+=1
        resultline+=1    
        if error:
            break    
        #else:
            #print("Normales Ende in line {}".format(line))
    #make each boarder black and thick
    ws.Range("A40:E"+str(resultline-1)).Borders.ColorIndex = 0
    ws.Range("A40:E"+str(resultline-1)).Borders.Weight = 2
    
    if not CheckWeekend(colstart,seperatorcol2,weekendstart,line-1):
        error=True
        
    return not error

def CheckWeekend(columnstart,columnend,line_start,line_end):
    global ws,kommunionhelfer,lektoren
    
    #print("CheckWeekend {}-{} {}-{}".format(columnstart,columnend,line_start,line_end))
    for column in range (columnstart,columnend+1):
        isbooked=False
        for line in range (line_start,line_end+1):
            if ws.Cells(line,column).Interior.ColorIndex==6:
                #print("Check column {} line {}".format(column,line))
                if isbooked and line != 20: #exception for 31.12.2025
                    if(column in lektoren.keys()):
                        print("Error double weekend booking für Lektor {} line {}".format(lektoren[column],line))
                    elif(column in kommunionhelfer.keys()): 
                        print("Error double weekend booking für Kommunionhelfer {} line {}".format(kommunionhelfer[column],line))
                    return False
                isbooked=True
    return True        
        

def create_pdf(pdf_file_name,header,conent):
    # Create instance of FPDF class
    pdf = FPDF()

    # Add a page
    pdf.add_page()
    
    # Add a title
    pdf.set_font("Arial", size=16, style="B")
    pdf.cell(125, 10, txt = "Liturgieplan "+header, align = 'L')
    pdf.set_font("Arial", size=12)
    current_date = datetime.now().strftime("%d.%m.%Y")
    #pdf.cell(200, 10, txt = f"            Stand:  {current_date}", ln = True)
    scaler=10
    pdf.image(dir_path+"\\cropped-Logo_St-Franziskus-Coloman_RGB_2024.PNG",  w = 577/scaler, h=130/scaler)
    pdf.ln()
    # Add a line break
    #pdf.ln()

    # Add some text
    #pdf.cell(200, 10, txt = "Tabelle.", ln = True)
    # Define table column headers
    headers = ["Datum/Uhrzeit", "LektorInnen", "LektorInnen", "KommunionhelferInnen "]
    col_widths = [40, 45, 45, 50]
    pdf.set_font("Arial", size=10)
    # Print headers
    for i, header in enumerate(headers):
        pdf.cell(col_widths[i], 10, header, border=1, align='C')
    pdf.ln()

    # Add rows
    high=9
    print ("lines:{}".format(len(content)))
    if len(content)>24:
        high=8
    if len(content)>28:
        high=7.3    

    for row_data in conent:
        for i, item in enumerate(row_data):
            pdf.cell(col_widths[i], high, item, border=1, align='C')
        pdf.ln()
    # Save the PDF to a file
    print("PDF file path: {}".format(pdf_file_name))
    pdf.output(pdf_file_name)

def CreateFilename(sheet):
    monthdict = {
        "JAN": "Jan_Feb_",
        "FEB": "Feb_Mar_",
        "MAR": "Mar_Apr_",
        "APR": "Apr_Mai_",
        "MAI": "Mai_Jun_",
        "JUN": "Jun_Jul_",
        "JUL": "Jul_Aug_",
        "AUG": "Aug_Sep_",
        "SEP": "Sep_Okt_",
        "OKT": "Okt_Nov_",
        "NOV": "Nov_Dez_",
        "DEZ": "Dez_Jan_" }
    month = sheet[:3].upper() 
    year= sheet[3:]
    if month not in monthdict:
        print("Error: Month {} not found in monthdict.".format(month))
    if month == "DEZ":
        year = str(int(year) + 1)
    return "{}{}".format(monthdict[month],year)

if __name__ == "__main__":
    
    
    dir_path = os.path.dirname(os.path.realpath(__file__))
    print("Dirpath:{}#".format(dir_path))
    filename=dir_path + "\\" + "Liturgieplan.xlsx"
    
    sheet="Jan27"
    #Attention remove all values for a new month
    skipline = {5:True,18:True,29:True}

    file_month=CreateFilename(sheet)
    #file_month="N_2026"
    print("Filename:{}".format(file_month))
    if ExcelSummary(filename,sheet,file_month):
        pdf_file_name = dir_path +"\\Liturgieplan_" + file_month + ".pdf"
        create_pdf(pdf_file_name,file_month,content)
        print("PDF created successfully.")






    
    