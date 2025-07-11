import win32com.client
import pandas as pd

excel = win32com.client.gencache.EnsureDispatch("Excel.Application")
excel.Visible = False  # Optional: Show Excel
workbook = excel.Workbooks.Open(r"C:\Users\PCC\Downloads\Explicación de reuniones no realizadas.xlsx")
sheet = workbook.Sheets(1)  


data = sheet.Range("I1:U10").Value
df = pd.DataFrame(data)
workbook.Close(False)
excel.Quit()

print(df.columns)
