import pandas as pd
from datetime import datetime as dt
import mysql.connector as mariadb
import parametros as par
import warnings
from datetime import timedelta

"""today=dt.now().strftime('%Y-%m-%d')
excel_file = f"archivo_analisis/resumen_{today}T.xlsx"




warnings.filterwarnings("ignore")
data_horas = pd.read_excel(excel_file)"""
 
mariadb_connection = mariadb.connect(user=par.usuario,
                                    password=par.password,
                                    host=par.host,
                                    port=par.puerto,
                                    database=par.bd)
create_cursor = mariadb_connection.cursor()
sql_statement = "SELECT * FROM vista_reuniones"
create_cursor.execute(sql_statement)
result = create_cursor.fetchall()
columns=['Nombre','Empresa','hora de ingreso','duracion planeada',
        'tiempo conectado','tiempo conectado asistentes','tiempo muerto inevitable',
        'tiempo muerto','diferencia tiempo','tiempo muerto real','reuniones','fecha']
filt= pd.DataFrame(result, columns=columns)
filt["hora de ingreso"]=filt.apply(lambda x:pd.to_datetime(x["hora de ingreso"]),axis=1)
filt["duracion planeada"]=filt.apply(lambda x:pd.to_timedelta(x["duracion planeada"]),axis=1)
filt["tiempo conectado"]=filt.apply(lambda x:pd.to_timedelta(x["tiempo conectado"]),axis=1)
filt["tiempo conectado asistentes"]=filt.apply(lambda x:pd.to_timedelta(x["tiempo conectado asistentes"]),axis=1)
filt["tiempo muerto inevitable"]=filt.apply(lambda x:pd.to_timedelta(x["tiempo muerto inevitable"]),axis=1)
filt["tiempo muerto"]=filt.apply(lambda x:pd.to_timedelta(x["tiempo muerto"]),axis=1)
filt["tiempo muerto real"]=filt.apply(lambda x:pd.to_timedelta(x["tiempo muerto real"]),axis=1)
filt["fecha"]=filt.apply(lambda x:pd.to_datetime(x["fecha"]),axis=1)
filt["hora de salida"]=filt.apply(lambda x:x["hora de ingreso"]+x["tiempo conectado"],axis=1)

fecha_inicial=dt.combine(dt.today()-timedelta(days=1),dt.min.time())
fecha_final=dt.combine(dt.today()-timedelta(days=1),dt.max.time())

reuniones_sin_asistentes=filt[(filt["tiempo conectado asistentes"]<timedelta(minutes=10))
                              & (filt["fecha"]>=fecha_inicial)
                              & (filt["fecha"]<=fecha_final)
                              & (filt["reuniones"]==1)]


df=reuniones_sin_asistentes[["Empresa","Nombre","hora de ingreso","hora de salida"]]

#Lo siguiente solo se va usar para filtrar casos que no deberían entrar al correo 
# con reuniones no realizadas
#print(df[df["Empresa"]=="Asesoría Vía firma colombia "])
fecha_str1="2025-12-09 16:00:26.409000"
fecha_dt1 = dt.strptime(fecha_str1, "%Y-%m-%d %H:%M:%S.%f")
fecha_str2="2025-11-28 08:59:09.105000"
fecha_dt2 = dt.strptime(fecha_str2, "%Y-%m-%d %H:%M:%S.%f")
fecha_str3="2025-09-05 14:03:57.498000"
fecha_dt3 = dt.strptime(fecha_str3, "%Y-%m-%d %H:%M:%S.%f")
fecha_str4="2025-05-23 14:51:58.502000"
fecha_dt4 = dt.strptime(fecha_str4, "%Y-%m-%d %H:%M:%S.%f")
fecha_str5="2025-05-13 09:49:37.279000"
fecha_dt5 = dt.strptime(fecha_str5, "%Y-%m-%d %H:%M:%S.%f")
fecha_str6="2025-05-13 07:13:09.155000"
fecha_dt6 = dt.strptime(fecha_str6, "%Y-%m-%d %H:%M:%S.%f")
fecha_str7="2025-05-09 09:15:35.585000"
fecha_dt7 = dt.strptime(fecha_str7, "%Y-%m-%d %H:%M:%S.%f")

df=df[df["hora de ingreso"]!=fecha_dt1]
df=df[df["hora de ingreso"]!=fecha_dt2]
df=df[df["hora de ingreso"]!=fecha_dt3]
df=df[df["hora de ingreso"]!=fecha_dt4]
df=df[df["hora de ingreso"]!=fecha_dt5]
df=df[df["hora de ingreso"]!=fecha_dt6]
df=df[df["hora de ingreso"]!=fecha_dt7]


df=df.sort_values(by="Nombre")


html = """
<!DOCTYPE html>
<html>
<head>
</head>
<body>
<h2>Reporte de Reuniones No Realizadas</h2>
<table style="border-collapse: collapse; width: 100%; font-family: Arial, sans-serif;">
  <tr>
    <th style="border: 1px solid #dddddd; text-align: left; padding: 8px; background-color: #f2f2f2; font-weight: bold;">Cliente</th>
    <th style="border: 1px solid #dddddd; text-align: left; padding: 8px; background-color: #f2f2f2; font-weight: bold;">Analista</th>
    <th style="border: 1px solid #dddddd; text-align: left; padding: 8px; background-color: #f2f2f2; font-weight: bold;">Hora de conexión</th>
    <th style="border: 1px solid #dddddd; text-align: left; padding: 8px; background-color: #f2f2f2; font-weight: bold;">Hora de desconexión</th>
  </tr>
"""


for i, row in df.iterrows():
    
    row_bg_color = "#f9f9f9" if (i % 2 != 0) else "white" 

    hora_ingreso_str = str(row['hora de ingreso']) if pd.notna(row['hora de ingreso']) else ''
    hora_salida_str = str(row['hora de salida']) if pd.notna(row['hora de salida']) else ''

    html += f"""
  <tr style="background-color: {row_bg_color};">
    <td style="border: 1px solid #dddddd; text-align: left; padding: 8px;">{row['Empresa']}</td>
    <td style="border: 1px solid #dddddd; text-align: left; padding: 8px;">{row['Nombre']}</td>
    <td style="border: 1px solid #dddddd; text-align: left; padding: 8px;">{hora_ingreso_str}</td>
    <td style="border: 1px solid #dddddd; text-align: left; padding: 8px;">{hora_salida_str}</td>
  </tr>
"""

html += """
</table>
<p>Total de registros: {}</p>
</body>
</html>
""".format(len(df))


from win32com.client import Dispatch
import pandas as pd


df=df.rename(columns={"Empresa":"Cliente",
                      "Nombre":"Analista",
                      "hora de ingreso":"Fecha de Conexión",
                      "hora de salida":"Fecha de desconexión"}
                      )


df.to_excel("Reuniones_sin_asistencia.xlsx")
#df["Fecha de Conexión"]=df.apply(lambda x:str(x["Fecha de Conexión"]),axis=1)
#df["Fecha de desconexión"]=df.apply(lambda x:str(x["Fecha de desconexión"]),axis=1)

outlook = Dispatch("Outlook.Application")
draft = outlook.CreateItem(0)
draft.Subject =  f"Reuniones no realizadas - {pd.Timestamp.now().strftime('%Y-%m-%d')}"
draft.HTMLBody = html
draft.Save()
print("Correo enviado al draft")