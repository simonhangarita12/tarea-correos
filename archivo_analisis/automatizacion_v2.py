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
fecha_str1="2025-07-08 11:01:55.347000"
fecha_dt1 = dt.strptime(fecha_str1, "%Y-%m-%d %H:%M:%S.%f")
fecha_str2="2025-07-07 09:05:00.340000"
fecha_dt2 = dt.strptime(fecha_str2, "%Y-%m-%d %H:%M:%S.%f")
fecha_str3="2025-06-16 16:16:12.282000"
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


from win32com.client import Dispatch

html = """
<!DOCTYPE html>
<html>
<head>
<style>
  table {
    border-collapse: collapse;
    width: 100%;
    font-family: Arial, sans-serif;
  }
  th, td {
    border: 1px solid #dddddd;
    text-align: left;
    padding: 8px;
  }
  th {
    background-color: #f2f2f2;
    font-weight: bold;
  }
  tr:nth-child(even) {
    background-color: #f9f9f9;
  }
</style>
</head>
<body>
<h2>Reporte de Reuniones No Realizadas</h2>
<table>
  <tr>
    <th>Cliente</th>
    <th>Analista</th>
    <th>Hora de conexión</th>
    <th>Hora de desconexión</th>
  </tr>
"""


for _, row in df.iterrows():
    html += f"""
  <tr>
    <td>{row['Empresa']}</td>
    <td>{row['Nombre']}</td>
    <td>{row['hora de ingreso']}</td>
    <td>{row['hora de salida']}</td>
  </tr>
"""

html += """
</table>
<p>Total de registros: {}</p>
</body>
</html>
""".format(len(df))


outlook = Dispatch("Outlook.Application")
draft = outlook.CreateItem(0)
draft.Subject =  f"Reuniones no realizadas - {pd.Timestamp.now().strftime('%Y-%m-%d')}"
draft.HTMLBody = html
draft.Save()

df=df.rename(columns={"Empresa":"Cliente",
                      "Nombre":"Analista",
                      "hora de ingreso":"Fecha de Conexión",
                      "hora de salida":"Fecha de desconexión"}
                      )


df.to_excel("Reuniones_sin_asistencia.xlsx")
print("Correo creado exitosamente en Borradores de Outlook")