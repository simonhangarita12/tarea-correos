import pandas as pd
from datetime import datetime as dt

today=dt.now().strftime('%Y-%m-%d')
excel_file = f"archivo_analisis/resumen_{today}T.xlsx"



import warnings
warnings.filterwarnings("ignore")
data_horas = pd.read_excel(excel_file)

data_horas = data_horas.rename(columns={
    'NÃºmero de Participantes': "Numero de participantes",
    'Subject': "Empresa",
    "DisplayName": "Nombre",
    "Inicio asistencia": "inicio asistencia",
    "Fin asistencia": "fin asistencia",
    "ParticipantId": "id participante",
    "Role": "Rol",
    "Hora de ingreso": "hora de ingreso",
    "Hora de salida": "hora de salida",
    "Segundos asistencia": "segundos asistencia",
    "Tiempo conectado": "tiempo conectado",
    "TenantId": "tenant id",
    "Nombre del Tenant": "tenant",
    "MatchMeetingId": "Match Meeting Id",
    "DuraciÃ³n Planeada": "duracion planeada",
    "Inicio agendado": "inicio agendado",
    })

#eliminamos la primera fila, ya que contiene informacion del excel original, que aqui no es relevante
filt=data_horas[["Nombre","Numero de participantes","Email","Rol","Empresa","hora de ingreso","hora de salida","duracion planeada","inicio agendado","tiempo conectado","MeetingId"]]
filt=filt.drop_duplicates().reset_index(drop=True)
filt.index=filt.index+1

for i in filt.index:  
    if isinstance(filt.loc[i, "Email"], float):
        filt.loc[i, "Email"] = "None"
for i in filt.index:  
    if isinstance(filt.loc[i, "Nombre"], int):
        filt.loc[i, "Nombre"] = "None"

import re
patron  = r"analista[a-zA-Z0-9_.+-]*@talentoconsultores"
#utilizamos esta funcion auxiliar para separar los analistas
def aux_fun_error(email):
    if re.search(patron, email, re.IGNORECASE):
        return 1
    else:
        return 0
    
#Ademas en las conexiones aveces hay presentes ai notetaker de alguna forma por tanto 
# intentaremos a su vez ponerlos como analistas, ya que en realidad no cuentan como un 
# asistente de la empresa externa y pueden incluir muchas reuniones que en verdad no se 
# han dado como reuniones efectivas.
patron_ai  = r"AI Notetaker"

#creamos una nueva columna temporal asignando el valor en binario de si es el caso de un analista o no
filt["Es_analista"]= filt.apply(lambda x:aux_fun_error(x["Email"]),axis=1)
filt["Es_ia"]=filt.apply(lambda x:1 if re.search(patron_ai,x["Nombre"]) else 0,axis=1)
filt["Es_ia"]=filt.apply(lambda x:1 if x["Nombre"]=="read.ai meeting notes" else x["Es_ia"],axis=1)


from datetime import timedelta
from datetime import datetime as dt

filt["tiempo conectado"]=filt.apply(lambda x: pd.to_timedelta(x["tiempo conectado"]),axis=1)
filt["hora de ingreso"]=filt.apply(lambda x: pd.to_datetime(x["hora de ingreso"])-timedelta(hours=5) if str(x["hora de ingreso"])!="System.Object[]" else  dt(1990,1,1),axis=1)
filt["hora de salida"]=filt.apply(lambda x: pd.to_datetime(x["hora de salida"])-timedelta(hours=5) if str(x["hora de salida"])!="System.Object[]" else  dt(1990,1,1),axis=1)



#A continuacion se corrige el problema de que haya mas de un organizador en la reunion. 
# Lo cual tiene cierto sentido de forma interna, pero que nos daña los algoritmos siguientes. 
# Entonces es mejor hacer la corrección rapidamente

reunion_actual=filt["MeetingId"].iloc[0]
for i in range(filt.shape[0]):
    if filt.loc[i+1,"MeetingId"]!=reunion_actual:
        reunion_actual=filt.loc[i+1,"MeetingId"]
        numero_asistentes=filt.loc[i+1,"Numero de participantes"]
        for n in range(1,numero_asistentes):
            if filt.loc[i+1+n,"Rol"]!="Presenter":
                filt.loc[i+1+n,"Rol"]="Presenter"
#Vamos a arreglar un error que nos encontramos 
# y es que aveces a los analistas se les asigna un nombre erroneo. 
# Posiblemente de un asistente a la reunión y por tanto esto nos puede evitar 
# obtener información correcta de los analistas.

analistas= filt[filt["Es_analista"]==1]["Email"].unique()
dict_nombres={analista:[] for analista in analistas}
for i in range(filt.shape[0]):
    if filt.loc[i+1,"Es_analista"]==1:
        dict_nombres[filt.loc[i+1,"Email"]].append(filt.loc[i+1,"Nombre"])
from statistics import mode
llaves=list(dict_nombres.keys())
dict_nombres_moda={correo:mode(dict_nombres[correo]) for correo in llaves}
lista_revisar=[]
for i in range(filt.shape[0]):
    if filt.loc[i+1,"Rol"]=="Organizer" :
        numero_asistentes=filt.loc[i+1,"Numero de participantes"]
        for j in range(1,numero_asistentes):
            if filt.loc[i+j+1,"Es_analista"]==1:
                if dict_nombres_moda[filt.loc[i+j+1,"Email"]] != filt.loc[i+j+1,"Nombre"]:
                    filt.loc[i+j+1,"Es_analista"]=0
                    #En el caso de Claudia, ya confirme con ella que el problema en su caso sucede por conectarse muchas veces con varios dispositivos al tiempo
                else:
                    lista_revisar.append((i,i+j+1))
                    
filt["Es_analista"] = filt.apply(lambda x: 1 if x["Es_ia"] == 1 else x["Es_analista"], axis=1)
filt=filt.drop(columns=["Es_ia"])    

#A continuacion se presenta el algoritmo diseñado para solucionar el
# problema que sucede cuando el analista no aparece como organizador debido 
# a que no agendó la reunión.
actual_reunion=filt.loc[1,"MeetingId"]
lista_actuales=[]
posicion_ubicar=0

for i in range(filt.shape[0]):
   if filt.loc[i+1,"MeetingId"]!=actual_reunion:
      actual_reunion=filt.loc[i+1,"MeetingId"]
      posible_organizador=""
      posicion_organizador=0
      for ele in lista_actuales:
         if filt.loc[ele,"Rol"]=="Organizer":
            break
         else:
            if filt.loc[ele,"Email"] in dict_nombres_moda.keys():
               if dict_nombres_moda[filt.loc[ele,"Email"]] == filt.loc[ele,"Nombre"]:
                  
                  posible_organizador=filt.loc[ele,"Email"]
                  posicion_organizador=ele
                  break
      if posible_organizador!="":
          filt["Rol"].iloc[posicion_organizador-1]="Organizer"
          filt.iloc[posicion_organizador-1],filt.iloc[posicion_ubicar]=filt.iloc[posicion_ubicar].copy(),filt.iloc[posicion_organizador-1].copy()
      actual_reunion=filt.loc[i+1,"MeetingId"]
      lista_actuales=[]
      lista_actuales.append(i+1)
      posicion_ubicar=i
   else:
      lista_actuales.append(i+1)
      
filt=filt.drop(columns=["MeetingId"])


#en este proceso vamos a almacenar los tiempos que duraron los asistentes
#  en la reunion junto con su hora de entrada
filt["tiempos"]=filt.apply(lambda x: [], axis=1)
filt["tiempos inevitables"]=filt.apply(lambda x: [], axis=1)

for i in range(filt.shape[0]):
    if filt.loc[i+1,"Rol"]=="Organizer":
        numero_asistentes=filt.loc[i+1,"Numero de participantes"]
        if numero_asistentes>1:
          lista=[]
          inevitables=[]
          for j in range(1,numero_asistentes):
             if filt.loc[i+j+1,"Es_analista"]==0:
                lista.append(filt.loc[i+j+1,"tiempo conectado"])
                inevitables.append(filt.loc[i+j+1,"hora de ingreso"])
          
          filt.at[i+1,"tiempos"]=lista
          filt.at[i+1,"tiempos inevitables"]=inevitables
#seleccionamos como un aproximado del tiempo que duraron los asistentes 
# a la persona que mas tiempo duro dentro de la reunion y seleccionamos
#  su hora de llegada a la reunion
filt["tiempo conectado asistentes"]=filt.apply(lambda x: max(x["tiempos"])if len(x["tiempos"])>0 else 0, axis=1)
filt["tiempo de entrada inevitable"]=filt.apply(lambda x:x["tiempos inevitables"][x["tiempos"].index(max(x["tiempos"]))]if len(x["tiempos"])>0 else x["hora de ingreso"],axis=1)
filt=filt.drop(columns=["Es_analista"])  

filt["tiempo conectado asistentes"]=filt.apply(lambda x:pd.to_timedelta(x["tiempo conectado asistentes"]),axis=1)

#seleccionamos unicamente a los organizadores de las reuniones, 
# ya que dentro de esto se van a encontrar todas las reuniones de los analistas
filt=filt[filt["Rol"]=="Organizer"]
filt=filt.drop(columns=["Rol"])


#Realizaremos un filtrado de los correos utilizando expresiones regulares 
# para obtener unicamente los correos de los analistas. 
# Los cuales siempre inician por analista
import re
patron  = r"analista[a-zA-Z0-9_.+-]*@talentoconsultores"
#utilizamos esta funcion auxiliar para separar los analistas
def aux_fun(email):
    if re.search(patron, email, re.IGNORECASE):
        return email
    else:
        return "None"
filt.Email=filt.apply(lambda x: aux_fun(x.Email),axis=1) 

#Dejamos unicamente los correos de los analistas
filt=filt[filt.Email!="None"]


filt["fecha"]=filt.apply(lambda x:x["hora de ingreso"].date(),axis=1)
filt["fecha"]=filt.apply(lambda x:pd.to_datetime(x["fecha"]),axis=1)
filt=filt[filt["fecha"]==dt.strptime(today,'%Y-%m-%d')-timedelta(days=1)]
#filt1=filt[filt["fecha"]==dt.strptime(today,'%Y-%m-%d')-timedelta(days=3)]
#filt2=filt[filt["fecha"]==dt.strptime(today,'%Y-%m-%d')-timedelta(days=2)]


#Este se usara todos los dias y el otro sera para los días lunes. Para que revise todo el fin de semana
reuniones_sin_asistentes=filt[filt["Numero de participantes"]==1]
reuniones_sin_asistentes=reuniones_sin_asistentes[reuniones_sin_asistentes["tiempo conectado"]>timedelta(minutes=3)]


reuniones_con_salidas =filt[filt["Numero de participantes"]>1]
reuniones_con_salidas=reuniones_con_salidas[reuniones_con_salidas["tiempo conectado asistentes"]<timedelta(minutes=10)]
grupo_faltas=pd.concat([reuniones_sin_asistentes,reuniones_con_salidas])

"""reuniones_sin_asistentes1=filt1[filt1["Numero de participantes"]==1]
reuniones_sin_asistentes1=reuniones_sin_asistentes1[reuniones_sin_asistentes1["tiempo conectado"]>timedelta(minutes=3)]


reuniones_con_salidas1 =filt1[filt1["Numero de participantes"]>1]
reuniones_con_salidas1=reuniones_con_salidas1[reuniones_con_salidas1["tiempo conectado asistentes"]<timedelta(minutes=10)]
grupo_faltas1=pd.concat([reuniones_sin_asistentes1,reuniones_con_salidas1])

reuniones_sin_asistentes2=filt2[filt2["Numero de participantes"]==1]
reuniones_sin_asistentes2=reuniones_sin_asistentes2[reuniones_sin_asistentes2["tiempo conectado"]>timedelta(minutes=3)]


reuniones_con_salidas2 =filt2[filt2["Numero de participantes"]>1]
reuniones_con_salidas2=reuniones_con_salidas2[reuniones_con_salidas2["tiempo conectado asistentes"]<timedelta(minutes=10)]
grupo_faltas2=pd.concat([reuniones_sin_asistentes2,reuniones_con_salidas2])
grupo_faltas=pd.concat([grupo_faltas1,grupo_faltas2])"""


df=grupo_faltas[["Empresa","Nombre","hora de ingreso","hora de salida"]]

#Lo siguiente solo se va usar para filtrar casos que no deberían entrar al correo 
# con reuniones no realizadas
#print(df[df["Empresa"]=="Asesoría Vía firma colombia "])
fecha_str1="2025-10-10 07:49:21.953000"
fecha_dt1 = dt.strptime(fecha_str1, "%Y-%m-%d %H:%M:%S.%f")
fecha_str2="2025-10-10 11:07:40.893000"
fecha_dt2 = dt.strptime(fecha_str2, "%Y-%m-%d %H:%M:%S.%f")
fecha_str3="2025-08-21 15:28:15.132000"
fecha_dt3 = dt.strptime(fecha_str3, "%Y-%m-%d %H:%M:%S.%f")
fecha_str4="2025-07-11 10:26:33.123000"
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


