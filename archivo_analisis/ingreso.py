import pandas as pd
import io
from datetime import datetime as dt
from datetime import timedelta
df = pd.read_excel(r"C:\Users\PCC\Downloads\Explicación de reuniones no realizadas.xlsx")

columnas_seleccionadas=[df.columns[2],df.columns[8],df.columns[11],df.columns[14],df.columns[17],df.columns[20]]
data_seleccionada=df[columnas_seleccionadas]
data_seleccionada=data_seleccionada.rename(columns={columnas_seleccionadas[0]:"Hora encuesta",
                                                    columnas_seleccionadas[1]:"Cliente",
                                                    columnas_seleccionadas[2]:"Fecha conexión",
                                                    columnas_seleccionadas[3]:"Motivo",
                                                    columnas_seleccionadas[4]:"Explicación",
                                                    columnas_seleccionadas[5]:"Actividades realizadas"})





archivo = r'C:\Users\PCC\OneDrive\Consolidado Reuniones no realizadas.xlsx'


df = pd.read_excel(archivo,index=False, engine='openpyxl')
data_seleccionada["Cliente"] = data_seleccionada["Cliente"].str.strip()
df["Fecha reunion"]=df.apply(lambda x:x["Fecha de conexión"].strftime('%Y-%m-%d'),axis=1)
data_seleccionada["Fecha conexión"]=data_seleccionada.apply(lambda x:pd.to_datetime(x["Fecha conexión"],errors='coerce',infer_datetime_format=True),axis=1)
lista_no_asignados=[]
lista_nombre =[]
for index, row in data_seleccionada.iterrows():
    fecha_recepcion=row["Hora encuesta"].strftime('%Y-%m-%d')
    today=dt.today()-timedelta(2)
    today_formatted=today.strftime("%Y-%m-%d")
    fecha_conexion=row["Fecha conexión"].strftime('%Y-%m-%d')
    if len(df[df["Cliente"]==row["Cliente"]])==0:
        lista_nombre.append(row["Cliente"])
    df_aux=df[(df["Cliente"]==row["Cliente"]) &(df["Fecha reunion"]==fecha_conexion)]
    if len(df_aux)==1:
        mask=(df["Cliente"]==row["Cliente"]) &(df["Fecha reunion"]==fecha_conexion)
        if df.loc[mask,"Motivo de la inasistencia"].isna().any():
            df.loc[mask,"Motivo de la inasistencia"]=row["Motivo"]
        if df.loc[mask,"Explicacion del motivo de inasistencia"].isna().any() and not pd.isna(row["Explicación"]):
            df.loc[mask,"Explicacion del motivo de inasistencia"]=row["Explicación"]
        if df.loc[mask,"Actividades realizadas en la sesión"].isna().any():
            df.loc[mask,"Actividades realizadas en la sesión"]=row["Actividades realizadas"]
    else:
        lista_no_asignados.append(row["Cliente"])

df=df.drop(columns=["Fecha reunion"])

try:
    df.to_excel(
        archivo,
        index=False,
        engine='openpyxl',
        mode='w'  # Sobrescribe el archivo
    )
    print("✅ Cambios guardados correctamente")
except PermissionError:
    print("❌ Error: Cierra el archivo Excel antes de guardar")
except Exception as e:
    print(f"❌ Error inesperado: {str(e)}")

# 8. Resultados
print("\nClientes no asignados:", lista_no_asignados)
print("Clientes no encontrados:", lista_nombre)