from dash import html, dcc, Input, Output,callback, Dash
import plotly.express as px
import pandas as pd 
import dash_bootstrap_components as dbc
import numpy as np
data=pd.read_csv("ensayos/WorldCupMatches.csv")


dataset=data[["Year","Home Team Name","Home Team Goals","Away Team Goals","Away Team Name","Datetime"]]
dataset=dataset.dropna()
dataset["Year"]=dataset["Year"].astype(int)

Home=dataset[["Year","Home Team Name","Home Team Goals","Away Team Goals"]]
Away=dataset[["Year","Away Team Name","Away Team Goals","Home Team Goals"]]
Home=Home.rename(columns={"Home Team Name":"Team","Home Team Goals":"Goals","Away Team Goals":"Goals Conceded"})
Away=Away.rename(columns={"Away Team Name":"Team","Away Team Goals":"Goals","Home Team Goals":"Goals Conceded"})
data=pd.concat([Home, Away])
data=data.sort_values(by="Year")
data

media=data.groupby("Year").mean("Goals")
median=data.groupby("Year").median("Goals")
teams=data.groupby(["Team","Year"]).sum()
teams=teams.reset_index()
teams=teams.sort_values(by="Year")
teams

wc2014=teams[teams["Year"]==2014]

from countryinfo import CountryInfo


def change(team):
    if team=="C�te d'Ivoire":
        return "Ivory Coast"
    elif team=='rn">Bosnia and Herzegovina':
        return "Bosnia and Herzegovina"
    elif team=="England":
        return "UK"
    elif team=="IR Iran":
        return "Iran"
    elif team=="Korea Republic":
        return "South Korea"
    else:
        return team
  

wc2014["Team"]=wc2014.apply(lambda x:change(x["Team"]),axis=1)
wc2014["Lat"]=wc2014.apply(lambda x:CountryInfo(x["Team"]).latlng()[0],axis=1)
wc2014["Lon"]=wc2014.apply(lambda x:CountryInfo(x["Team"]).latlng()[1],axis=1)
wc2014


option=["Goals","Goals Conceded"]
app=Dash(__name__,external_stylesheets=[dbc.themes.BOOTSTRAP])
app.layout=dbc.Container([
    html.H1("World Cup Goal statistics by country", style={"text-align": "center"}),
    dbc.Row([
        dbc.Col([
            dcc.Dropdown(
                id="selector",
                options=option,
                value="Goals",
                multi=False
            )
        ])
    ]),
    dbc.Row([
        dbc.Col([
            dcc.Graph(figure={},id="figure")
        ])
    ]),

])
@app.callback(Output("figure","figure"),
        Input("selector", "value"),
         )
def plot_graph(option_selected):
    figure=px.scatter_geo(
                wc2014,
                lat="Lat",
                lon="Lon",
                size=option_selected,
                color="Team",
                hover_name="Team",
                projection="natural earth",
                title="World Map: {} by Country".format(option_selected)
            )
    return figure.to_dict()
if __name__ == "__main__":
    app.run(debug=True)