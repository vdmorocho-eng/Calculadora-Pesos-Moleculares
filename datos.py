
import json

def cargar_compuestos():

    with open("data/compuestos.json",
              encoding="utf-8") as archivo:

        return json.load(archivo)
