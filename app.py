from flask import Flask, request
from openpyxl import load_workbook

app = Flask(__name__)

@app.route("/")
def home():

    wb = load_workbook(
        "Querschnittsberechnung_NN.xlsm",
        keep_vba=True
    )

    wsQB = wb["Berechnung"]

    return f"""
    <h1>Kabelberechnung</h1>

    <p>B1 = {wsQB['B1'].value}</p>

    <form action="/kabelliste">
        <button type="submit">
            Kabelliste aktualisieren
        </button>
    </form>
    """


@app.route("/kabelliste")
def kabelliste():

    wb = load_workbook(
        "Querschnittsberechnung_NN.xlsm",
        keep_vba=True
    )

    wsQB = wb["Berechnung"]
    wsQD = wb["Daten"]
    wsZ = wb["Kabelliste"]

    wsZ["B4"] = wsQB["B1"].value
    wsZ["C4"] = wsQD["CM4"].value
    wsZ["D4"] = wsQD["P4"].value

    wb.save("Querschnittsberechnung_NN.xlsm")

    return """
    <h1>Fertig</h1>
    <p>Kabelliste wurde aktualisiert.</p>
    <a href="/">Zurück</a>
    """

if __name__ == "__main__":
    app.run()
