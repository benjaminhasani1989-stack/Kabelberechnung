from flask import Flask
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

    mapping = {
        "B4": wsQB["B1"].value,
        "C4": wsQD["CM4"].value,
        "D4": wsQD["P4"].value,
        "E4": wsQB["C12"].value,
        "F4": wsQD["M4"].value,
        "G4": wsQD["AO4"].value,
        "H4": wsQB["C13"].value,
        "I4": wsQB["C9"].value,
        "J4": wsQD["CE4"].value,
        "K4": wsQD["CA4"].value,
        "L4": wsQB["C17"].value,
        "M4": wsQD["EU4"].value,
        "N4": wsQB["I12"].value,
        "O4": wsQB["I9"].value,
        "P4": wsQB["I14"].value,
        "Q4": wsQB["C4"].value,
        "S4": wsQB["I4"].value,
        "T4": wsQB["J4"].value,
        "U4": wsQB["I13"].value,
        "V4": wsQB["H25"].value,
        "W4": wsQD["CD4"].value,
        "X4": wsQD["CG4"].value,
        "Y4": wsQD["EL5"].value,
        "Z4": wsQB["C23"].value,
        "AA4": wsQD["EJ7"].value,
        "AB4": wsQB["H3"].value,
        "AC4": wsQB["C5"].value,
        "AD4": wsQB["I7"].value,
        "AE4": wsQB["I6"].value
    }

    for ziel, wert in mapping.items():
        wsZ[ziel] = wert

    # Entspricht VBA:
    # wsZ.Range("R4").FormulaR1C1 = "=RC[11]*RC[1]"
    try:
        q = float(wsZ["Q4"].value or 0)
        s = float(wsZ["S4"].value or 0)
        wsZ["R4"] = q * s
    except:
        wsZ["R4"] = 0

    wb.save("Querschnittsberechnung_NN.xlsm")

    return f"""
    <h1>Fertig</h1>

    <p>Kabelliste wurde aktualisiert.</p>

    <p>B4 = {wsZ['B4'].value}</p>
    <p>C4 = {wsZ['C4'].value}</p>
    <p>D4 = {wsZ['D4'].value}</p>

    <a href="/">Zurück</a>
    """


if __name__ == "__main__":
    app.run()
@app.route("/analyse")
def analyse():

    wb = load_workbook(
        "Querschnittsberechnung_NN.xlsm",
        keep_vba=True
    )

    result = "<h1>Arbeitsblätter</h1><ul>"

    for sheet in wb.sheetnames:
        result += f"<li>{sheet}</li>"

    result += "</ul>"

    return result
