from flask import Flask
from openpyxl import load_workbook

app = Flask(__name__)

@app.route("/")
def home():

    wb = load_workbook(
        "Querschnittsberechnung_NN.xlsm",
        keep_vba=True
    )

    ws = wb["Berechnung"]

    wert = ws["B1"].value

    return f"""
    <h1>Kabelberechnung</h1>
    <p>B1 = {wert}</p>
    """
