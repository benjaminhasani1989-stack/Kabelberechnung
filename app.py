from flask import Flask
from openpyxl import load_workbook

app = Flask(__name__)


@app.route("/")
def home():

    return """
    <h1>Querschnittsberechnung Analyse</h1>

    <ul>
        <li><a href="/berechnung">Formeln Berechnung</a></li>
        <li><a href="/daten">Formeln Daten</a></li>
    </ul>
    """


@app.route("/berechnung")
def berechnung():

    wb = load_workbook(
        "Querschnittsberechnung_NN.xlsm",
        keep_vba=True
    )

    ws = wb["Berechnung"]

    html = """
    <h1>Formeln Blatt Berechnung</h1>

    <table border="1">
    <tr>
        <th>Zelle</th>
        <th>Formel</th>
    </tr>
    """

    for row in ws.iter_rows():

        for cell in row:

            if isinstance(cell.value, str) and cell.value.startswith("="):

                html += f"""
                <tr>
                    <td>{cell.coordinate}</td>
                    <td>{cell.value}</td>
                </tr>
                """

    html += "</table>"

    return html


@app.route("/daten")
def daten():

    wb = load_workbook(
        "Querschnittsberechnung_NN.xlsm",
        keep_vba=True
    )

    ws = wb["Daten"]

    html = """
    <h1>Formeln Blatt Daten</h1>

    <table border="1">
    <tr>
        <th>Zelle</th>
        <th>Formel</th>
    </tr>
    """

    for row in ws.iter_rows():

        for cell in row:

            if isinstance(cell.value, str) and cell.value.startswith("="):

                html += f"""
                <tr>
                    <td>{cell.coordinate}</td>
                    <td>{cell.value}</td>
                </tr>
                """

    html += "</table>"

    return html


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=10000)
