from flask import Flask
from openpyxl import load_workbook

app = Flask(__name__)


@app.route("/")
def home():

    return """
    <h1>Kabelberechnung Analyse</h1>

    <ul>
        <li><a href='/analyse'>Formelanalyse Berechnung</a></li>
    </ul>
    """


@app.route("/analyse")
def analyse():

    wb = load_workbook(
        "Querschnittsberechnung_NN.xlsm",
        keep_vba=True
    )

    ws = wb["Berechnung"]

    html = """
    <html>
    <body>

    <h1>Alle Formeln im Blatt Berechnung</h1>

    <table border='1' cellpadding='5'>
        <tr>
            <th>Zelle</th>
            <th>Formel</th>
        </tr>
    """

    for row in ws.iter_rows():

        for cell in row:

            if isinstance(cell.value, str):

                if cell.value.startswith("="):

                    html += f"""
                    <tr>
                        <td>{cell.coordinate}</td>
                        <td>{cell.value}</td>
                    </tr>
                    """

    html += """
    </table>

    </body>
    </html>
    """

    return html


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=10000)
