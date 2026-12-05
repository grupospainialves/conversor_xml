import io
from datetime import datetime
from flask import Flask, render_template, request, send_file, flash, redirect, url_for
from lxml import etree
import pandas as pd

app = Flask(__name__)
app.secret_key = "chave-secreta-troque-em-producao"

NS = {"nfe": "http://www.portalfiscal.inf.br/nfe"}


def get_text(parent, xpath, default=""):
    if parent is None:
        return default
    found = parent.xpath(xpath, namespaces=NS)
    if not found:
        return default
    el = found[0]
    if isinstance(el, str):
        return el.strip()
    return (el.text or default).strip()


def to_float(val):
    try:
        return float(val) if val not in ("", None) else 0.0
    except ValueError:
        return 0.0


def format_date_br(iso_str):
    if not iso_str:
        return ""
    try:
        # Converte '2026-12-01T15:22:15-03:00' para '01/12/2026'
        return datetime.fromisoformat(iso_str).strftime("%d/%m/%Y")
    except ValueError:
        # Fallback caso venha apenas '2026-12-01'
        return datetime.strptime(iso_str[:10], "%Y-%m-%d").strftime("%d/%m/%Y")


def parse_nfe_xml(file_bytes, filename=""):
    root = etree.fromstring(file_bytes)

    nfe = root if root.tag.endswith("NFe") else root.find(".//{http://www.portalfiscal.inf.br/nfe}NFe")
    if nfe is None:
        raise ValueError(f"Estrutura NFe não encontrada em {filename}")

    inf_nfe = nfe.find("nfe:infNFe", namespaces=NS)
    chave_nfe = (inf_nfe.get("Id") or "").replace("NFe", "")

    ide = inf_nfe.find("nfe:ide", namespaces=NS)
    dest = inf_nfe.find("nfe:dest", namespaces=NS)

    numero_nf_raw = get_text(ide, "nfe:nNF")
    numero_nf = int(numero_nf_raw) if numero_nf_raw.isdigit() else numero_nf_raw
    serie = get_text(ide, "nfe:serie")
    data_emissao = format_date_br(get_text(ide, "nfe:dhEmi"))
    dest_nome = get_text(dest, "nfe:xNome")

    rows = []
    for det in inf_nfe.findall("nfe:det", namespaces=NS):
        n_item_raw = det.get("nItem", "")
        prod = det.find("nfe:prod", namespaces=NS)

        rows.append({
            "chave_nfe": str(chave_nfe),
            "numero_nf": numero_nf,
            "serie": str(serie),
            "data_emissao": data_emissao,
            "dest_nome": dest_nome,
            "n_item": int(n_item_raw) if n_item_raw.isdigit() else n_item_raw,
            "cod_produto": str(get_text(prod, "nfe:cProd")),
            "ean": str(get_text(prod, "nfe:cEAN")),
            "descricao": get_text(prod, "nfe:xProd"),
            "qtd": to_float(get_text(prod, "nfe:qCom")),
            "vl_unit": to_float(get_text(prod, "nfe:vUnCom")),
            "vl_prod": to_float(get_text(prod, "nfe:vProd")),
        })

    return rows


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        files = [f for f in request.files.getlist("xml_files") if f and f.filename.lower().endswith(".xml")]
        if not files:
            flash("Selecione ao menos um arquivo .xml válido.", "error")
            return redirect(url_for("index"))

        all_rows = []
        try:
            for f in files:
                all_rows.extend(parse_nfe_xml(f.read(), f.filename))
        except Exception as exc:
            flash(f"Erro ao processar XML: {exc}", "error")
            return redirect(url_for("index"))

        colunas = [
            "chave_nfe",
            "numero_nf",
            "serie",
            "data_emissao",
            "dest_nome",
            "n_item",
            "cod_produto",
            "ean",
            "descricao",
            "qtd",
            "vl_unit",
            "vl_prod",
        ]
        df = pd.DataFrame(all_rows, columns=colunas)

        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Itens_NFe")
            ws = writer.sheets["Itens_NFe"]

            # Mantém colunas de código/chave como texto no Excel
            colunas_texto = {"A", "C", "G", "H"}  # chave_nfe, serie, cod_produto, ean
            for col_letter in colunas_texto:
                for cell in ws[col_letter][1:]:
                    cell.number_format = "@"

        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="notas_fiscais_itens.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    return render_template("index.html")


if __name__ == "__main__":
    app.run(debug=True)