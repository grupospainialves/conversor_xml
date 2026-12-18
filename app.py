import os
import tempfile
from datetime import datetime
from flask import (
    Flask,
    render_template,
    request,
    send_file,
    flash,
    redirect,
    url_for,
    after_this_request,
)
from lxml import etree
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "chave-secreta-troque-em-producao")

MAX_XML_FILES = 3
MAX_NFES = 3

# Limite opcional de upload total (ex.: 15 MB) para proteger o plano Free
app.config["MAX_CONTENT_LENGTH"] = 15 * 1024 * 1024

NS = {"nfe": "http://www.portalfiscal.inf.br/nfe"}
NFE_TAG = "{http://www.portalfiscal.inf.br/nfe}NFe"

COLUNAS = [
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
COLUNAS_TEXTO_IDX = {0, 2, 6, 7}  # chave_nfe, serie, cod_produto, ean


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
        return datetime.fromisoformat(iso_str).strftime("%d/%m/%Y")
    except ValueError:
        return datetime.strptime(iso_str[:10], "%Y-%m-%d").strftime("%d/%m/%Y")


def iter_nfe_rows(file_stream, filename="", max_nfes=MAX_NFES, current_nfe_count=0):
    context = etree.iterparse(file_stream, events=("end",), tag=NFE_TAG, huge_tree=True)
    encontrou_nfe = False
    nfes_lidas_neste_arquivo = 0

    try:
        for _, nfe in context:
            if current_nfe_count + nfes_lidas_neste_arquivo >= max_nfes:
                raise ValueError(
                    f"Limite excedido: são permitidas no máximo {max_nfes} NF-e por conversão."
                )

            encontrou_nfe = True
            nfes_lidas_neste_arquivo += 1

            inf_nfe = nfe.find("nfe:infNFe", namespaces=NS)
            if inf_nfe is None:
                nfe.clear()
                continue

            chave_nfe = (inf_nfe.get("Id") or "").replace("NFe", "")
            ide = inf_nfe.find("nfe:ide", namespaces=NS)
            dest = inf_nfe.find("nfe:dest", namespaces=NS)

            numero_nf_raw = get_text(ide, "nfe:nNF")
            numero_nf = int(numero_nf_raw) if numero_nf_raw.isdigit() else numero_nf_raw
            serie = get_text(ide, "nfe:serie")
            data_emissao = format_date_br(get_text(ide, "nfe:dhEmi"))
            dest_nome = get_text(dest, "nfe:xNome")

            for det in inf_nfe.findall("nfe:det", namespaces=NS):
                n_item_raw = det.get("nItem", "")
                prod = det.find("nfe:prod", namespaces=NS)

                yield [
                    str(chave_nfe),
                    numero_nf,
                    str(serie),
                    data_emissao,
                    dest_nome,
                    int(n_item_raw) if n_item_raw.isdigit() else n_item_raw,
                    str(get_text(prod, "nfe:cProd")),
                    str(get_text(prod, "nfe:cEAN")),
                    get_text(prod, "nfe:xProd"),
                    to_float(get_text(prod, "nfe:qCom")),
                    to_float(get_text(prod, "nfe:vUnCom")),
                    to_float(get_text(prod, "nfe:vProd")),
                ]

            nfe.clear()
            while nfe.getprevious() is not None:
                del nfe.getparent()[0]
    finally:
        del context

    if not encontrou_nfe:
        raise ValueError(f"Estrutura NFe não encontrada em {filename}")

    return nfes_lidas_neste_arquivo


@app.errorhandler(413)
def file_too_large(_error):
    flash("O tamanho total dos arquivos excede o limite permitido (15 MB).", "error")
    return redirect(url_for("index"))


@app.route("/healthz")
def healthz():
    return "ok", 200


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        files = [
            f
            for f in request.files.getlist("xml_files")
            if f and f.filename and f.filename.lower().endswith(".xml")
        ]
        if not files:
            flash("Selecione ao menos um arquivo .xml válido.", "error")
            return redirect(url_for("index"))

        if len(files) > MAX_XML_FILES:
            flash(
                f"Envie no máximo {MAX_XML_FILES} arquivos XML por vez (você selecionou {len(files)}).",
                "error",
            )
            return redirect(url_for("index"))

        tmp_xlsx = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        tmp_xlsx_path = tmp_xlsx.name
        tmp_xlsx.close()

        wb = Workbook(write_only=True)
        ws = wb.create_sheet(title="Itens_NFe")

        header_cells = []
        for idx, col in enumerate(COLUNAS):
            cell = WriteOnlyCell(ws, value=col)
            if idx in COLUNAS_TEXTO_IDX:
                cell.number_format = "@"
            header_cells.append(cell)
        ws.append(header_cells)

        total_nfes = 0
        try:
            for f in files:
                f.stream.seek(0)
                gen = iter_nfe_rows(
                    f.stream,
                    filename=f.filename,
                    max_nfes=MAX_NFES,
                    current_nfe_count=total_nfes,
                )

                while True:
                    try:
                        row = next(gen)
                    except StopIteration as stop:
                        nfes_do_arquivo = stop.value or 0
                        total_nfes += nfes_do_arquivo
                        break

                    line_cells = []
                    for idx, val in enumerate(row):
                        cell = WriteOnlyCell(ws, value=val)
                        if idx in COLUNAS_TEXTO_IDX:
                            cell.number_format = "@"
                        line_cells.append(cell)
                    ws.append(line_cells)

            wb.save(tmp_xlsx_path)
        except Exception as exc:
            if os.path.exists(tmp_xlsx_path):
                os.remove(tmp_xlsx_path)
            flash(f"Erro ao processar XML: {exc}", "error")
            return redirect(url_for("index"))
        finally:
            try:
                wb.close()
            except Exception:
                pass

        @after_this_request
        def cleanup(response):
            try:
                if os.path.exists(tmp_xlsx_path):
                    os.remove(tmp_xlsx_path)
            except OSError:
                pass
            return response

        return send_file(
            tmp_xlsx_path,
            as_attachment=True,
            download_name="notas_fiscais_itens.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    return render_template("index.html", max_xml_files=MAX_XML_FILES)


if __name__ == "__main__":
    app.run(debug=True)