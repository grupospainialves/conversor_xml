import csv
import io
import os
import tempfile
from collections import defaultdict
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
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "chave-secreta-troque-em-producao")

MAX_XML_FILES = 3
MAX_NFES = 3
ALLOWED_PLANILHA_EXTS = (".xlsx", ".csv")

# Limite opcional de upload total (ex.: 15 MB) para proteger o plano Free
app.config["MAX_CONTENT_LENGTH"] = 15 * 1024 * 1024

NS = {"nfe": "http://www.portalfiscal.inf.br/nfe"}
NFE_TAG = "{http://www.portalfiscal.inf.br/nfe}NFe"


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


def normalizar_texto(valor):
    if valor is None:
        return ""
    return str(valor).strip()


def normalizar_chave_doc(valor):
    texto = normalizar_texto(valor)
    if texto.endswith(".0"):
        texto = texto[:-2]
    return texto.lstrip("0") or "0"


def normalizar_ean(valor):
    ean = normalizar_texto(valor)
    if ean.endswith(".0"):
        ean = ean[:-2]
    return ean


def normalizar_cabecalho(col):
    mapa = str.maketrans("áàâãéêíóôõúç", "aaaaeeiooouc")
    texto = normalizar_texto(col).lower().translate(mapa)
    return texto.replace(" ", "_").replace("-", "_")


def iter_nfe_itens(file_stream, filename="", max_nfes=MAX_NFES, current_nfe_count=0):
    context = etree.iterparse(file_stream, events=("end",), tag=NFE_TAG, huge_tree=True)
    encontrou_nfe = False
    nfes_lidas_neste_arquivo = 0

    try:
        for _, nfe in context:
            if current_nfe_count + nfes_lidas_neste_arquivo >= max_nfes:
                raise ValueError(
                    f"Limite excedido: são permitidas no máximo {max_nfes} NF-e por processamento."
                )

            encontrou_nfe = True
            nfes_lidas_neste_arquivo += 1

            inf_nfe = nfe.find("nfe:infNFe", namespaces=NS)
            if inf_nfe is None:
                nfe.clear()
                continue

            ide = inf_nfe.find("nfe:ide", namespaces=NS)
            numero_nf = normalizar_chave_doc(get_text(ide, "nfe:nNF"))
            serie = normalizar_chave_doc(get_text(ide, "nfe:serie"))

            itens_agrupados = {}
            itens_sem_ean = []

            for det in inf_nfe.findall("nfe:det", namespaces=NS):
                prod = det.find("nfe:prod", namespaces=NS)
                ean = normalizar_ean(get_text(prod, "nfe:cEAN"))
                descricao = get_text(prod, "nfe:xProd")
                qtd = to_float(get_text(prod, "nfe:qCom"))

                item = {
                    "nf": numero_nf,
                    "serie": serie,
                    "ean": ean,
                    "descricao": descricao,
                    "qtd": qtd,
                }

                if ean and ean.upper() != "SEM GTIN":
                    if ean in itens_agrupados:
                        itens_agrupados[ean]["qtd"] += qtd
                    else:
                        itens_agrupados[ean] = item
                else:
                    itens_sem_ean.append(item)

            for item in list(itens_agrupados.values()) + itens_sem_ean:
                yield item

            nfe.clear()
            while nfe.getprevious() is not None:
                del nfe.getparent()[0]
    finally:
        del context

    if not encontrou_nfe:
        raise ValueError(f"Estrutura NFe não encontrada em {filename}")

    return nfes_lidas_neste_arquivo


def _extrair_indices_planilha(header):
    idx_map = {normalizar_cabecalho(c): i for i, c in enumerate(header)}
    i_nf = idx_map.get("nf")
    i_serie = idx_map.get("serie")
    i_ean = idx_map.get("cod_barras") or idx_map.get("ean")
    if None in (i_nf, i_serie, i_ean):
        raise ValueError("A planilha deve conter as colunas: NF, Série e Cód_barras.")
    return i_nf, i_serie, i_ean


def ler_planilha_contagem(file_storage):
    """Agrupa e conta ocorrências de (NF, Série, Cód_barras) na planilha."""
    nome = (file_storage.filename or "").lower()
    contagem = defaultdict(float)
    linhas_lidas = 0

    if nome.endswith(".xlsx"):
        wb = load_workbook(file_storage.stream, read_only=True, data_only=True)
        try:
            ws = wb.active
            rows_iter = ws.iter_rows(values_only=True)
            header = next(rows_iter, None)
            if not header:
                raise ValueError("A planilha está vazia.")

            i_nf, i_serie, i_ean = _extrair_indices_planilha(header)
            for row in rows_iter:
                if not row or all(v is None or str(v).strip() == "" for v in row):
                    continue
                nf = normalizar_chave_doc(row[i_nf])
                serie = normalizar_chave_doc(row[i_serie])
                ean = normalizar_ean(row[i_ean])
                if not ean:
                    continue
                contagem[(nf, serie, ean)] += 1.0
                linhas_lidas += 1
        finally:
            wb.close()
    elif nome.endswith(".csv"):
        raw = file_storage.stream.read().decode("utf-8-sig", errors="replace")
        delim = ";" if raw.count(";") >= raw.count(",") else ","
        reader = csv.reader(io.StringIO(raw), delimiter=delim)
        header = next(reader, None)
        if not header:
            raise ValueError("O CSV está vazio.")

        i_nf, i_serie, i_ean = _extrair_indices_planilha(header)
        for row in reader:
            if not row or all(not str(c).strip() for c in row):
                continue
            nf = normalizar_chave_doc(row[i_nf])
            serie = normalizar_chave_doc(row[i_serie])
            ean = normalizar_ean(row[i_ean])
            if not ean:
                continue
            contagem[(nf, serie, ean)] += 1.0
            linhas_lidas += 1
    else:
        raise ValueError("Envie uma planilha em formato .xlsx ou .csv.")

    if linhas_lidas == 0:
        raise ValueError("Nenhum registro válido encontrado na planilha.")

    return contagem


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
        xml_files = [
            f
            for f in request.files.getlist("xml_files")
            if f and f.filename and f.filename.lower().endswith(".xml")
        ]
        planilhas = [
            f
            for f in request.files.getlist("planilha_files")
            if f and f.filename and f.filename.lower().endswith(ALLOWED_PLANILHA_EXTS)
        ]

        if not xml_files:
            flash("Selecione ao menos um arquivo XML da NF-e.", "error")
            return redirect(url_for("index"))

        if not planilhas:
            flash("Selecione uma planilha (.xlsx ou .csv) com NF, Série e Cód_barras.", "error")
            return redirect(url_for("index"))

        if len(xml_files) > MAX_XML_FILES:
            flash(
                f"Envie no máximo {MAX_XML_FILES} arquivos XML por vez (você selecionou {len(xml_files)}).",
                "error",
            )
            return redirect(url_for("index"))

        xml_qtd = defaultdict(float)
        xml_desc = {}
        total_nfes = 0

        tmp_xlsx = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        tmp_xlsx_path = tmp_xlsx.name
        tmp_xlsx.close()

        wb = Workbook(write_only=True)
        ws = wb.create_sheet(title="Diferencas_NFe")

        try:
            for xf in xml_files:
                xf.stream.seek(0)
                gen = iter_nfe_itens(
                    xf.stream,
                    filename=xf.filename,
                    max_nfes=MAX_NFES,
                    current_nfe_count=total_nfes,
                )
                while True:
                    try:
                        item = next(gen)
                    except StopIteration as stop:
                        total_nfes += stop.value or 0
                        break

                    chave = (item["nf"], item["serie"], item["ean"])
                    xml_qtd[chave] += item["qtd"]
                    if item["descricao"]:
                        xml_desc[chave] = item["descricao"]

            plan_qtd = defaultdict(float)
            for pf in planilhas:
                pf.stream.seek(0)
                parcial = ler_planilha_contagem(pf)
                for chave, qtd in parcial.items():
                    plan_qtd[chave] += qtd

            headers = [
                "NF",
                "Série",
                "Cód_barras",
                "Descrição",
                "Qtd_XML",
                "Qtd_Planilha",
                "Diferença",
                "Status",
            ]
            header_cells = [WriteOnlyCell(ws, value=col) for col in headers]
            ws.append(header_cells)

            todas_chaves = sorted(set(xml_qtd.keys()) | set(plan_qtd.keys()))
            for nf, serie, ean in todas_chaves:
                q_xml = xml_qtd.get((nf, serie, ean), 0.0)
                q_plan = plan_qtd.get((nf, serie, ean), 0.0)
                diff = q_plan - q_xml

                if diff > 0:
                    status = "Sobra"
                elif diff < 0:
                    status = "Falta"
                else:
                    status = "OK"

                row_vals = [
                    int(nf) if nf.isdigit() else nf,
                    serie,
                    ean,
                    xml_desc.get((nf, serie, ean), ""),
                    q_xml,
                    q_plan,
                    diff,
                    status,
                ]
                line_cells = []
                for idx, val in enumerate(row_vals):
                    cell = WriteOnlyCell(ws, value=val)
                    if idx in {1, 2}:
                        cell.number_format = "@"
                    line_cells.append(cell)
                ws.append(line_cells)

            wb.save(tmp_xlsx_path)
        except Exception as exc:
            if os.path.exists(tmp_xlsx_path):
                os.remove(tmp_xlsx_path)
            flash(f"Erro ao processar conferência: {exc}", "error")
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
            download_name="relatorio_diferencas_nfe.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    return render_template("index.html", max_xml_files=MAX_XML_FILES)


if __name__ == "__main__":
    app.run(debug=True)