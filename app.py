
"""Dashboard local de onboarding com importação de arquivos Excel."""

import argparse
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
import json
from pathlib import Path
import re
import unicodedata
from urllib.parse import unquote
from warnings import filterwarnings
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

ROOT = Path(__file__).resolve().parent
DASHBOARD_PAGE = ROOT / "dashboard.html"
DASHBOARD_FILE_ERROR = (
    "Não foi possível abrir dashboard.html. Extraia todos os arquivos do ZIP "
    "e mantenha dashboard.html na mesma pasta que app.py."
)
MAX_UPLOAD = 15 * 1024 * 1024


class IncompatibleWorkbook(ValueError):
    """O arquivo não tem o cabeçalho operacional esperado."""


TICKET_ID = re.compile(r"\b(RITM|INC|REQ|SCTASK|TASK|CHG|SR|RDM)[\s-]*(\d+)\b")
EMPTY = {"", "-", "–", "—", "N/A", "NA", "NAN"}
EXCLUDED = {
    "ADMISSAO POSTERGADA", "EXCLUSAO DE MATRICULA", "SOMENTE CONFIGURACAO",
    "DUPLICIDADE", "ADMISSAO CANCELADA", "CANCELADO",
}


def cell(value):
    value = "" if value is None else str(value).strip()
    return "" if value.upper() in EMPTY else value


def normalized(value):
    value = unicodedata.normalize("NFKD", cell(value).upper())
    return " ".join("".join(c for c in value if not unicodedata.combining(c)).split())


def delivery_status(value):
    status = normalized(value)

    if status in EXCLUDED:
        return "Fora do fluxo"

    # Entregue na localidade não significa entrega ao colaborador.
    if "ENTREGUE NA LOCALIDADE" in status or "ENTREGUE NO SITE" in status:
        return "Na localidade"

    # Os dois status abaixo contam como equipamento entregue.
    if status in {
        "EQUIPTO. ENTREGUE",
        "EQUIPTO ENTREGUE",
        "EQUIPAMENTO ENTREGUE",
        "ENTREGUE",
        "PROCESSO LOGISTICO - ENTREGUE",
        "PROCESSO LOGISTICO ENTREGUE",
    }:
        return "Entregue"

    if "PROCESSO LOGISTICO" in status or status == "EM TRANSITO":
        return "Em trânsito"

    return "Pendente"


def ticket_status(value):
    status = normalized(value)

    if status in {
        "ABERTO", "ABERTA", "EM ABERTO", "EM ANDAMENTO", "EM ATENDIMENTO",
        "PENDENTE", "NOVO", "OPEN", "IN PROGRESS"
    }:
        return "Aberto"

    if status in {
        "FECHADO", "FECHADA", "ENCERRADO", "ENCERRADA", "RESOLVIDO",
        "RESOLVIDA", "CONCLUIDO", "CONCLUIDA", "CLOSED", "RESOLVED"
    }:
        return "Fechado"

    return "Outro status" if status else "Status não informado"


def term_status(value):
    status = normalized(value)

    if "TERMO DIGITAL ASSINADO" in status:
        return "Digital assinado"

    if "TERMO FISICO ASSINADO" in status:
        return "Físico assinado"

    return "Status não informado"


def ids(value):
    return {
        prefix + number
        for prefix, number in TICKET_ID.findall(normalized(value))
    }


def date_value(value):
    if isinstance(value, (date, datetime)):
        return value.strftime("%Y-%m-%d")

    for pattern in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(cell(value), pattern).date().isoformat()
        except ValueError:
            continue

    return ""


def read_dashboard(source, filename):
    filterwarnings(
        "ignore",
        message="Data Validation extension is not supported.*",
        module="openpyxl"
    )

    workbook = load_workbook(
        source,
        read_only=True,
        data_only=True,
        keep_links=False
    )

    equipment = []
    machine_states = {}
    tabs = []

    try:
        for sheet in workbook:
            if (
                sheet.sheet_state != "visible"
                or normalized(sheet.title) in {"CREDENCIAIS", "LISTA"}
            ):
                continue

            rows = sheet.iter_rows(values_only=True)
            header = tuple(map(normalized, next(rows, ())))

            if not {
                "NOME", "SERIAL NUMBER", "CHAMADOS", "STATUS CHAMADO"
            } <= set(header):
                continue

            delivery_column = next(
                (
                    header.index(label)
                    for label in (
                        "STATUS DETALHADO",
                        "EQUIPTO. ENTREGUE",
                        "STATUS DE ENTREGA"
                    )
                    if label in header
                ),
                None
            )

            if delivery_column is None:
                # O modelo atual tem o cabeçalho de status vazio em uma das abas.
                if header[14:17] != ("TELEFONE GESTOR", "", "PREDIO"):
                    continue
                delivery_column = 15

            columns = {
                key: header.index(key)
                for key in set(header)
                if key
            }

            date_column = next(
                (
                    columns[k]
                    for k in ("ADMISSAO", "DATA", "DATA ADMISSAO")
                    if k in columns
                ),
                None
            )

            tabs.append(sheet.title)

            for number, row in enumerate(rows, start=2):

                def get(key):
                    position = columns.get(key)
                    return cell(row[position]) if position is not None else ""

                admission = (
                    date_value(row[date_column])
                    if date_column is not None
                    else ""
                )

                original = cell(row[delivery_column])
                serial = get("SERIAL NUMBER")

                if not (get("NOME") or (admission and (original or serial))):
                    continue

                # Chamados de onboarding: exclusivamente a coluna CHAMADOS.
                machine = ids(get("CHAMADOS"))

                # Chamados logísticos: exclusivamente a coluna indicada.
                logistics = ids(get("CHAMADO PROCESSO LOGISTICO"))
                logistics_source = (
                    "Chamado processo logístico" if logistics else ""
                )

                term = get("STATUS TERMO") or get("STATUS DO TERMO")

                equipment.append({
                    "tab": sheet.title,
                    "row": number,
                    "date": admission,
                    "uf": get("UF"),
                    "model": get("MODELO"),
                    "serial": serial,
                    "detail": original,
                    "status": delivery_status(original),
                    "machineTickets": sorted(machine),
                    "logisticsTickets": sorted(logistics),
                    "logisticsSource": logistics_source,
                    "termStatus": term_status(term),
                    "termDetail": term,
                })

                raw_status = get("STATUS CHAMADO")

                for ticket_id in machine:
                    evidence = machine_states.setdefault(ticket_id, {})

                    # Com vários IDs na mesma célula, o status pode pertencer
                    # a apenas um deles.
                    if len(machine) == 1 and raw_status:
                        evidence[normalized(raw_status)] = raw_status

    finally:
        workbook.close()

    if not tabs:
        raise IncompatibleWorkbook(
            "Nenhuma aba operacional compatível foi encontrada. "
            "Use a estrutura da planilha de onboarding."
        )

    machine_tickets = {}

    for ticket_id, evidence in machine_states.items():
        states = {
            ticket_status(value)
            for value in evidence
        }

        if len(states) > 1 or (
            states == {"Outro status"} and len(evidence) > 1
        ):
            status = "Status divergente"
        else:
            status = next(iter(states), "Status não informado")

        machine_tickets[ticket_id] = {
            "status": status,
            "detail": " · ".join(sorted(evidence.values()))
        }

    return {
        "filename": filename,
        "tabs": tabs,
        "equipment": equipment,
        "machineTickets": machine_tickets
    }


class DashboardHandler(BaseHTTPRequestHandler):
    initial_data = None

    def send_data(
        self,
        body,
        media="application/json; charset=utf-8",
        status=200
    ):
        self.send_response(status)
        self.send_header("Content-Type", media)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(body)

    def send_json(self, value, status=200):
        self.send_data(
            json.dumps(value, ensure_ascii=False).encode("utf-8"),
            status=status
        )

    def do_GET(self):
        if self.path == "/":
            try:
                page = DASHBOARD_PAGE.read_bytes()
            except OSError:
                self.send_data(
                    DASHBOARD_FILE_ERROR.encode("utf-8"),
                    "text/plain; charset=utf-8",
                    503
                )
                return

            self.send_data(page, "text/html; charset=utf-8")

        elif self.path == "/api/inicial":
            self.send_json(self.initial_data)

        else:
            self.send_json({"error": "Página não encontrada."}, 404)

    def do_POST(self):
        if self.path != "/api/importar":
            self.send_json({"error": "Página não encontrada."}, 404)
            return

        filename = Path(
            unquote(self.headers.get("X-Workbook-Name", ""))
        ).name

        size = self.headers.get("Content-Length", "")

        if (
            not filename.lower().endswith(".xlsx")
            or not size.isdecimal()
            or not 0 < int(size) <= MAX_UPLOAD
        ):
            self.send_json(
                {"error": "Selecione um arquivo .xlsx de até 15 MB."},
                400
            )
            return

        try:
            payload = read_dashboard(
                BytesIO(self.rfile.read(int(size))),
                filename
            )

        except IncompatibleWorkbook as error:
            self.send_json({"error": str(error)}, 400)
            return

        except (
            InvalidFileException,
            BadZipFile,
            KeyError,
            OSError,
            ValueError
        ):
            self.send_json(
                {
                    "error": (
                        "Não foi possível ler o arquivo. "
                        "Salve a planilha como .xlsx e tente novamente."
                    )
                },
                400
            )
            return

        except Exception:
            self.send_json(
                {
                    "error": (
                        "O arquivo contém dados ou uma estrutura "
                        "que o painel não conseguiu interpretar."
                    )
                },
                400
            )
            return

        self.send_json(payload)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "planilha",
        nargs="?",
        type=Path,
        help="Excel inicial opcional"
    )
    parser.add_argument("--porta", type=int, default=8501)

    args = parser.parse_args()

    if not DASHBOARD_PAGE.is_file():
        parser.exit(
            1,
            f"{DASHBOARD_FILE_ERROR}\nArquivo esperado: {DASHBOARD_PAGE}\n"
        )

    if args.planilha:
        try:
            DashboardHandler.initial_data = read_dashboard(
                args.planilha,
                args.planilha.name
            )
        except (
            OSError,
            BadZipFile,
            InvalidFileException,
            ValueError
        ) as error:
            parser.exit(1, f"Falha ao abrir a planilha: {error}\n")

    with ThreadingHTTPServer(
        ("127.0.0.1", args.porta),
        DashboardHandler
    ) as server:
        print(
            f"Dashboard disponível em http://127.0.0.1:{server.server_port}",
            flush=True
        )

        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    main()
