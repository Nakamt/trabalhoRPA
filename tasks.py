# tasks.py
from pathlib import Path
from datetime import datetime
from collections import defaultdict
import os
from robocorp.tasks import task

from RPA.Excel.Files import Files
from RPA.Email.ImapSmtp import ImapSmtp


# Constantes e setup

OUTPUT = Path("output")
OUTPUT.mkdir(exist_ok=True)

EXCEL_FILE = "tarefas.xlsx"
SHEET_NAME = None  # deixamos dinâmico: pegaremos a primeira planilha se None

# Envio de e-mail
SMTP_SERVER = os.environ.get("SMTP_SERVER", "smtp.gmail.com")
SMTP_PORT = int(os.environ.get("SMTP_PORT", "587"))  # 587 (STARTTLS)
SMTP_USER = os.environ.get("SMTP_USER", "mtn28022@gmail.com")
SMTP_PASSWORD = os.environ.get("SMTP_PASSWORD", "ftrvjbsjzuimpiqi")


# Modo de envio: "per_user" ou "consolidated"
SEND_MODE = os.environ.get("SEND_MODE", "per_user").strip().lower()
DRY_RUN = os.environ.get("DRY_RUN", "0").strip() == "1"

# Filtros do problema
STATUS_ATIVO = "Ativo"
DIAS_ALVO = {30, 15, 7, 1}

# Campos esperados na planilha 
COL_ID = "ID"
COL_TIPO = "Tipo"
COL_DESC = "Descrição"
COL_RESP = "Responsável"
COL_EMAIL = "EmailResponsável"
COL_VENC = "DataVencimento"
COL_STATUS = "Status"
COL_DIAS = "DiasRestantes"
COL_OBS = "Observação"


# Função principal 

@task
def alerta_tarefas():
    """
    Lê a planilha, filtra linhas 'Ativo' com DiasRestantes em {30, 15, 7, 1},
    monta tabelas e envia e-mails (ou salva HTML em DRY_RUN).
    """
    registros = carregar_planilha(EXCEL_FILE, SHEET_NAME)
    filtrados = filtrar_registros(registros)

    if not filtrados:
        print("[INFO] Nenhum registro para alertar.")
        return

    if SEND_MODE == "consolidated":
        html = render_html_table(filtrados, titulo="Alertas de Tarefas (Consolidado)")
        enviar_consolidado(filtrados, html)
    else:
        enviar_por_responsavel(filtrados)

    print("[OK] Fluxo finalizado.")



# 1) Leitura da planilha (RPA.Excel.Files)

def carregar_planilha(xlsx_path: str, sheet_name: str | None) -> list[dict]:
    """Abre o Excel e retorna lista de dicionários."""
    excel = Files()
    try:
        excel.open_workbook(xlsx_path)

        nome_aba = sheet_name
        if not nome_aba:
            abas = excel.list_worksheets()
            if not abas:
                raise ValueError("Nenhuma planilha encontrada no arquivo Excel.")
            nome_aba = abas[0]  # pega a primeira aba

        print(f"[INFO] Lendo a aba: {nome_aba}")
        rows = excel.read_worksheet_as_table(name=nome_aba, header=True)
    finally:
        excel.close_workbook()

    # Normaliza valores (datas/ints) conforme necessário
    normalizados = []
    for r in rows:
        # Garantir chaves presentes (se faltar, coloca vazio)
        for k in [COL_ID, COL_TIPO, COL_DESC, COL_RESP, COL_EMAIL, COL_VENC, COL_STATUS, COL_DIAS, COL_OBS]:
            r.setdefault(k, "")

        # DiasRestantes como int quando possível
        dias = r.get(COL_DIAS, "")
        try:
            r[COL_DIAS] = int(dias)
        except Exception:
            r[COL_DIAS] = None

        # DataVencimento em string amigável (YYYY-MM-DD)
        dv = r.get(COL_VENC, "")
        r[COL_VENC] = _formatar_data(dv)

        normalizados.append(r)

    print(f"[INFO] Linhas lidas: {len(normalizados)}")
    return normalizados


def _formatar_data(valor) -> str:
    """Converte datas vindas do Excel em 'YYYY-MM-DD' quando possível."""
    if not valor:
        return ""
    # RPA.Excel já pode trazer datetime; caso venha string, tentamos parse simples
    try:
        if hasattr(valor, "strftime"):
            return valor.strftime("%Y-%m-%d")
    except Exception:
        pass
    # fallback: deixa como string original
    return str(valor)



# 2) Filtro de registros (Status == Ativo e DiasRestantes no alvo)

def filtrar_registros(rows: list[dict]) -> list[dict]:
    out = []
    for r in rows:
        if str(r.get(COL_STATUS, "")).strip() != STATUS_ATIVO:
            continue
        dias = r.get(COL_DIAS, None)
        if dias in DIAS_ALVO:
            out.append(r)
    print(f"[INFO] Registros após filtro: {len(out)}")
    # Ordena por DataVencimento asc, depois DiasRestantes asc
    out.sort(key=lambda x: (x.get(COL_VENC, ""), x.get(COL_DIAS, 999999)))
    return out



# 3) Renderização das tabelas (HTML simples para e-mail)

def render_html_table(rows: list[dict], titulo: str) -> str:
    styles = """
      <style>
        body { font-family: Arial, sans-serif; }
        h2 { margin-bottom: 8px; }
        table { border-collapse: collapse; width: 100%; }
        th, td { border: 1px solid #ddd; padding: 6px 8px; font-size: 14px; }
        th { background: #f2f2f2; text-align: left; }
        tr:hover { background: #fafafa; }
        .badge { display:inline-block; padding:2px 6px; border-radius:6px; background:#eee; }
      </style>
    """
    header = f"""
      <h2>{titulo}</h2>
      <p>Gerado em {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
    """
    thead = """
      <thead>
        <tr>
          <th>ID</th>
          <th>Tipo</th>
          <th>Descrição</th>
          <th>Responsável</th>
          <th>Email</th>
          <th>Data de Vencimento</th>
          <th>Status</th>
          <th>Dias Restantes</th>
          <th>Observação</th>
        </tr>
      </thead>
    """
    body_rows = []
    for r in rows:
        body_rows.append(f"""
          <tr>
            <td>{safe(r.get(COL_ID))}</td>
            <td>{safe(r.get(COL_TIPO))}</td>
            <td>{safe(r.get(COL_DESC))}</td>
            <td>{safe(r.get(COL_RESP))}</td>
            <td>{safe(r.get(COL_EMAIL))}</td>
            <td>{safe(r.get(COL_VENC))}</td>
            <td><span class="badge">{safe(r.get(COL_STATUS))}</span></td>
            <td>{safe(r.get(COL_DIAS))}</td>
            <td>{safe(r.get(COL_OBS))}</td>
          </tr>
        """)

    table = f"""
      <table>
        {thead}
        <tbody>
          {''.join(body_rows)}
        </tbody>
      </table>
    """

    return f"<!doctype html><html><head><meta charset='utf-8'>{styles}</head><body>{header}{table}</body></html>"


def safe(v) -> str:
    return "" if v is None else str(v)



# 4) Envio de e-mails

def _email_client() -> ImapSmtp:
    # DEBUG: ver o que chegou (sem expor senha)
    print(f"[DEBUG] SMTP_SERVER='{SMTP_SERVER}', SMTP_PORT='{SMTP_PORT}', SMTP_USER='{SMTP_USER}'")

    mail = ImapSmtp(smtp_server=SMTP_SERVER, smtp_port=SMTP_PORT)

    if DRY_RUN:
        print("[DRY_RUN] E-mails não serão enviados (DRY_RUN=1).")
        return mail

    print("[INFO] Autorizando SMTP...")
    mail.authorize(account=SMTP_USER, password=SMTP_PASSWORD)  # <- igual ao snippet
    return mail


def enviar_por_responsavel(rows: list[dict]):
    """Agrupa por e-mail do responsável e envia uma mensagem para cada grupo."""
    grupos: dict[str, list[dict]] = defaultdict(list)
    for r in rows:
        email = (r.get(COL_EMAIL) or "").strip()
        if email:
            grupos[email].append(r)

    mail = _email_client()

    for email, itens in grupos.items():
        titulo = f"Alertas de Tarefas - {safe(itens[0].get(COL_RESP))}"
        html = render_html_table(itens, titulo=titulo)
        arq = salvar_html(html, f"alertas_{_slug(email)}.html")

        print(f"[INFO] Preparando e-mail para {email} com {len(itens)} item(ns).")
        if DRY_RUN:
            continue

        mail.send_message(
            sender=SMTP_USER,
            recipients=email,
            subject=titulo,
            body=html,
            html=True,
        )
        print(f"[OK] E-mail enviado para {email}. (Anexo/HTML salvo: {arq})")


def enviar_consolidado(rows: list[dict], html: str):
    """Envia um único e-mail consolidado. Ajuste o destinatário abaixo."""
    # Pode ser uma lista de destinatários separados por vírgula
    destinatarios = os.environ.get("CONSOLIDATED_TO", SMTP_USER or "").strip()
    if not destinatarios:
        print("[WARN] CONSOLIDATED_TO vazio. Defina um e-mail destino ou SMTP_USER.")
        destinatarios = SMTP_USER

    arq = salvar_html(html, "alertas_consolidado.html")
    print(f"[INFO] Consolidado: {len(rows)} registro(s). Destinatários: {destinatarios}")

    mail = _email_client()
    if DRY_RUN:
        return

    mail.send_message(
        sender=SMTP_USER,
        recipients=destinatarios,
        subject="Alertas de Tarefas (Consolidado)",
        body=html,
        html=True,
    )
    print(f"[OK] E-mail consolidado enviado. (HTML salvo: {arq})")



# 5) Utilidades

def salvar_html(html: str, nome: str) -> Path:
    p = OUTPUT / nome
    p.write_text(html, encoding="utf-8")
    return p


def _slug(txt: str) -> str:
    return "".join(ch.lower() if ch.isalnum() else "_" for ch in txt).strip("_")
