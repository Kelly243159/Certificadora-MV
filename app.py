from fasthtml.common import *  # FastHTML + Starlette + HTMX helpers
import pandas as pd
from datetime import datetime
from unicodedata import normalize
import re, io, os, smtplib, hashlib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
from starlette.responses import StreamingResponse

# -------------------------------------------------
# Configurações de E-mail (Modificável via variáveis de ambiente)
# -------------------------------------------------
SMTP_SERVER = os.getenv("SMTP_SERVER", "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "587"))
EMAIL_USER = os.getenv("EMAIL_USER", "certificadosmvcontabilidade@gmail.com")
EMAIL_PASSWORD = os.getenv("EMAIL_PASSWORD", "zrfs pbqm urcr viyx")
USE_TLS = os.getenv("USE_TLS", "True").lower() == "true"


# -------------------------------------------------
# Helpers
# -------------------------------------------------
def _only_digits(s: str) -> str:
    return re.sub(r"\D+", "", str(s) if s is not None else "")


def _norm(s: str) -> str:
    s = "" if s is None else str(s)
    s = normalize("NFKD", s).encode("ASCII", "ignore").decode("ASCII")
    return re.sub(r"[^a-z0-9 ]+", "", s.strip().lower())


def _pick_col(df, candidates):
    m = {_norm(c): c for c in df.columns}
    for c in candidates:
        k = _norm(c)
        if k in m:
            return m[k]
    return None


def _status(venc_dt, today=None):
    if today is None:
        today = datetime.today()
    if pd.isna(venc_dt):
        return "Sem data"
    d = (venc_dt - today).days
    if d < 0:
        return "Vencido"
    if d <= 30:
        return "A vencer"
    return "No prazo"


def gerar_relatorio(df_sieg, df_cert):
    cnpj_sieg = _pick_col(df_sieg, ["cpf_cnpj", "cnpj", "cpf cnpj", "cpf/cnpj"])
    cnpj_cert = _pick_col(df_cert, ["cpf_cnpj", "cnpj", "cpf cnpj", "cpf/cnpj"])
    if not cnpj_sieg or not cnpj_cert:
        raise ValueError("Não encontrei a coluna CPF_CNPJ/CNPJ em uma das planilhas.")

    col_resp = _pick_col(df_sieg, ["responsavel", "responsável"])
    col_emp = _pick_col(df_sieg, ["empresa", "razao social", "razão social", "cliente", "nome do cliente"])
    col_email = _pick_col(df_sieg, ["email", "e-mail", "email1", "e-mail1"])
    col_venc = _pick_col(df_cert, ["vencimento", "validade", "data de vencimento", "data vencimento"])

    df_sieg["_CPF_CNPJ_"] = df_sieg[cnpj_sieg].map(_only_digits)
    df_cert["_CPF_CNPJ_"] = df_cert[cnpj_cert].map(_only_digits)

    keep = ["_CPF_CNPJ_"] + ([col_venc] if col_venc else [])
    df_cert_small = df_cert[keep].copy()

    merged = pd.merge(df_sieg, df_cert_small, on="_CPF_CNPJ_", how="left")

    out = pd.DataFrame()
    out["Responsavel"] = merged[col_resp] if col_resp else ""
    out["Empresa"] = merged[col_emp] if col_emp else ""
    out["Email"] = merged[col_email] if col_email else ""
    out["CPF_CNPJ"] = merged["_CPF_CNPJ_"]

    if col_venc:
        venc = pd.to_datetime(merged[col_venc], errors="coerce", dayfirst=True)
        out["Vencimento"] = venc.dt.strftime("%d/%m/%Y").fillna("")
        out["Status"] = [_status(d) for d in venc]
    else:
        out["Vencimento"] = ""
        out["Status"] = "Sem data"

    return out


def make_excel_bytes(df: pd.DataFrame, sheet_name="Relatorio") -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
        ws = writer.sheets[sheet_name]

        # Estilo do cabeçalho
        header_fill = PatternFill(start_color="222222", end_color="222222", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        # Cores para os status
        red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        yellow_fill = PatternFill(start_color="FFFFCC", end_color="FFFFCC", fill_type="solid")
        green_fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
        gray_fill = PatternFill(start_color="F0F0F0", end_color="F0F0F0", fill_type="solid")

        # Cabeçalho e largura
        for col in range(1, len(df.columns) + 1):
            cell = ws.cell(row=1, column=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            ws.column_dimensions[get_column_letter(col)].width = max(12, len(str(df.columns[col - 1])) + 4)

        # Linhas coloridas conforme status
        status_col_idx = df.columns.get_loc("Status") + 1

        for row in range(2, len(df) + 2):
            status_cell = ws.cell(row=row, column=status_col_idx)
            status_value = status_cell.value

            fill_color = gray_fill
            if status_value == "Vencido":
                fill_color = red_fill
            elif status_value == "A vencer":
                fill_color = yellow_fill
            elif status_value == "No prazo":
                fill_color = green_fill

            for col in range(1, len(df.columns) + 1):
                ws.cell(row=row, column=col).fill = fill_color
                ws.cell(row=row, column=col).alignment = Alignment(horizontal="left", vertical="center")

    buf.seek(0)
    return buf.getvalue()


# -------------------------------------------------
# E-mail via SMTP
# -------------------------------------------------
def enviar_email_smtp(destinatario: str, assunto: str, body_html: str):
    """
    Envia e-mail via SMTP - funciona em qualquer ambiente (Windows/Linux/Web)
    """
    try:
        if not all([SMTP_SERVER, EMAIL_USER, EMAIL_PASSWORD]):
            return False, "Configuração de e-mail incompleta. Configure SMTP_SERVER, EMAIL_USER e EMAIL_PASSWORD."

        msg = MIMEMultipart()
        msg['From'] = EMAIL_USER
        msg['To'] = destinatario
        msg['Subject'] = assunto
        msg.attach(MIMEText(body_html, 'html'))

        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
            if USE_TLS:
                server.starttls()
            server.login(EMAIL_USER, EMAIL_PASSWORD)
            server.send_message(msg)

        return True, "E-mail enviado com sucesso"
    except Exception as e:
        return False, f"Falha ao enviar e-mail: {str(e)}"


def corpo_email_vencido(empresa: str, vencimento: str) -> str:
    return f"""
    <div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#111">
      <p>Prezado(a) Cliente,</p>
      <p>Identificamos que o certificado digital da empresa <strong>{empresa}</strong> 
      encontra-se <strong style='color:#b91c1c'>VENCIDO</strong> desde <strong>{vencimento}</strong>.</p>
      <p style="margin-top:18px"><strong>⚠️ É urgente regularizar</strong> para evitar:
      <ul>
        <li>Bloqueio de acesso a sistemas governamentais (Receita, SEFAZ, Prefeituras)</li>
        <li>Impossibilidade de emissão de NF-e/NFS-e</li>
        <li>Interrupção de procurações e transmissões</li>
        <li>Multas e outras penalidades</li>
      </ul>
      </p>
      <div style="margin:18px 0;padding:14px 16px;border:1px solid #e5e7eb;border-radius:10px;background:#f8fafc">
        <p style="margin:0 0 6px 0"><strong>💠 MV CONTABILIDADE | CERTIFICADORA DIGITAL</strong></p>
        <ul style="margin:8px 0 0 18px">
          <li>Emissão/renovação de certificados <strong>A1</strong> e <strong>A3</strong></li>
          <li>Atendimento rápido e acompanhamento completo</li>
          <li>Suporte técnico para instalação e uso</li>
          <li>Condições especiais para clientes MV</li>
        </ul>
      </div>
      <p>Ficamos à disposição para proceder com a renovação imediatamente.</p>
      <p>
        📞 <strong>Contato MV:</strong> (41) 99673-1918<br>
        ✉️ <strong>Entre em contato com o seu contador responsável
      </p>
      <p>Atenciosamente,<br>
      <strong>Equipe MV Contabilidade</strong></p>
    </div>
    """


def corpo_email_a_vencer(empresa: str, vencimento: str) -> str:
    return f"""
    <div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#111">
      <p>Prezado(a) Cliente,</p>
      <p>Identificamos que o certificado digital da empresa <strong>{empresa}</strong> 
      <strong style='color:#f59e0b'>VENCE EM BREVE</strong> no dia <strong>{vencimento}</strong>.</p>
      <p style="margin-top:18px"><strong>📅 É importante renovar antecipadamente</strong> para evitar:
      <ul>
        <li>Bloqueio de acesso a sistemas governamentais</li>
        <li>Impossibilidade de emissão de documentos fiscais</li>
        <li>Interrupção das atividades da empresa</li>
      </ul>
      </p>
      <div style="margin:18px 0;padding:14px 16px;border:1px solid #e5e7eb;border-radius:10px;background:#f8fafc">
        <p style="margin:0 0 6px 0"><strong>💠 MV CONTABILIDADE | CERTIFICADORA DIGITAL</strong></p>
        <ul style="margin:8px 0 0 18px">
          <li>Emissão/renovação de certificados <strong>A1</strong> e <strong>A3</strong></li>
          <li>Atendimento rápido e acompanhamento completo</li>
          <li>Suporte técnico para instalação e uso</li>
          <li>Condições especiais para clientes MV</li>
        </ul>
      </div>
      <p>Entre em contato conosco para renovar seu certificado.</p>
      <p>
        📞 <strong>Contato MV:</strong> (41) 99673-1918<br>
        ✉️ <strong>Entre em contato com o seu contador responsável
      </p>
      <p>Atenciosamente,<br>
      <strong>Equipe MV Contabilidade</strong></p>
    </div>
    """


# -------------------------------------------------
# FastHTML app
# -------------------------------------------------
app, rt = fast_app()
current_data = {}


def global_css():
    return Style(
        """
        :root {
            --bg-start: #0b1e3a;
            --bg-end: #0b1e3a;

            --panel-bg: rgba(11, 30, 58, 0.9);
            --border-color: rgba(0, 0, 0, 0.6);

            --text-color: #f9fafb;
            --text-secondary: #e5e7eb;
            --muted-color: #94a3b8;

            --primary-color: #6366f1;
            --danger-color: #ef4444;
            --warn-color: #f59e0b;
            --ok-color: #10b981;

            --shadow-glass: 0 24px 48px rgba(0, 0, 0, 0.8);

            --page-light-bg: #eef6ff;
            --page-light-border: #d0e0ff;
            --page-card-bg: #ffffff;
            --page-card-border: #dce3ee;
            --page-card-shadow: 0 20px 40px rgba(15, 23, 42, 0.08);
            --page-title-color: #0f172a;
            --page-subtitle-color: #475569;
        }

        *{box-sizing:border-box}
        body{
            margin:0;
            background:var(--bg-start);
            color:var(--text-color);
            font-family:'Inter', 'Segoe UI', system-ui, -apple-system, sans-serif;
            min-height: 100vh;
        }

        .container{max-width:1200px;margin:0 auto;padding:32px 24px}

        /* ---------- TELA 1 ---------- */
        .glass{
            background: var(--panel-bg);
            border: 1px solid var(--border-color);
            border-radius: 20px;
            padding: 30px;
            margin-bottom: 30px;
            box-shadow: var(--shadow-glass);
            transition: all 0.3s ease;
        }
        .glass:hover { border-color: rgba(0,0,0,0.8); }

        h1, h2, h3, h4, h5, h6 {
            color: #ffffff !important;
            font-weight: 700;
        }

        .hero-title {
            font-size: 2rem;
            font-weight: 800;
            text-align: center;
            line-height: 1.1;
            color: #ffffff !important;
            text-shadow: 0 2px 4px rgba(0,0,0,0.8);
        }
        .hero-subtitle {
            text-align: center;
            color: var(--text-secondary) !important;
            font-size: 0.95rem;
            margin-bottom: 24px;
            font-weight: 500;
            text-shadow: 0 2px 4px rgba(0,0,0,0.8);
        }

        p, span, div, label, .lbl {
            color: var(--text-color) !important;
            font-weight: 500;
        }
        .lbl{
            font-weight:600;
            margin-bottom:8px;
            display:block;
        }

        /* ====== LOGO 3D "MV" ====== */
        .icon-3d-wrap{
            display:flex;
            justify-content:center;
            margin-bottom:16px;
        }
        .icon-3d{
            width:80px;
            height:80px;
            border-radius:20px;
            background: radial-gradient(circle at 30% 30%, #7e7bff 0%, #4a3db8 40%, #1d1b5e 70%);
            box-shadow:
                0 20px 40px rgba(0,0,0,0.8),
                inset 0 4px 8px rgba(255,255,255,0.2),
                inset 0 -6px 12px rgba(0,0,0,0.6);
            border:1px solid rgba(255,255,255,0.15);
            display:flex;
            align-items:center;
            justify-content:center;
            font-family:'Inter','Segoe UI',system-ui,-apple-system,sans-serif;
            font-weight:800;
            font-size:28px;
            line-height:1;
            color:#fff;
            text-shadow:0 3px 6px rgba(0,0,0,0.8);
            letter-spacing:-0.04em;
            position:relative;
            animation: float 3s ease-in-out infinite;
        }
        .icon-3d::after{
            content:"";
            position:absolute;
            inset:0;
            border-radius:20px;
            background: radial-gradient(circle at 20% 20%, rgba(255,255,255,0.35) 0%, rgba(255,255,255,0) 60%);
            mix-blend-mode:screen;
            pointer-events:none;
        }
        @keyframes float {
            0%, 100% { transform: translateY(0px); }
            50% { transform: translateY(-8px); }
        }

        .filebox{
            width:100%;
            padding:16px 20px;
            border: 2px dashed var(--primary-color);
            border-radius: 12px;
            background: rgba(255, 255, 255, 0.06);
            color: var(--text-color) !important;
            cursor: pointer;
            transition: border-color 0.2s, background 0.2s;
        }
        .filebox:hover{
            border-color: #7f83f7;
            background: rgba(255,255,255,0.12);
        }
        .filebox::file-selector-button { display: none; }
        .filebox:before {
            content: "📤 Escolher Arquivo";
            display: inline-block;
            background: var(--primary-color);
            color: #fff !important;
            padding: 8px 16px;
            border-radius: 8px;
            cursor: pointer;
            margin-right: 15px;
            font-weight: 600;
            transition: background 0.2s;
        }
        .filebox:hover:before { filter: brightness(1.1); }

        .btn,
        .btn-modern{
            background: linear-gradient(90deg, var(--primary-color), #4f46e5);
            color: #ffffff !important;
            border: 0;
            border-radius: 10px;
            padding: 14px 22px;
            font-weight: 700;
            cursor: pointer;
            transition: all 0.2s ease;
            box-shadow: 0 8px 24px rgba(0, 0, 0, 0.5);
        }
        .btn-modern:hover{
            transform: translateY(-2px);
            box-shadow: 0 14px 28px rgba(0,0,0,0.7);
        }
        .btn-modern[data-tone="danger"]{
            background:linear-gradient(135deg,#ef4444,#dc2626);
            box-shadow:0 8px 24px rgba(0,0,0,0.4);
        }
        .btn-modern[data-tone="warn"]{
            background:linear-gradient(135deg,#f59e0b,#d97706);
            box-shadow:0 8px 24px rgba(0,0,0,0.4);
        }
        .btn-modern[data-tone="ok"]{
            background:linear-gradient(135deg,#10b981,#059669);
            box-shadow:0 8px 24px rgba(0,0,0,0.4);
        }

        /* ---------- DASHBOARD (TELA 2) ---------- */

        .dash-wrapper{
            background: var(--page-light-bg);
            border: 1px solid var(--page-light-border);
            border-radius:24px;
            padding:32px;
            box-shadow: 0 30px 80px rgba(15,23,42,0.2);
        }

        /* header blocado tipo card */
        .dash-header-card{
            background:var(--page-card-bg);
            border:1px solid var(--page-card-border);
            border-radius:20px;
            box-shadow:0 24px 48px rgba(15,23,42,.12);
            padding:20px 24px;
            margin-bottom:24px;
            display:flex;
            flex-wrap:wrap;
            align-items:flex-start;
            gap:16px;
            position:relative;
            overflow:hidden;
        }
        .dash-header-card::after{
            content:"";
            position:absolute;
            right:-30px;
            bottom:-30px;
            width:120px;
            height:120px;
            border-radius:50%;
            filter:blur(40px);
            opacity:.35;
            background:radial-gradient(circle at 30% 30%, rgba(99,102,241,.4) 0%, rgba(0,0,0,0) 70%);
            pointer-events:none;
        }

        .dash-head-icon{
            width:48px;
            height:48px;
            min-width:48px;
            border-radius:14px;
            background: radial-gradient(circle at 30% 30%, #7e7bff 0%, #4a3db8 40%, #1d1b5e 70%);
            box-shadow:
                0 16px 32px rgba(0,0,0,0.6),
                inset 0 4px 8px rgba(255,255,255,0.2),
                inset 0 -6px 12px rgba(0,0,0,0.6);
            border:1px solid rgba(255,255,255,0.18);
            display:flex;
            align-items:center;
            justify-content:center;
            font-family:'Inter','Segoe UI',system-ui,-apple-system,sans-serif;
            font-weight:700;
            font-size:16px;
            line-height:1;
            color:#fff;
            text-shadow:0 3px 6px rgba(0,0,0,0.8);
            letter-spacing:-0.04em;
        }

        .dash-head-text{
            display:flex;
            flex-direction:column;
        }
        .dash-head-title{
            color:#0f172a!important;
            font-size:1rem;
            font-weight:700;
            line-height:1.3;
            display:flex;
            flex-wrap:wrap;
            align-items:baseline;
            gap:8px;
        }
        .dash-head-badge{
            font-size:0.7rem;
            line-height:1.2;
            font-weight:600;
            padding:4px 8px;
            border-radius:999px;
            background:linear-gradient(135deg,#6366f1,#4f46e5);
            color:#fff!important;
            text-shadow:0 1px 2px rgba(0,0,0,.4);
        }
        .dash-head-sub{
            font-size:0.8rem;
            font-weight:500;
            color:#475569!important;
            line-height:1.4;
            max-width:800px;
        }

        /* ====== VISÃO GERAL: TABELA ====== */

        .overview-table-card{
            background:var(--page-card-bg);
            border:1px solid var(--page-card-border);
            border-radius:20px;
            box-shadow: var(--page-card-shadow);
            overflow:hidden;
            margin-bottom:32px;
        }

        .overview-topbar{
            background:linear-gradient(90deg,#0f172a 0%,#1e293b 60%,#334155 100%);
            color:#fff;
            padding:16px 20px;
            display:flex;
            flex-wrap:wrap;
            align-items:flex-start;
            justify-content:space-between;
            row-gap:8px;
        }

        .overview-left{
            display:flex;
            flex-direction:column;
        }
        .overview-title{
            font-size:0.9rem;
            font-weight:600;
            line-height:1.3;
            color:#fff !important;
            display:flex;
            align-items:center;
            gap:8px;
        }
        .overview-chip{
            font-size:0.7rem;
            font-weight:600;
            line-height:1.2;
            padding:4px 8px;
            border-radius:999px;
            background:linear-gradient(135deg,#6366f1,#4f46e5);
            color:#fff;
            text-shadow:0 1px 2px rgba(0,0,0,.4);
        }
        .overview-desc{
            font-size:0.75rem;
            font-weight:500;
            line-height:1.4;
            color:#cbd5e1 !important;
        }

        .overview-table{
            width:100%;
            border-collapse:collapse;
            font-size:0.9rem;
        }
        .overview-table thead th{
            background:#f8fafc;
            color:#0f172a !important;
            font-weight:600;
            text-align:left;
            padding:12px 16px;
            border-bottom:1px solid #e2e8f0;
            font-size:0.7rem;
            text-transform:uppercase;
            letter-spacing:.05em;
        }
        .overview-table tbody tr{
            background:#fff;
            border-bottom:1px solid #f1f5f9;
            transition:background .15s;
        }
        .overview-table tbody tr:hover{
            background:#f8fafc;
        }
        .overview-table tbody td{
            padding:14px 16px;
            color:#0f172a !important;
            vertical-align:middle;
        }

        .status-badge{
            display:inline-block;
            font-size:0.7rem;
            line-height:1.2;
            font-weight:600;
            padding:4px 8px;
            border-radius:999px;
            color:#fff !important;
            text-shadow:0 1px 2px rgba(0,0,0,.4);
        }
        .status-total{
            background:linear-gradient(135deg,#6366f1,#4f46e5);
        }
        .status-vencido{
            background:linear-gradient(135deg,#ef4444,#dc2626);
        }
        .status-avencer{
            background:linear-gradient(135deg,#f59e0b,#d97706);
        }
        .status-ok{
            background:linear-gradient(135deg,#10b981,#059669);
        }
        .status-semdata{
            background:linear-gradient(135deg,#64748b,#475569);
        }

        .col-num{
            font-size:1.4rem;
            font-weight:700;
            color:#0f172a !important;
            line-height:1.2;
        }

        /* TABELA COMPLETA COLORIDA */
        .full-table{
            width:100%;
            border-collapse:collapse;
            font-size:0.9rem;
        }
        .full-table thead th{
            background:#f8fafc;
            color:#0f172a !important;
            font-weight:600;
            text-align:left;
            padding:12px 16px;
            border-bottom:1px solid #e2e8f0;
            font-size:0.7rem;
            text-transform:uppercase;
            letter-spacing:.05em;
        }
        .full-table tbody tr{
            background:#fff;
            border-bottom:1px solid #f1f5f9;
            transition:background .15s;
        }
        .full-table tbody tr:hover{
            background:#f8fafc;
        }
        .full-table tbody td{
            padding:14px 16px;
            color:#0f172a !important;
            vertical-align:middle;
        }

        /* CORES DAS LINHAS */
        .full-table tbody tr.row-ok {
            background-color: #ccffcc !important;
        }
        .full-table tbody tr.row-vencido {
            background-color: #ffcccc !important;
        }
        .full-table tbody tr.row-avencer {
            background-color: #ffffcc !important;
        }
        .full-table tbody tr.row-semdata {
            background-color: #f0f0f0 !important;
        }

        .full-table tbody tr.row-ok:hover {
            background-color: #b8ffb8 !important;
        }
        .full-table tbody tr.row-vencido:hover {
            background-color: #ffb8b8 !important;
        }
        .full-table tbody tr.row-avencer:hover {
            background-color: #ffffb8 !important;
        }
        .full-table tbody tr.row-semdata:hover {
            background-color: #e0e0e0 !important;
        }

        /* blocos de seção */
        .section-card{
            background:var(--page-card-bg);
            border:1px solid var(--page-card-border);
            border-radius:20px;
            box-shadow: var(--page-card-shadow);
            padding:24px 24px 16px;
            margin-bottom:24px;
        }
        .section-headline{
            display:flex;
            flex-wrap:wrap;
            align-items:baseline;
            justify-content:space-between;
            gap:12px;
            margin-bottom:16px;
        }
        .section-text{
            max-width:70%;
            min-width:200px;
        }
        .section-title{
            color:#0f172a!important;
            font-size:1rem;
            font-weight:700;
            line-height:1.2;
            margin:0;
        }
        .section-desc{
            color:#475569!important;
            font-size:0.9rem;
            font-weight:500;
            margin-top:4px;
            line-height:1.4;
        }
        .section-actions{
            display:flex;
            flex-wrap:wrap;
            gap:12px;
        }

        /* cards empresa */
        .company-grid{
            display:grid;
            gap:16px;
            grid-template-columns:repeat(auto-fit,minmax(280px,1fr));
        }
        .company-card{
            background:#0f172a;
            color:#fff;
            border:1px solid rgba(0,0,0,0.6);
            border-radius:16px;
            box-shadow:0 20px 40px rgba(0,0,0,0.5);
            padding:16px 20px;
        }
        .company-header{
            display:flex;
            justify-content:space-between;
            align-items:flex-start;
            margin-bottom:10px;
        }
        .badge-status{
            padding:6px 10px;
            border-radius:8px;
            font-size:0.7rem;
            line-height:1.2;
            font-weight:600;
            color:#fff!important;
            text-shadow:0 1px 2px rgba(0,0,0,.6);
        }
        .badge-danger{
            background:linear-gradient(135deg,#ef4444,#dc2626);
        }
        .badge-warn{
            background:linear-gradient(135deg,#f59e0b,#d97706);
        }
        .company-title{
            color:#fff!important;
            font-size:1rem;
            font-weight:600;
            line-height:1.3;
            text-shadow:0 1px 2px rgba(0,0,0,.8);
        }
        .company-info{
            color:#e2e8f0!important;
            font-size:0.85rem;
            line-height:1.4;
            margin-bottom:4px;
        }
        .company-email{
            color:#94a3b8!important;
            font-size:0.8rem;
            line-height:1.4;
            margin-top:8px;
        }

        .inline-feedback{
            margin-top:12px;
            font-size:0.8rem;
            font-weight:600;
        }
        .inline-feedback.ok{
            color:#10b981!important;
        }
        .inline-feedback.err{
            color:#ef4444!important;
        }

        /* tabela log envio */
        table{
            width:100%;
        }
        th,td{
            padding:14px 12px;
            font-size:14px;
            border-color:rgba(0,0,0,.05);
            color:#0f172a !important;
        }
        th{
            text-align:left;
            background:#f8fafc;
            color:#0f172a !important;
            font-weight:600;
        }
        tr:nth-child(even) {background:#fdfefe;}

        .mt-2{margin-top:15px}
        .mt-3{margin-top:20px}
        .mt-4{margin-top:25px}
        .text-center{text-align:center}
        .loading{opacity:0.6;pointer-events:none}
        """
    )


def page():
    # tela 1 (upload inicial)
    return (
        global_css(),
        Main(
            Section(
                Article(
                    Div(
                        Div(
                            Div(
                                Div("MV", cls="icon-3d"),
                                cls="icon-3d-wrap"
                            ),
                            H1(
                                "CERTIFICADORA MV CONTABILIDADE",
                                cls="hero-title",
                                style="margin:6px 0 4px"
                            ),
                            P(
                                "Sistema inteligente para gerenciamento e notificação de certificados digitais",
                                cls="hero-subtitle"
                            ),
                            style="text-align:center"
                        ),
                        Form(
                            Div(
                                Label("📋 Planilha SIEG (Clientes e Responsáveis)", cls="lbl"),
                                Input(type="file", name="file_sieg", accept=".xlsx,.xls", required=True, cls="filebox")
                            ),
                            Div(
                                Label(
                                    "📑 Planilha de Certificados (Datas de Vencimento)",
                                    cls="lbl",
                                    style="margin-top:18px"
                                ),
                                Input(type="file", name="file_cert", accept=".xlsx,.xls", required=True, cls="filebox")
                            ),
                            Div(Button(
                                "🚀 Processar Planilhas",
                                type="submit",
                                cls="btn-modern",
                                style="margin-top:24px;width:100%;font-size:16px"
                            )),
                            method="post", action="/processar-upload", enctype="multipart/form-data"
                        ),
                        cls="glass"
                    ),
                    Div(id="resultados"),
                ),
                cls="container"
            ),
        )
    )


@app.get("/")
def index():
    return Titled("CERTIFICADORA MV CONTABILIDADE - Dashboard", page())


@app.post("/processar-upload")
async def processar_upload(request):
    try:
        form = await request.form()
        file_sieg = form.get("file_sieg")
        file_cert = form.get("file_cert")
        if not file_sieg or not file_cert:
            return Div(Div(P("❌ Por favor, selecione ambas as planilhas."), cls="glass"), cls="container")

        df_sieg = pd.read_excel(io.BytesIO(await file_sieg.read()), dtype=str)
        df_cert = pd.read_excel(io.BytesIO(await file_cert.read()), dtype=str)

        df = gerar_relatorio(df_sieg, df_cert)

        data_id = hashlib.md5(str(datetime.now()).encode()).hexdigest()[:8]
        current_data[data_id] = df

        xbytes = make_excel_bytes(df)
        current_data[f"{data_id}_excel"] = xbytes

        total = len(df)
        vencidos = (df['Status'] == 'Vencido').sum()
        avencer = (df['Status'] == 'A vencer').sum()
        noprazo = (df['Status'] == 'No prazo').sum()
        semdata = (df['Status'] == 'Sem data').sum()

        # Tabela completa com cores
        linhas_tabela = []
        for idx, row in df.iterrows():
            status = row['Status']
            status_class = ""
            if status == "Vencido":
                status_class = "row-vencido"
            elif status == "A vencer":
                status_class = "row-avencer"
            elif status == "No prazo":
                status_class = "row-ok"
            elif status == "Sem data":
                status_class = "row-semdata"

            linhas_tabela.append(
                Tr(
                    Td(row['Responsavel']),
                    Td(row['Empresa']),
                    Td(row['Email']),
                    Td(row['CPF_CNPJ']),
                    Td(row['Vencimento']),
                    Td(Span(row['Status'], cls=f"status-badge status-{status.replace(' ', '').lower()}")),
                    cls=status_class
                )
            )

        # cards individuais de status (empresa por empresa)
        cards_vencidos = []
        if vencidos > 0:
            for idx, row in df[df['Status'] == 'Vencido'].iterrows():
                email = (row.get('Email') or '').strip()
                empresa = row.get('Empresa', '') or 'Não informado'
                vencimento = row.get('Vencimento', '') or 'Não informado'
                cnpj_txt = row.get('CPF_CNPJ', '')
                card_id = f"vencido_{data_id}_{idx}"

                cards_vencidos.append(
                    Div(
                        Div(
                            Div(
                                Div("🚨 VENCIDO", cls="badge-status badge-danger"),
                                cls="company-header-left"
                            ),
                            Button(
                                "📤 Enviar E-mail",
                                cls="btn-modern",
                                **{"data-tone": "danger"},
                                style="padding:8px 14px;font-size:13px;box-shadow:none;line-height:1.2",
                                hx_post=f"/envia-email-individual/{data_id}/vencido/{idx}",
                                hx_target=f"#res_{card_id}",
                                hx_swap="innerHTML",
                                id=f"btn_{card_id}"
                            ) if email and '@' in email else
                            Span("E-mail inválido", style="color:#ef4444;font-size:13px;font-weight:600"),
                            cls="company-header"
                        ),
                        Div(Strong(empresa), cls="company-title"),
                        Div(f"Vencimento: {vencimento}", cls="company-info"),
                        Div(f"CNPJ: {cnpj_txt}", cls="company-info"),
                        Div(f"📧 {email}", cls="company-email") if email and '@' in email else "",
                        Div(id=f"res_{card_id}", cls="inline-feedback"),
                        cls="company-card"
                    )
                )

        cards_a_vencer = []
        if avencer > 0:
            for idx, row in df[df['Status'] == 'A vencer'].iterrows():
                email = (row.get('Email') or '').strip()
                empresa = row.get('Empresa', '') or 'Não informado'
                vencimento = row.get('Vencimento', '') or 'Não informado'
                cnpj_txt = row.get('CPF_CNPJ', '')
                card_id = f"avencer_{data_id}_{idx}"

                cards_a_vencer.append(
                    Div(
                        Div(
                            Div(
                                Div("⚠️ A VENCER", cls="badge-status badge-warn"),
                                cls="company-header-left"
                            ),
                            Button(
                                "📤 Enviar E-mail",
                                cls="btn-modern",
                                **{"data-tone": "warn"},
                                style="padding:8px 14px;font-size:13px;box-shadow:none;line-height:1.2",
                                hx_post=f"/envia-email-individual/{data_id}/avencer/{idx}",
                                hx_target=f"#res_{card_id}",
                                hx_swap="innerHTML",
                                id=f"btn_{card_id}"
                            ) if email and '@' in email else
                            Span("E-mail inválido", style="color:#d97706;font-size:13px;font-weight:600"),
                            cls="company-header"
                        ),
                        Div(Strong(empresa), cls="company-title"),
                        Div(f"Vencimento: {vencimento}", cls="company-info"),
                        Div(f"CNPJ: {cnpj_txt}", cls="company-info"),
                        Div(f"📧 {email}", cls="company-email") if email and '@' in email else "",
                        Div(id=f"res_{card_id}", cls="inline-feedback"),
                        cls="company-card"
                    )
                )

        # DASHBOARD
        return Div(
            Div(
                # HEADER MODERNO
                Div(
                    Div(
                        Div("MV", cls="dash-head-icon"),
                        Div(
                            Div(
                                "Painel de Certificados Digitais",
                                Span("CERTIFICADORA MV CONTABILIDADE", cls="dash-head-badge"),
                                cls="dash-head-title"
                            ),
                            Div(
                                "Status geral dos certificados: vencidos, a vencer e controle operacional.",
                                cls="dash-head-sub"
                            ),
                            cls="dash-head-text"
                        ),
                        cls="dash-header-card"
                    ),

                    # VISÃO GERAL (TABELA MODERNA)
                    Div(
                        Div(
                            Div(
                                Div(
                                    Div(
                                        "📊 Visão Geral dos Certificados",
                                        Span("Resumo consolidado", cls="overview-chip"),
                                        cls="overview-title"
                                    ),
                                    Div(
                                        "Use os indicadores abaixo para priorizar contato com o cliente.",
                                        cls="overview-desc"
                                    ),
                                    cls="overview-left"
                                ),
                                cls="overview-topbar"
                            ),
                            Table(
                                Thead(
                                    Tr(
                                        Th("Indicador"),
                                        Th("Status"),
                                        Th("Qtde")
                                    )
                                ),
                                Tbody(
                                    Tr(
                                        Td("Total Lidos"),
                                        Td(Span("GERAL", cls="status-badge status-total")),
                                        Td(Div(str(total), cls="col-num"))
                                    ),
                                    Tr(
                                        Td("Vencidos"),
                                        Td(Span("URGENTE", cls="status-badge status-vencido")),
                                        Td(Div(str(vencidos), cls="col-num"))
                                    ),
                                    Tr(
                                        Td("A vencer (30 dias)"),
                                        Td(Span("ATENÇÃO", cls="status-badge status-avencer")),
                                        Td(Div(str(avencer), cls="col-num"))
                                    ),
                                    Tr(
                                        Td("No prazo"),
                                        Td(Span("OK", cls="status-badge status-ok")),
                                        Td(Div(str(noprazo), cls="col-num"))
                                    ),
                                    Tr(
                                        Td("Sem data"),
                                        Td(Span("REVER", cls="status-badge status-semdata")),
                                        Td(Div(str(semdata), cls="col-num"))
                                    ),
                                ),
                                cls="overview-table"
                            ),
                            cls="overview-table-card"
                        ),
                    ),

                    # TABELA COMPLETA COLORIDA
                    Div(
                        Div(
                            Div(
                                H2("📋 Relatório Completo", cls="section-title"),
                                Div(
                                    "Lista completa de todos os certificados com status colorido para fácil visualização",
                                    cls="section-desc"
                                ),
                                cls="section-text"
                            ),
                            Div(
                                A(
                                    "⬇️ Exportar Excel Completo",
                                    href=f"/baixar-excel/{data_id}",
                                    cls="btn-modern",
                                    **{"data-tone": "ok"},
                                    style="font-size:0.8rem;padding:10px 14px;line-height:1.2;text-decoration:none;display:inline-block"
                                ),
                                cls="section-actions"
                            ),
                            cls="section-headline"
                        ),
                        Div(
                            Table(
                                Thead(
                                    Tr(
                                        Th("Responsável"),
                                        Th("Empresa"),
                                        Th("E-mail"),
                                        Th("CPF/CNPJ"),
                                        Th("Vencimento"),
                                        Th("Status")
                                    )
                                ),
                                Tbody(*linhas_tabela),
                                cls="full-table"
                            ),
                            style="max-height:600px;overflow:auto;border-radius:12px"
                        ),
                        cls="section-card"
                    ),

                    # SEÇÃO: VENCIDOS
                    Div(
                        Div(
                            Div(
                                H2("🚨 Certificados Vencidos", cls="section-title"),
                                Div(
                                    "Envie os avisos urgentes diretamente para as empresas com certificados expirados.",
                                    cls="section-desc"
                                ),
                                cls="section-text"
                            ),
                            Div(
                                Button(
                                    "📤 Enviar Todos os Avisos de Vencido",
                                    cls="btn-modern",
                                    **{"data-tone": "danger"},
                                    hx_post=f"/envia-emails/{data_id}/vencido",
                                    hx_target="#resultado_envio_vencido",
                                    hx_indicator="#loading_vencido",
                                    style="font-size:0.8rem;padding:10px 14px;line-height:1.2"
                                ),
                                cls="section-actions"
                            ),
                            cls="section-headline"
                        ),
                        Div(
                            *cards_vencidos if cards_vencidos else
                            [Div(
                                "🎉 Nenhum certificado vencido encontrado. Ótimo trabalho!",
                                style="padding:20px;color:#059669;font-weight:600;text-align:center;background:#ecfdf5;border:1px solid #d1fae5;border-radius:12px;font-size:0.9rem"
                            )],
                            cls="company-grid"
                        ),
                        Div(id="resultado_envio_vencido", cls="mt-3"),
                        cls="section-card"
                    ),

                    # SEÇÃO: A VENCER
                    Div(
                        Div(
                            Div(
                                H2("⚠️ Certificados a Vencer (30 dias)", cls="section-title"),
                                Div(
                                    "Avisos preventivos para que o cliente renove antes de travar sistema fiscal e nota.",
                                    cls="section-desc"
                                ),
                                cls="section-text"
                            ),
                            Div(
                                Button(
                                    "📤 Enviar Todos os Avisos de A Vencer",
                                    cls="btn-modern",
                                    **{"data-tone": "warn"},
                                    hx_post=f"/envia-emails/{data_id}/avencer",
                                    hx_target="#resultado_envio_avencer",
                                    hx_indicator="#loading_avencer",
                                    style="font-size:0.8rem;padding:10px 14px;line-height:1.2"
                                ),
                                cls="section-actions"
                            ),
                            cls="section-headline"
                        ),
                        Div(
                            *cards_a_vencer if cards_a_vencer else
                            [Div(
                                "✨ Nenhum certificado a vencer nos próximos 30 dias.",
                                style="padding:20px;color:#475569;font-weight:500;text-align:center;background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;font-size:0.9rem"
                            )],
                            cls="company-grid"
                        ),
                        Div(id="resultado_envio_avencer", cls="mt-3"),
                        cls="section-card"
                    ),

                    cls="dash-wrapper"
                ),
            ),
            cls="container",
            style="background:transparent;padding:30px"
        )

    except Exception as e:
        import traceback
        print("Erro detalhado:\n", traceback.format_exc())
        return Div(
            Div(
                Div(
                    Div("CERTIFICADORA MV CONTABILIDADE", cls="dash-head-title"),
                    Div("Ocorreu um erro ao processar as planilhas.", cls="dash-head-sub"),
                    cls="dash-header-card"
                ),
                Div(
                    Div(
                        H3("❌ Erro ao processar as planilhas", style="margin:0 0 8px;color:#b91c1c"),
                        P(str(e), style="color:#334155;font-size:0.9rem;margin:0 0 8px"),
                        P(
                            "Verifique se as colunas obrigatórias (CPF/CNPJ, Vencimento, Email, Empresa) "
                            "estão presentes e formatadas corretamente.",
                            style="color:#475569;font-size:0.85rem;margin:0"
                        ),
                        cls="section-card"
                    ),
                    cls="dash-wrapper"
                ),
            ),
            cls="container",
            style="background:transparent;padding:30px"
        )


@app.get("/baixar-excel/{data_id}")
def baixar_excel(request, data_id: str):
    if f"{data_id}_excel" not in current_data:
        return Titled(
            "Erro",
            Main(
                Section(
                    Article(
                        P("❌ Dados não encontrados"),
                        cls="section-card"
                    ),
                    cls="container"
                )
            )
        )
    xbytes = current_data[f"{data_id}_excel"]
    fname = f"Relatorio_Certificados_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    headers = {
        "Content-Disposition": f'attachment; filename="{fname}"',
        "X-Content-Type-Options": "nosniff"
    }
    return StreamingResponse(
        io.BytesIO(xbytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers=headers
    )


@app.post("/envia-emails/{data_id}/{tipo}")
async def envia_emails_lote(request, data_id: str, tipo: str):
    df = current_data.get(data_id)
    if df is None:
        return Div(P("❌ Dados não encontrados"), cls="section-card")

    if tipo == "vencido":
        filtro = df['Status'] == 'Vencido'
        assunto_base = "AVISO: Certificado Digital Vencido - "
        funcao_corpo = corpo_email_vencido
        target_id = "resultado_envio_vencido"
    elif tipo == "avencer":
        filtro = df['Status'] == 'A vencer'
        assunto_base = "ALERTA: Certificado Digital Vence em Breve - "
        funcao_corpo = corpo_email_a_vencer
        target_id = "resultado_envio_avencer"
    else:
        return Div(P("❌ Tipo de e-mail inválido"), cls="section-card")

    certificados = df[filtro]
    if certificados.empty:
        return Div(
            P(f"✅ Nenhum certificado {tipo.replace('_', ' ')} encontrado.",
              style="font-size:0.9rem;font-weight:600;color:#059669;margin:0"),
            cls="section-card",
            id=target_id
        )

    enviados, erros = 0, 0
    linhas = []

    for idx, cert in certificados.iterrows():
        email = (cert.get('Email') or '').strip()
        if not email or '@' not in email:
            continue

        empresa = cert.get('Empresa', 'Cliente') or 'Cliente'
        vencimento = cert.get('Vencimento', 'Data não informada') or 'Data não informada'

        assunto = f"{assunto_base}{empresa}"
        html = funcao_corpo(empresa, vencimento)

        ok, msg = enviar_email_smtp(email, assunto, html)

        if ok:
            enviados += 1
            linhas.append(
                Tr(
                    Td("✅"),
                    Td(empresa),
                    Td(vencimento),
                    Td(email),
                    Td("Enviado com sucesso")
                )
            )
        else:
            erros += 1
            linhas.append(
                Tr(
                    Td("❌"),
                    Td(empresa),
                    Td(vencimento),
                    Td(email),
                    Td(msg)
                )
            )

    resumo = Div(
        P(
            Strong("Resumo do Envio: "),
            Span(
                f"{enviados} enviados • {erros} erros • {len(certificados)} tentativas",
                style="color:#0f172a;font-weight:600;font-size:0.9rem"
            )
        ),
        cls="mt-2"
    )

    tabela = (
        Table(
            Thead(Tr(Th("Status"), Th("Empresa"), Th("Vencimento"), Th("E-mail"), Th("Mensagem"))),
            Tbody(*linhas)
        ) if linhas else P("Nenhum e-mail válido para enviar.")
    )

    return Div(
        resumo,
        tabela,
        cls="section-card",
        id=target_id
    )


@app.post("/envia-email-individual/{data_id}/{tipo}/{idx}")
def enviar_email_individual(request, data_id: str, tipo: str, idx: str):
    df = current_data.get(data_id)
    if df is None:
        return Span("❌ Dados não encontrados", cls="inline-feedback err")

    try:
        idx = int(idx)
        cert = df.iloc[idx]
    except (ValueError, IndexError):
        return Span("❌ Certificado não encontrado", cls="inline-feedback err")

    if tipo == "vencido":
        assunto_base = "AVISO: Certificado Digital Vencido - "
        funcao_corpo = corpo_email_vencido
    elif tipo == "avencer":
        assunto_base = "ALERTA: Certificado Digital Vence em Breve - "
        funcao_corpo = corpo_email_a_vencer
    else:
        return Span("❌ Tipo de e-mail inválido", cls="inline-feedback err")

    email = (cert.get('Email') or '').strip()
    if not email or '@' not in email:
        return Span("❌ E-mail inválido", cls="inline-feedback err")

    empresa = cert.get('Empresa', 'Cliente') or 'Cliente'
    vencimento = cert.get('Vencimento', 'Data não informada') or 'Data não informada'

    assunto = f"{assunto_base}{empresa}"
    html = funcao_corpo(empresa, vencimento)

    ok, msg = enviar_email_smtp(email, assunto, html)

    if ok:
        return Span("✅ E-mail enviado!", cls="inline-feedback ok")
    else:
        return Span(f"❌ Erro: {msg}", cls="inline-feedback err")


if __name__ == "__main__":
    if not EMAIL_USER:
        print("⚠️  AVISO: Configure as variáveis de ambiente para e-mail:")
        print("   - EMAIL_USER: Seu e-mail")
        print("   - EMAIL_PASSWORD: Sua senha/app password")
        print("   - SMTP_SERVER: servidor SMTP (padrão: smtp.gmail.com)")
        print("   - SMTP_PORT: porta SMTP (padrão: 587)")

    # Rode: uvicorn nome_do_arquivo:app --reload --port 5001
    serve(port=5001)