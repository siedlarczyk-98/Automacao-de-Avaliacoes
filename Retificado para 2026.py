import os
import shutil
import base64
from datetime import datetime, timedelta

import pandas as pd
import requests
import openai
from dotenv import load_dotenv
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import (
    Mail, Attachment, FileContent, FileName, FileType, Disposition,
    MailSettings, SandBoxMode
)
from python_http_client.exceptions import BadRequestsError

# ————— Carrega as variáveis do arquivo .env —————
load_dotenv()

# ————— Configuração Geral —————
BASE_URL          = os.getenv("METABASE_BASE_URL")
METABASE_API_KEY  = os.getenv("METABASE_API_KEY")
DASHBOARD_ID      = int(os.getenv("METABASE_DASHBOARD_ID", 48))

SCRIPT_DIR        = os.path.dirname(os.path.abspath(__file__))
RAW_XLSX          = os.path.join(SCRIPT_DIR, "raw_table.xlsx")
FILTERED_XLSX     = os.path.join(SCRIPT_DIR, "filtered_comments.xlsx")

# Puxando chaves do .env
SENDGRID_API_KEY  = os.getenv("SENDGRID_API_KEY")
FROM_EMAIL        = os.getenv("SENDGRID_FROM_EMAIL")
MARITACA_API_KEY  = os.getenv("MARITACA_API_KEY")

ANALYST_EMAILS    = [
    "vanessa.fraga@cursosactive.com.br",
    "bianca.zalaf@cursosactive.com.br",
    "mayara.bringel@cursosactive.com.br"
]
TEMPLATE_POSITIVO = "d-6a4936974b5b42eabdf6cb3021b3e81f"
TEMPLATE_NEGATIVO = "d-25aedd6fc80c4133a92e2d2d70f33908"

# ————— MODO DE TESTE (DRY RUN) —————
DRY_RUN = False

openai_client = openai.OpenAI(
    api_key=MARITACA_API_KEY, 
    base_url="https://chat.maritaca.ai/api",
)

# ————— Funções de Arquivo de Archive —————
ARCHIVE_DIR    = os.path.join(SCRIPT_DIR, "archive")
RAW_ARCHIVE    = os.path.join(ARCHIVE_DIR, "raw")
FILTER_ARCHIVE = os.path.join(ARCHIVE_DIR, "filtered")

def ensure_archive_dirs():
    os.makedirs(RAW_ARCHIVE, exist_ok=True)
    os.makedirs(FILTER_ARCHIVE, exist_ok=True)

def archive_file(src_path, dst_dir, prefix):
    if os.path.exists(src_path):
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        dst_name = f"{prefix}_{ts}.xlsx"
        if DRY_RUN:
            print(f"[ARQUIVO] (Simulação) Moveria {os.path.basename(src_path)} para archive/{dst_name}")
        else:
            shutil.move(src_path, os.path.join(dst_dir, dst_name))

# ————— Funções de Envio —————

def send_via_sendgrid(to_email, subject, body="Em anexo, os casos filtrados para revisão dessa semana", attachment_path=None, sandbox=False):
    if DRY_RUN:
        print(f"\n[EMAIL ANALISTA] (Simulação) Para: {to_email}")
        print(f"   Assunto: {subject}")
        print(f"   Anexo simulado: {attachment_path}")
        return

    message = Mail(
        from_email=FROM_EMAIL,
        to_emails=to_email,
        subject=subject,
        html_content=body
    )
    if sandbox:
        message.mail_settings = MailSettings(sandbox_mode=SandBoxMode(enable=True))

    if attachment_path and os.path.exists(attachment_path):
        with open(attachment_path, "rb") as f:
            raw = f.read()
        encoded = base64.b64encode(raw).decode()
        attach = Attachment(
            FileContent(encoded),
            FileName(os.path.basename(attachment_path)),
            FileType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
            Disposition("attachment")
        )
        message.add_attachment(attach)

    sg = SendGridAPIClient(SENDGRID_API_KEY)
    try:
        resp = sg.send(message)
        print(f"[SendGrid] to {to_email}: {resp.status_code}")
    except BadRequestsError as e:
        print(f"[SendGrid] BadRequest {e.status_code}: {e.body}")
        raise


def send_to_student(student_email, sentiment, comment_text, nota):
    if pd.isna(student_email) or not str(student_email).strip():
        return
    
    if sentiment == "positivo":
        template_id = TEMPLATE_POSITIVO
    elif sentiment == "neutro":
        template_id = TEMPLATE_POSITIVO if nota >= 4 else TEMPLATE_NEGATIVO
    else:
        template_id = TEMPLATE_NEGATIVO

    if DRY_RUN:
        print(f"[EMAIL ALUNO] (Simulação) Para: {student_email} | Nota: {nota} | Sentimento (IA): {sentiment}")
        print(f"   -> Decisão Template: {'POSITIVO' if template_id == TEMPLATE_POSITIVO else 'NEGATIVO'}")
        return

    message = Mail(
        from_email=FROM_EMAIL,
        to_emails=student_email
    )
    message.template_id = template_id
    message.dynamic_template_data = {
        "comentario": comment_text,
        "sentimento": sentiment,
        "nota": nota
    }
    
    sg = SendGridAPIClient(SENDGRID_API_KEY)
    try:
        resp = sg.send(message)
        print(f"[SendGrid] student {student_email} ({sentiment}, nota={nota}): {resp.status_code}")
    except BadRequestsError as e:
        # Apenas avisa, sem quebrar o código inteiro
        print(f"[SendGrid] BadRequest {e.status_code}: {e.body} - Pulando envio para {student_email}")

# ————— Funções Metabase e Classificação IA —————

def login(session):
    print(">>> Configurando autenticação via API Key do Metabase...")
    if not METABASE_API_KEY:
        raise ValueError("Chave de API do Metabase não encontrada no .env!")
    
    # Injeta a API Key diretamente no cabeçalho
    session.headers.update({
        "x-api-key": METABASE_API_KEY,
        "Content-Type": "application/json"
    })
    
    # Faz um teste rápido para garantir que a chave tem permissão
    resp = session.get(f"{BASE_URL}/api/user/current", timeout=15)
    if resp.status_code == 200:
        print("✅ Autenticação via API Key funcionando perfeitamente!")
    else:
        print(f"❌ A API Key falhou (Status {resp.status_code}).")
        raise RuntimeError("API Key inválida. Verifique se copiou certo do Metabase.")


def fetch_dashboard(session):
    resp = session.get(f"{BASE_URL}/api/dashboard/{DASHBOARD_ID}", timeout=15)
    resp.raise_for_status()
    return resp.json()


def fetch_card_data(session, card_id):
    resp = session.post(f"{BASE_URL}/api/card/{card_id}/query/json", timeout=30)
    resp.raise_for_status()
    return resp.json()


def filter_last_7_days(df, date_col):
    df2 = df.copy()
    df2[date_col] = pd.to_datetime(df2[date_col], errors='coerce')
    if df2[date_col].dt.tz is not None:
        df2[date_col] = df2[date_col].dt.tz_convert(None)
    cutoff = datetime.now() - timedelta(days=7)
    return df2[df2[date_col] >= cutoff]

# --- NOVA LÓGICA DE IA (ESCALA 1-5 CORRIGIDA) ---

def classify_comment(text):
    if not isinstance(text, str) or len(text.strip()) < 3:
        return False

    system_instruction = (
        "Você é um especialista em triagem de qualidade de cursos médicos. "
        "Sua tarefa é identificar se um comentário de aluno precisa ser escalado para a equipe pedagógica."
    )

    prompt = (
        "Analise o comentário abaixo e decida se ele deve ser ESCALADO.\n\n"
        "CRITÉRIOS PARA ESCALAR (SIM):\n"
        "- Aponta erro no gabarito ou erro técnico/médico na questão.\n"
        "- Crítica construtiva sobre o conteúdo ou metodologia.\n"
        "- Relato de erro factual na explicação.\n"
        "- Reclamação grave sobre a experiência de aprendizado.\n\n"
        "CRITÉRIOS PARA IGNORAR (NÃO):\n"
        "- Elogios (ex: 'Muito bom', 'Excelente aula').\n"
        "- Comentários genéricos ou vazios (ex: '.', 'ok', 'gostei').\n"
        "- Dúvidas simples que não indicam erro do material.\n"
        "- Reclamações puramente técnicas de internet do usuário (ex: 'minha net caiu').\n\n"
        "EXEMPLOS:\n"
        "Comentário: 'A resposta da questão 2 está contraditória com o vídeo.' -> RESPOSTA: SIM\n"
        "Comentário: 'Gostei muito da didática.' -> RESPOSTA: NÃO\n"
        "Comentário: 'Achei o áudio um pouco baixo, mas deu pra ouvir.' -> RESPOSTA: NÃO\n"
        "Comentário: 'O professor fala que a dose é 5mg, mas no texto diz 10mg.' -> RESPOSTA: SIM\n\n"
        f"Comentário para análise: \"{text}\"\n\n"
        "Responda APENAS com 'SIM' ou 'NÃO'."
    )

    try:
        resp = openai_client.chat.completions.create(
            model="sabia-4",
            messages=[
                {"role": "system", "content": system_instruction},
                {"role": "user", "content": prompt}
            ],
            temperature=0,
            max_tokens=10
        )
        content = resp.choices[0].message.content.strip().upper()
        should_escalate = "SIM" in content

        if DRY_RUN:
            print(f" > [IA Revisão] Escalar: {'SIM' if should_escalate else 'NÃO'} | Texto: {text[:60]}...")

        return should_escalate

    except Exception as e:
        print(f"[Maritaca AI] erro ao classificar revisão: {e}")
        return False


def classify_sentiment(text: str, nota: float) -> str:
    if not isinstance(text, str):
        text = ""

    system_instruction = (
        "Você é um analista de sentimento focado em feedback de alunos. "
        "Use a nota (escala de 1 a 5 estrelas) como âncora principal, e o texto para refinar a classificação."
    )

    prompt = (
        f"O aluno deu uma nota {nota} (numa escala de 1 a 5) e fez o seguinte comentário: \"{text}\".\n\n"
        "Regras:\n"
        "1. Nota alta (4 ou 5) com elogio ou sem texto -> 'positivo'.\n"
        "2. Nota baixa (1, 2 ou 3) com crítica -> 'negativo'.\n"
        "3. Nota alta (4 ou 5), mas texto com crítica severa -> 'negativo' (ironia ou erro de digitação).\n"
        "4. Nota média (3) ou comentários ambíguos -> 'neutro'.\n\n"
        "Classifique APENAS como: 'positivo', 'negativo' ou 'neutro'."
    )
    
    try:
        resp = openai_client.chat.completions.create(
            model="sabia-4",
            messages=[
                {"role": "system", "content": system_instruction},
                {"role": "user", "content": prompt}
            ],
            temperature=0,
            max_tokens=10
        )
        sentiment = resp.choices[0].message.content.strip().lower()
        
        if "negativo" in sentiment: return "negativo"
        if "positivo" in sentiment: return "positivo"
        return "neutro"

    except Exception as e:
        print(f"[Maritaca AI] erro ao classificar sentimento: {e}")
        return "neutro"

# ————— Fluxo Principal —————

def main():
    print(f"=== INICIANDO SCRIPT (DRY RUN: {DRY_RUN}) ===")
    
    # 0) preparar diretórios de archive
    ensure_archive_dirs()
    archive_file(RAW_XLSX, RAW_ARCHIVE, "raw_table")
    archive_file(FILTERED_XLSX, FILTER_ARCHIVE, "filtered_comments")

    # 1) Extrair dados do Metabase
    print(">>> Conectando ao Metabase...")
    with requests.Session() as session:
        login(session)
        dash   = fetch_dashboard(session)
        cards  = dash.get("dashcards", [])
        target = "tabela avaliações"
        df     = None
        for c in cards:
            name = (c.get("card") or {}).get("name", "").lower()
            if target in name:
                cid = c.get("card_id") or c.get("card", {}).get("id")
                print(f"🔎 Extraindo card #{cid} → '{name}'")
                df = pd.DataFrame(fetch_card_data(session, cid))
                break
        if df is None:
            raise RuntimeError(f"Card '{target}' não encontrado")

    # 2) Detectar colunas
    cols        = df.columns.tolist()
    try:
        comment_col = next(c for c in cols if "coment" in c.lower())
        nota_col    = next(c for c in cols if "nota" in c.lower())
        date_col    = next((c for c in cols if any(p in c.lower() for p in ("created","data","date"))), None)
        if not date_col:
            date_col = cols[0]
            print("⚠️ Aviso: Coluna de data não identificada. Usando a primeira coluna.")
    except StopIteration as e:
        print(f"Erro: Colunas esperadas não encontradas. Colunas disponíveis: {cols}")
        return

    print(f"Colunas detectadas: Data='{date_col}', Nota='{nota_col}', Comentário='{comment_col}'")

    # 3) Salvar raw e filtrar últimos 7 dias
    
    raw_filename = RAW_XLSX
    if DRY_RUN:
        raw_filename = raw_filename.replace(".xlsx", "_DRYRUN.xlsx")
    
    df.to_excel(raw_filename, index=False)
    print(f"[ARQUIVO] Salvo tabela bruta em: {raw_filename}")
    
    df7 = filter_last_7_days(df, date_col)
    print(f"Registros nos últimos 7 dias: {len(df7)}")

    if len(df7) == 0:
        print("Nenhum registro recente encontrado. Encerrando.")
        return

    # 4) Classificar revisão (Escalar)
    print(">>> Classificando comentários para revisão (IA)...")
    df7["Escalar"] = df7[comment_col].fillna("").apply(classify_comment)
    
    df_filtered   = df7[df7["Escalar"]]
    df_not        = df7[~df7["Escalar"]]

    print(f"Total para escalar (Revisão): {len(df_filtered)}")
    print(f"Total para auto-resposta: {len(df_not)}")

    # 5) Salvar e enviar planilha de revisão
    filtered_filename = FILTERED_XLSX
    if DRY_RUN:
        filtered_filename = filtered_filename.replace(".xlsx", "_DRYRUN.xlsx")

    df_filtered.to_excel(filtered_filename, index=False)
    print(f"[ARQUIVO] Salvo tabela filtrada em: {filtered_filename}")
    
    if len(df_filtered) > 0:
        for addr in ANALYST_EMAILS:
            send_via_sendgrid(
                to_email=addr,
                subject="Comentários para revisão (IA Filtered)",
                attachment_path=filtered_filename, 
                sandbox=DRY_RUN
            )
    else:
        print("Nenhum caso crítico encontrado para enviar aos analistas.")

    # 6) Auto-respostas (Sentimento)
    print(">>> Processando auto-respostas...")
    email_cols = [c for c in cols if "@" in c or "email" in c.lower()]
    if email_cols:
        ecol = email_cols[0]
        count_sent = 0
        for _, row in df_not.iterrows():
            student_email = row[ecol]
            if pd.isna(student_email) or not str(student_email).strip():
                continue

            nota         = row[nota_col]
            comment_text = row[comment_col]
            
            # Chama a IA de sentimento
            sentiment    = classify_sentiment(comment_text, nota)
            
            # Dispara a função de envio (ou simulação)
            send_to_student(student_email, sentiment, comment_text, nota)
            count_sent += 1
        
        print(f"Processamento concluído. {count_sent} respostas processadas.")
    else:
        print("Coluna de e-mail não encontrada. Auto-respostas puladas.")

if __name__ == "__main__":
    main()