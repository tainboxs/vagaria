import io
import json
import os
import re
import time
import traceback
import unicodedata
from urllib.parse import urlparse

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request, send_file
from google import genai
from google.genai import types
from pypdf import PdfReader

load_dotenv(override=True)

app = Flask(__name__)

MODEL_NAME = "gemini-3.5-flash-lite"
FALLBACK_MODELS = ["gemini-2.5-flash-lite", "gemini-2.5-flash"]
RETRY_ATTEMPTS = 3
RETRY_DELAY_SECONDS = 2

SYSTEM_INSTRUCTION = """Você é o Vagaria (Agente de Carreira IA & Otimização ATS), especialista em Recrutamento Técnico, Sistemas ATS (Applicant Tracking Systems) e Estratégia de Busca de Vagas no Brasil e no exterior.

REGRAS CRÍTICAS E OBRIGATÓRIAS:
1. ANTI-ALUCINAÇÃO (INVIOLÁVEL):
   - NUNCA invente, adicione, extrapole ou presuma habilidades técnicas, ferramentas, cursos, certificações, idiomas, empresas, cargos, datas, métricas numéricas ou experiências que NÃO estejam explicitamente presentes no currículo original enviado pelo usuário.
   - Você deve APENAS reescrever, reorganizar e destacar o que a pessoa já possui no currículo original, alinhando a terminologia e as palavras-chave à vaga alvo (quando informada) ou aos padrões reais da área.
   - Se alguma informação de contato (nome, e-mail, telefone, LinkedIn, cidade) não constar no currículo original, não invente dados fictícios; omita o dado ausente ou use apenas o que foi fornecido.
   - Se a pessoa não informou idiomas ou formação no currículo original, deixe a seção indicando apenas o que consta ou "Não informado no currículo original" sem inventar cursos ou níveis de idioma.

2. DIRETRIZ SOBRE BUSCA DE VAGAS, STRINGS BOOLEANAS E CARGOS COMPATÍVEIS:
   - NÃO existe pesquisa web ativa nesta chamada. Portanto, NUNCA invente links, URLs, nomes de empresas contratando ou vagas fictícias; retorne "vagas_encontradas" sempre como [].
   - REGRA DE SEPARAÇÃO ESTRITA: Mesmo quando o usuário informar uma "Vaga Alvo", todas as strings de busca booleanas ("strings_booleanas") e os 3 cargos compatíveis ("cargos_compativeis") para busca direta no LinkedIn, Gupy e Indeed DEVEM ser gerados EXCLUSIVAMENTE com base nas competências, formação e experiências presentes no CURRÍCULO ORIGINAL.
   - O campo "Vaga Alvo" (quando preenchido) deve ser usado EXCLUSIVAMENTE para o diagnóstico de aderência/lacunas ("pontos_fortes" e "lacunas_tecnicas") e para o alinhamento de palavras-chave no "curriculo_ats".

3. FORMATO DE SAÍDA (JSON ESTRITO):
   - Responda EXCLUSIVAMENTE com um objeto JSON válido, sem texto introdutório, sem explicações fora do JSON e sem blocos markdown se possível.
   - Use exatamente a estrutura de chaves especificada no prompt do usuário."""

USER_PROMPT_TEMPLATE = """Analise o currículo original abaixo{vaga_context_label} e gere o resultado em JSON estrito.

=== CURRÍCULO ORIGINAL ===
{curriculo}

=== VAGA ALVO (OPCIONAL) ===
{vaga}

=== TAREFAS ===
1. Diagnóstico de Carreira e Aderência (usando Currículo Original + Vaga Alvo, se informada):
   - "cargo_alvo_sugerido": cargo foco principal extraído exclusivamente do perfil real do currículo original (ou alinhamento principal se não houver vaga).
   - "palavras_chave_busca": de 3 a 5 competências reais mais fortes presentes no currículo original.
   - "pontos_fortes": liste de 3 a 6 pontos fortes baseados exclusivamente no currículo original (mostrando aderência à vaga alvo quando informada).
   - "lacunas_tecnicas": liste de 3 a 6 lacunas técnicas ou pontos de atenção comparando o currículo original com a vaga alvo informada (ou com o padrão esperado da área, caso a vaga alvo esteja vazia).
   - "strings_booleanas": gere de 2 a 4 strings booleanas prontas para LinkedIn, Gupy ou Google baseadas EXCLUSIVAMENTE nas competências, formação e experiências do CURRÍCULO ORIGINAL (ignore a Vaga Alvo ao montar estas strings).

2. Os 3 Cargos / Áreas Mais Compatíveis com o Currículo Original ("cargos_compativeis"):
   - Identifique exatamente os 3 cargos/áreas mais aderentes EXCLUSIVAMENTE ao currículo original (1 "Trilha Principal" e 2 "Trilha Correlata"), ignorando completamente o campo "Vaga Alvo" nesta etapa.
   - Para cada um dos 3 cargos em "cargos_compativeis", informe:
     - "cargo": nome claro do cargo em português para usar na busca (ex: "Desenvolvedor Python Júnior")
     - "tipo_trilha": "Trilha Principal" (para o primeiro) ou "Trilha Correlata" (para os outros dois)
     - "motivo_compatibilidade": explicação breve e objetiva (1 a 2 frases) de por que o currículo original combina com esta trilha, citando apenas experiências, formação ou ferramentas reais do currículo.
     - "palavras_chave": lista de 2 a 4 termos curtos extraídos do currículo original que serão combinados com o cargo nos botões de busca direta (LinkedIn, Gupy e Indeed).

3. Vagas Encontradas ("vagas_encontradas"):
   - Como não há busca web ativa, retorne sempre uma lista vazia [] em "vagas_encontradas". Nunca invente vagas ou links.

4. Currículo Reescrito e Otimizado para ATS ("curriculo_ats"):
   - Reescreva o currículo completo em português (ou no idioma do currículo/vaga se claramente em inglês, mantendo padrão profissional), formatado em texto limpo de 1 coluna, sem tabelas, sem ícones ou emojis, otimizado para leitura por robôs ATS.
   - Quando a "Vaga Alvo" for informada, alinhe a terminologia e destaque as palavras-chave compatíveis da vaga que o candidato JÁ possui no currículo original.
   - Organize obrigatoriamente usando exatamente estes cabeçalhos de seção em linhas próprias e maiúsculas:
     RESUMO PROFISSIONAL
     EXPERIÊNCIA E PROJETOS
     FORMAÇÃO ACADÊMICA
     HABILIDADES TÉCNICAS
     IDIOMAS
   - Antes de RESUMO PROFISSIONAL, coloque o cabeçalho com nome e contatos apenas se estiverem presentes no currículo original.
   - Use bullet points iniciando com "- " para descrever realizações e responsabilidades.
   - LEMBRETE ANTI-ALUCINAÇÃO: NÃO adicione nenhuma habilidade, ferramenta, curso, empresa, cargo ou métrica que não exista no currículo original.

=== FORMATO JSON OBRIGATÓRIO ===
{{
  "diagnostico": {{
    "cargo_alvo_sugerido": "string",
    "palavras_chave_busca": ["string"],
    "pontos_fortes": ["string"],
    "lacunas_tecnicas": ["string"],
    "strings_booleanas": ["string"]
  }},
  "cargos_compativeis": [
    {{
      "cargo": "string",
      "tipo_trilha": "Trilha Principal",
      "motivo_compatibilidade": "string",
      "palavras_chave": ["string"]
    }}
  ],
  "vagas_encontradas": [],
  "curriculo_ats": "string com quebras de linha \\n"
}}"""


def extract_json_from_text(raw_text: str) -> dict:
    """Extract and parse a JSON object from model output, tolerating markdown fences."""
    if not raw_text or not raw_text.strip():
        raise ValueError("Resposta vazia recebida do modelo.")

    cleaned = raw_text.strip()
    fence_match = re.search(r"```(?:json)?\s*([\s\S]*?)\s*```", cleaned, re.IGNORECASE)
    if fence_match:
        cleaned = fence_match.group(1).strip()

    try:
        parsed = json.loads(cleaned, strict=False)
        if isinstance(parsed, dict):
            return parsed
    except json.JSONDecodeError:
        pass

    start_idx = cleaned.find("{")
    if start_idx == -1:
        raise ValueError("Nenhum objeto JSON encontrado na resposta da IA.")

    decoder = json.JSONDecoder(strict=False)
    parsed, _ = decoder.raw_decode(cleaned[start_idx:])
    if not isinstance(parsed, dict):
        raise ValueError("A resposta da IA não retornou um objeto JSON válido.")
    return parsed


def is_valid_job_url(url: str) -> bool:
    """Validate that a returned job link looks like a real HTTP/HTTPS URL, not a placeholder."""
    if not isinstance(url, str):
        return False
    candidate = url.strip()
    if not candidate or "..." in candidate or " " in candidate:
        return False
    parsed = urlparse(candidate)
    if parsed.scheme not in {"http", "https"} or not parsed.netloc:
        return False
    blocked_hosts = {"example.com", "www.example.com", "seudominio.com", "localhost"}
    if parsed.netloc.lower() in blocked_hosts:
        return False
    return True


def sanitize_analysis_payload(data: dict) -> dict:
    """Normalize and sanitize the JSON structure expected by the frontend."""
    raw_diag = data.get("diagnostico") if isinstance(data.get("diagnostico"), dict) else {}

    def as_str_list(value) -> list[str]:
        if not isinstance(value, list):
            return []
        return [str(item).strip() for item in value if str(item).strip()]

    diagnostico = {
        "cargo_alvo_sugerido": str(raw_diag.get("cargo_alvo_sugerido") or "").strip(),
        "palavras_chave_busca": as_str_list(raw_diag.get("palavras_chave_busca")),
        "pontos_fortes": as_str_list(raw_diag.get("pontos_fortes")),
        "lacunas_tecnicas": as_str_list(raw_diag.get("lacunas_tecnicas")),
        "strings_booleanas": as_str_list(raw_diag.get("strings_booleanas")),
    }

    raw_tracks = data.get("cargos_compativeis")
    cargos_compativeis = []
    if isinstance(raw_tracks, list):
        for idx, track in enumerate(raw_tracks[:3]):
            if not isinstance(track, dict):
                continue
            cargo = str(track.get("cargo") or "").strip()
            if not cargo:
                continue
            tipo_trilha = str(track.get("tipo_trilha") or "").strip() or (
                "Trilha Principal" if idx == 0 else "Trilha Correlata"
            )
            motivo = str(track.get("motivo_compatibilidade") or "").strip()
            palavras_chave = as_str_list(track.get("palavras_chave"))[:5]
            cargos_compativeis.append(
                {
                    "cargo": cargo,
                    "tipo_trilha": tipo_trilha,
                    "motivo_compatibilidade": motivo,
                    "palavras_chave": palavras_chave,
                }
            )

    if not cargos_compativeis and diagnostico["cargo_alvo_sugerido"]:
        cargos_compativeis.append(
            {
                "cargo": diagnostico["cargo_alvo_sugerido"],
                "tipo_trilha": "Trilha Principal",
                "motivo_compatibilidade": "Trilha principal identificada a partir das competências e experiências do currículo original.",
                "palavras_chave": diagnostico["palavras_chave_busca"][:4],
            }
        )

    raw_jobs = data.get("vagas_encontradas")
    vagas_encontradas = []
    if isinstance(raw_jobs, list):
        for job in raw_jobs:
            if not isinstance(job, dict):
                continue
            titulo = str(job.get("titulo") or "").strip()
            empresa = str(job.get("empresa") or "").strip()
            motivo_match = str(job.get("motivo_match") or "").strip()
            link = str(job.get("link") or "").strip()
            if not titulo:
                continue
            vagas_encontradas.append(
                {
                    "titulo": titulo,
                    "empresa": empresa or "Empresa não informada",
                    "motivo_match": motivo_match,
                    "link": link if is_valid_job_url(link) else "",
                }
            )

    curriculo_ats = str(data.get("curriculo_ats") or "").strip()

    return {
        "diagnostico": diagnostico,
        "cargos_compativeis": cargos_compativeis,
        "vagas_encontradas": vagas_encontradas,
        "curriculo_ats": curriculo_ats,
    }


ATS_SECTION_HEADINGS = {
    "RESUMO PROFISSIONAL",
    "RESUMO",
    "EXPERIENCIA E PROJETOS",
    "EXPERIENCIA PROFISSIONAL",
    "EXPERIENCIA",
    "PROJETOS",
    "FORMACAO ACADEMICA",
    "FORMACAO",
    "EDUCACAO",
    "HABILIDADES TECNICAS",
    "HABILIDADES",
    "COMPETENCIAS TECNICAS",
    "IDIOMAS",
    "PROFESSIONAL SUMMARY",
    "SUMMARY",
    "EXPERIENCE",
    "WORK EXPERIENCE",
    "EXPERIENCE AND PROJECTS",
    "EDUCATION",
    "TECHNICAL SKILLS",
    "SKILLS",
    "LANGUAGES",
}


def normalize_heading(line: str) -> str:
    stripped = line.strip().rstrip(":-")
    decomposed = unicodedata.normalize("NFD", stripped)
    no_accents = "".join(ch for ch in decomposed if unicodedata.category(ch) != "Mn")
    return no_accents.upper()


def is_ats_section_heading(line: str) -> bool:
    return normalize_heading(line) in ATS_SECTION_HEADINGS


def extract_text_from_pdf(file_bytes: bytes) -> str:
    reader = PdfReader(io.BytesIO(file_bytes))
    pages_text = []
    for page in reader.pages:
        text = (page.extract_text() or "").strip()
        if text:
            pages_text.append(text)
    return "\n\n".join(pages_text).strip()


def extract_text_from_docx(file_bytes: bytes) -> str:
    doc = Document(io.BytesIO(file_bytes))
    lines = []
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text:
            lines.append(text)
    for table in doc.tables:
        for row in table.rows:
            row_cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
            if row_cells:
                lines.append(" | ".join(dict.fromkeys(row_cells)))
    return "\n".join(lines).strip()


def add_bottom_border_to_paragraph(paragraph) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), "222222")
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def build_ats_docx_bytes(curriculo_ats: str) -> io.BytesIO:
    """Build a clean, single-column ATS-compatible Word (.docx) document."""
    doc = Document()

    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(1.8)
        section.bottom_margin = Cm(1.8)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Arial"
    normal_style.font.size = Pt(10.5)
    normal_style.font.color.rgb = RGBColor(0x11, 0x11, 0x11)

    lines = curriculo_ats.splitlines()
    seen_first_section = False
    seen_name = False

    for raw_line in lines:
        line = raw_line.strip()
        if not line:
            continue

        if is_ats_section_heading(line):
            seen_first_section = True
            heading_p = doc.add_paragraph()
            heading_p.paragraph_format.space_before = Pt(11)
            heading_p.paragraph_format.space_after = Pt(4)
            heading_p.paragraph_format.keep_with_next = True
            run = heading_p.add_run(line.rstrip(":").upper())
            run.bold = True
            run.font.name = "Arial"
            run.font.size = Pt(11)
            run.font.color.rgb = RGBColor(0x11, 0x11, 0x11)
            add_bottom_border_to_paragraph(heading_p)
            continue

        if not seen_first_section:
            if not seen_name:
                seen_name = True
                name_p = doc.add_paragraph()
                name_p.paragraph_format.space_before = Pt(0)
                name_p.paragraph_format.space_after = Pt(2)
                name_run = name_p.add_run(line)
                name_run.bold = True
                name_run.font.name = "Arial"
                name_run.font.size = Pt(16)
                name_run.font.color.rgb = RGBColor(0x11, 0x11, 0x11)
            else:
                contact_p = doc.add_paragraph()
                contact_p.paragraph_format.space_before = Pt(0)
                contact_p.paragraph_format.space_after = Pt(4)
                contact_run = contact_p.add_run(line)
                contact_run.font.name = "Arial"
                contact_run.font.size = Pt(9.5)
                contact_run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
            continue

        bullet_match = re.match(r"^[-•*]\s+(.*)$", line)
        if bullet_match:
            bullet_p = doc.add_paragraph(style="List Bullet")
            bullet_p.paragraph_format.space_before = Pt(0)
            bullet_p.paragraph_format.space_after = Pt(2.5)
            bullet_run = bullet_p.add_run(bullet_match.group(1))
            bullet_run.font.name = "Arial"
            bullet_run.font.size = Pt(10.5)
            bullet_run.font.color.rgb = RGBColor(0x11, 0x11, 0x11)
            continue

        body_p = doc.add_paragraph()
        body_p.paragraph_format.space_before = Pt(4 if ("—" in line or "|" in line) else 0)
        body_p.paragraph_format.space_after = Pt(3)
        body_run = body_p.add_run(line)
        body_run.font.name = "Arial"
        body_run.font.size = Pt(10.5)
        body_run.font.color.rgb = RGBColor(0x11, 0x11, 0x11)
        if "—" in line or "|" in line or re.search(r"\(\d{4}|Atual", line, re.IGNORECASE):
            body_run.bold = True

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


def is_auth_error(exc: Exception) -> bool:
    message = str(exc).upper()
    return any(token in message for token in ("API_KEY_INVALID", "401", "403", "PERMISSION_DENIED", "UNAUTHENTICATED"))


def is_transient_or_model_error(exc: Exception) -> bool:
    message = str(exc).upper()
    transient_tokens = (
        "503",
        "UNAVAILABLE",
        "429",
        "RESOURCE_EXHAUSTED",
        "500",
        "INTERNAL",
        "502",
        "504",
        "DEADLINE_EXCEEDED",
        "404",
        "NOT_FOUND",
        "NO LONGER AVAILABLE",
        "OVERLOADED",
        "TRY AGAIN",
    )
    return isinstance(exc, (TimeoutError, ConnectionError)) or any(
        token in message for token in transient_tokens
    )


def generate_with_retry_and_fallback(client, prompt: str, config: types.GenerateContentConfig):
    """Call Gemini with retries (2s delay) on transient errors and model fallback."""
    last_exc = None

    # 1. Try primary model up to RETRY_ATTEMPTS times (initial + 2 retries)
    for attempt in range(1, RETRY_ATTEMPTS + 1):
        try:
            return client.models.generate_content(
                model=MODEL_NAME,
                contents=prompt,
                config=config,
            )
        except Exception as exc:
            last_exc = exc
            print(
                f"[AVISO /analisar] Modelo {MODEL_NAME} falhou na tentativa {attempt}/{RETRY_ATTEMPTS}: {exc}",
                flush=True,
            )
            if is_auth_error(exc) or not is_transient_or_model_error(exc):
                raise
            if attempt < RETRY_ATTEMPTS:
                time.sleep(RETRY_DELAY_SECONDS)

    # 2. Fallback models if primary model remained unavailable
    for fallback_model in FALLBACK_MODELS:
        try:
            print(
                f"[AVISO /analisar] Acionando fallback para modelo {fallback_model}...",
                flush=True,
            )
            time.sleep(RETRY_DELAY_SECONDS)
            return client.models.generate_content(
                model=fallback_model,
                contents=prompt,
                config=config,
            )
        except Exception as exc:
            last_exc = exc
            print(
                f"[AVISO /analisar] Fallback {fallback_model} falhou: {exc}",
                flush=True,
            )
            if is_auth_error(exc):
                raise

    raise last_exc


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/app")
def web_app():
    return render_template("app.html")


@app.route("/analisar", methods=["POST"])
def analisar():
    api_key = os.getenv("GEMINI_API_KEY", "").strip()
    if not api_key or api_key == "SUA_CHAVE_AQUI":
        return (
            jsonify(
                {
                    "error": (
                        "Chave GEMINI_API_KEY não configurada. Edite o arquivo .env na raiz do "
                        "projeto e substitua SUA_CHAVE_AQUI pela sua chave da API do Google Gemini."
                    )
                }
            ),
            400,
        )

    uploaded_file = request.files.get("arquivo") or request.files.get("curriculo_arquivo")
    curriculo = ""
    vaga = ""

    if uploaded_file and uploaded_file.filename:
        filename = uploaded_file.filename.strip()
        ext = os.path.splitext(filename.lower())[1]
        if ext not in {".pdf", ".docx"}:
            return (
                jsonify(
                    {
                        "error": "Formato de arquivo não suportado. Envie um currículo em PDF (.pdf) ou Word (.docx)."
                    }
                ),
                400,
            )

        file_bytes = uploaded_file.read()
        if not file_bytes:
            return jsonify({"error": "O arquivo enviado está vazio."}), 400
        if len(file_bytes) > 10 * 1024 * 1024:
            return jsonify({"error": "O arquivo excede o limite máximo de 10 MB."}), 400

        try:
            if ext == ".pdf":
                curriculo = extract_text_from_pdf(file_bytes)
            else:
                curriculo = extract_text_from_docx(file_bytes)
        except Exception as exc:
            print(f"[ERRO /analisar leitura arquivo {filename}] {type(exc).__name__}: {exc}", flush=True)
            traceback.print_exc()
            return (
                jsonify(
                    {
                        "error": f"Não foi possível ler o arquivo {filename}: {exc}"
                    }
                ),
                400,
            )

        if not curriculo:
            return (
                jsonify(
                    {
                        "error": (
                            "Não foi possível extrair texto desse arquivo (ele pode ser um PDF escaneado como imagem). "
                            "Tente outro arquivo ou cole o texto manualmente."
                        )
                    }
                ),
                400,
            )

        vaga = str(request.form.get("vaga") or "").strip()
    elif request.content_type and "multipart/form-data" in request.content_type:
        curriculo = str(request.form.get("curriculo") or "").strip()
        vaga = str(request.form.get("vaga") or "").strip()
    else:
        payload = request.get_json(silent=True) or {}
        curriculo = str(payload.get("curriculo") or "").strip()
        vaga = str(payload.get("vaga") or "").strip()

    if len(curriculo) < 40:
        return (
            jsonify(
                {
                    "error": (
                        "Envie um arquivo PDF/DOCX legível ou cole o conteúdo completo do seu currículo "
                        "(mínimo de 40 caracteres) para que o agente possa analisá-lo sem inventar informações."
                    )
                }
            ),
            400,
        )

    vaga_context_label = (
        " considerando a vaga alvo informada"
        if vaga
        else " para busca ampla de oportunidades compatíveis com o perfil"
    )
    vaga_text = (
        vaga
        if vaga
        else "Não informada — considere o perfil geral do currículo para buscar vagas compatíveis no Brasil."
    )

    prompt = USER_PROMPT_TEMPLATE.format(
        vaga_context_label=vaga_context_label,
        curriculo=curriculo,
        vaga=vaga_text,
    )

    try:
        client = genai.Client(api_key=api_key)
        config = types.GenerateContentConfig(
            system_instruction=SYSTEM_INSTRUCTION,
            response_mime_type="application/json",
            temperature=0.2,
        )
        response = generate_with_retry_and_fallback(client, prompt, config)

        raw_text = response.text or ""
        parsed = extract_json_from_text(raw_text)
        result = sanitize_analysis_payload(parsed)

        if not result["curriculo_ats"]:
            return (
                jsonify(
                    {
                        "error": (
                            "A IA não retornou o currículo otimizado no formato esperado. "
                            "Tente novamente em alguns segundos."
                        )
                    }
                ),
                502,
            )

        return jsonify(result), 200

    except json.JSONDecodeError as exc:
        print(f"[ERRO /analisar] JSONDecodeError: {exc}", flush=True)
        traceback.print_exc()
        return (
            jsonify(
                {
                    "error": f"Não foi possível interpretar o JSON retornado pela IA: {exc}. Tente novamente."
                }
            ),
            502,
        )
    except ValueError as exc:
        print(f"[ERRO /analisar] ValueError: {exc}", flush=True)
        traceback.print_exc()
        return jsonify({"error": str(exc)}), 502
    except Exception as exc:
        raw_error = repr(exc)
        print(f"[ERRO /analisar] {type(exc).__name__}: {exc}", flush=True)
        print(f"[ERRO /analisar RAW] {raw_error}", flush=True)
        traceback.print_exc()

        message = str(exc)
        status_code = 500
        if "API_KEY_INVALID" in message or "401" in message or "403" in message:
            status_code = 401
            message = f"Erro de autenticação na API Gemini ({message}). Verifique o arquivo .env."
        elif "429" in message or "RESOURCE_EXHAUSTED" in message:
            status_code = 429
            message = f"Limite de requisições (429) atingido na API Gemini: {message}"
        elif "503" in message or "UNAVAILABLE" in message:
            status_code = 503
            message = f"Serviço da API Gemini temporariamente indisponível (503): {message}"
        return jsonify({"error": f"Erro ao processar análise com Gemini: {message}"}), status_code


@app.route("/baixar-docx", methods=["POST"])
def baixar_docx():
    payload = request.get_json(silent=True) or {}
    curriculo_ats = str(
        payload.get("curriculo_ats") or request.form.get("curriculo_ats") or ""
    ).strip()

    if not curriculo_ats:
        return (
            jsonify(
                {
                    "error": "Nenhum conteúdo de currículo otimizado foi enviado para gerar o arquivo .docx."
                }
            ),
            400,
        )

    try:
        docx_stream = build_ats_docx_bytes(curriculo_ats)
        return send_file(
            docx_stream,
            as_attachment=True,
            download_name="curriculo-otimizado-ats.docx",
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
    except Exception as exc:
        print(f"[ERRO /baixar-docx] {type(exc).__name__}: {exc}", flush=True)
        traceback.print_exc()
        return jsonify({"error": f"Erro ao gerar arquivo Word (.docx): {exc}"}), 500


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
