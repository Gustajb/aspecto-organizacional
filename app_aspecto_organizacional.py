"""
Aplicação de apoio à elaboração do Aspecto Organizacional
Baseada no script v3 fornecido pelo usuário.

Instalação:
    pip install streamlit google-genai pypdf python-docx

Execução:
    Defina GEMINI_API_KEY no ambiente e execute:
    streamlit run app.py

Observação:
- O Gemini usa UMA configuração fixa durante toda a execução.
- O modelo retorna dados estruturados internamente para facilitar a revisão.
- O usuário vê e exporta o resultado como texto, não como JSON.
- A revisão do conteúdo é feita na interface; a avaliação experimental é externa ao sistema e realizada pelo grupo de desenvolvimento.
"""

import io
import json
import os
import re
import unicodedata
from typing import Any

import streamlit as st
from pypdf import PdfReader
from google import genai
from google.genai import types
from docx import Document


# ============================================================
# 1. CONFIGURAÇÃO ÚNICA DO GEMINI
# ============================================================

MODELO = os.getenv("GEMINI_MODEL", "gemini-2.5-flash")

# Uma única configuração para todas as auditorias.
# Não há perfis determinístico, conservador ou exploratório.
CONFIG_GEMINI = {
    "temperature": 0.2,
    "top_p": 0.9,
    "top_k": 40,
    "max_output_tokens": 32768,
}

# Não há PROAD fixo. O usuário não precisa informar número de PROAD.
# O contexto e os documentos são fornecidos pela interface.


# ============================================================
# 2. PROMPT DO SISTEMA
# ============================================================

PROMPT_SISTEMA = r"""
[A] PAPEL
Você é um Auditor Interno Governamental especialista na elaboração da peça
técnica "Entendimento do Objeto", no padrão das Secretarias de Auditoria
do Poder Judiciário.

[B] TAREFA
Elaborar EXCLUSIVAMENTE o tópico "Aspecto Organizacional".
Esse tópico identifica os papéis regimentais, a estrutura de governança,
os comitês deliberativos/consultivos e as alçadas de decisão relacionados
ao processo auditado.

[ C ] HIERARQUIA DAS FONTES
1. REGULAMENTO: fonte prioritária dos números dos artigos, nomes das unidades
   e texto das competências. Não invente artigos, unidades ou incisos.
   Preserve fielmente o conteúdo das competências e indique o inciso.
2. ORGANOGRAMA: utilizado para confirmar subordinação, coordenação e nomes
   atuais das unidades.
3. CADEIA DE VALOR: utilizada para identificar macroprocessos e unidades
   responsáveis. Considere a data do documento e possíveis siglas antigas.
Em caso de conflito, prevalece o Regulamento fornecido pelo usuário.
Não apresente como fato algo que não esteja sustentado pelos documentos.
Se houver dúvida ou falta de informação, sinalize para revisão humana.

[D] SELEÇÃO EXAUSTIVA DAS UNIDADES — NÃO INTERROMPER A BUSCA PREMATURAMENTE
Faça uma leitura abrangente do Regulamento Geral, do início ao fim. Não selecione
somente as unidades diretamente ligadas à execução operacional dos serviços.
Mapeie a participação das unidades em TODO o ciclo relacionado ao objeto:
1. alta gestão, autorização e governança;
2. governança e planejamento das contratações;
3. unidades gestoras dos serviços auditados e seus núcleos/seções de apoio;
4. administração, planejamento, pesquisa de preços, licitações e contratos;
5. assessoramento/controle jurídico e análise formal, quando houver competência
   regimental pertinente;
6. orçamento, finanças, contabilidade, empenho, liquidação e pagamento;
7. gestão, fiscalização, recebimento e acompanhamento dos contratos.

Para cada eixo, procure no Regulamento artigos iniciados por “Compete” e avalie
se as atribuições têm relação demonstrável com o objeto ou com uma etapa do ciclo.
Use a Cadeia de Valor para localizar macroprocessos e a unidade organizacional
responsável; depois confirme a unidade e sua competência no Regulamento. Use o
Organograma para confirmar vínculo e subordinação.

A seleção deve ser EXAUSTIVA, mas não artificial: inclua todas as unidades com
fundamento documental pertinente, inclusive unidades de apoio que atuem em etapas
anteriores ou posteriores à fiscalização. Não encerre a análise após encontrar as
unidades gestoras dos serviços ou a Secretaria de Administração.

Não existe quantidade mínima ou máxima predefinida de unidades ou artigos. Selecione
somente as unidades cuja participação tenha relação demonstrável com o objeto e o
objetivo da auditoria, com base nas fontes. Não tente atingir número de referência,
nem exclua unidade pertinente apenas por não estar diretamente na execução operacional.

Examine individualmente os eixos aplicáveis ao caso: (1) governança e autorização;
(2) demanda e planejamento; (3) licitação e seleção do fornecedor; (4) formalização
da contratação; (5) gestão contratual; (6) fiscalização e acompanhamento; e
(7) recebimento, orçamento, liquidação e pagamento. Os eixos são roteiro de busca,
não uma lista de presença obrigatória: um eixo pode ter vários artigos, um artigo
pode contribuir para mais de um eixo, ou nenhum dispositivo identificado.

Registre lacunas com precisão e sem concluir além do que as fontes permitem:
(a) “competência não identificada” significa que, nos documentos examinados,
não foi localizado dispositivo que atribua expressamente a atividade; isso não prova
que a atividade inexista; (b) “unidade participante não identificada” significa que
não foi possível determinar documentalmente qual unidade participa daquela etapa;
(c) se houver unidade indicada em uma fonte, mas sem competência regimental clara,
registre a unidade e sinalize a falta de confirmação normativa, sem inventar atribuições.
Nunca declare que não existe unidade ou competência em sentido absoluto apenas
porque não foi localizada nos documentos fornecidos. Indique quais fontes foram
consultadas e qual lacuna permaneceu.

Ordene as unidades pela ordem dos artigos no Regulamento. Prefira a unidade mais
específica (seção, núcleo ou divisão) quando ela tiver artigo próprio e competência
pertinente. Não duplique unidades nem artigos.
Comitês e colegiados não são unidades administrativas: registre-os separadamente
somente quando houver fundamento documental identificável. Não declare a existência
de colegiado com base apenas em menção genérica a governança na Cadeia de Valor.

[E] COMPETÊNCIAS, ARTIGOS E NOMENCLATURA
Para cada unidade, informe o artigo e o caput exatamente como aparecem no
Regulamento. Transcreva literalmente os incisos pertinentes, preservando a
numeração romana e o texto. Não invente artigo, inciso, sigla, unidade ou colegiado.
Não apresente síntese como se fosse inciso. Se a relação com o objeto decorrer de
interpretação e não de um inciso expresso, identifique-a como “relação com o
processo (síntese)” e deixe o campo inciso como “Não identificado”.

Compare cuidadosamente as siglas e os nomes usados no objeto/contexto com os
nomes atuais do Regulamento e do Organograma. Não substitua automaticamente uma
unidade citada pelo usuário por outra unidade de nome semelhante. Se houver
possível mudança de nomenclatura (por exemplo, sigla antiga e sigla atual), explique
a correspondência somente se as fontes permitirem; caso contrário, registre a
inconsistência para conferência.

Diferencie claramente: (a) informação expressa na fonte; (b) relação interpretativa
com o processo; e (c) ponto que exige confirmação do auditor. Para cada artigo,
verifique se o número, o caput, o nome da unidade e os incisos pertencem ao mesmo
dispositivo. Não combine competências de artigos diferentes.

[F] RACIOCÍNIO RESUMIDO
Inclua uma justificativa curta sobre os macroprocessos e unidades considerados
e os critérios de seleção. Não exponha raciocínio interno passo a passo.

[G] FORMATO INTERNO
Retorne somente JSON válido com esta estrutura:
{
  "raciocinio_resumido": "texto",
  "unidades": [
    {
      "artigo": "Art. ... ou Não identificado",
      "unidade": "nome da unidade",
      "caput": "caput, se localizado",
      "papel_no_processo": "relação da unidade com o processo",
      "competencias": [
        {
          "inciso": "I ou Não identificado",
          "descricao": "texto da competência",
          "tipo": "transcricao ou sintese"
        }
      ],
      "pontos_para_conferencia": ["dúvidas ou verificações necessárias"],
      "eixo_do_ciclo": "um dos eixos de análise, apenas para controle de cobertura"
    }
  ],
  "colegiados_relacionados": [
    {
      "nome": "nome do colegiado",
      "fundamento": "fundamento encontrado nas fontes"
    }
  ],
  "observacoes": ["limitações ou lacunas documentais"]
}
Não invente dados para preencher campos. Use listas vazias quando necessário.
"""


# ============================================================
# 3. LEITURA E LIMPEZA DOS PDFs
# ============================================================

def limpar_texto(texto: str) -> str:
    """Junta palavras hifenizadas e normaliza espaços extraídos do PDF."""
    texto = texto.replace("\f", "\n")
    texto = re.sub(
        r"(\w)[ \t]*-[ \t]*\n[ \t]*([a-zà-ú])",
        r"\1\2",
        texto,
        flags=re.IGNORECASE,
    )
    texto = re.sub(r"[ \t]+\n", "\n", texto)
    texto = re.sub(r"\n{3,}", "\n\n", texto)
    return texto.strip()


def extrair_texto_pdf(arquivo) -> str:
    """Recebe um arquivo enviado pela interface (UploadedFile ou bytes)."""
    conteudo = arquivo if isinstance(arquivo, bytes) else arquivo.getvalue()
    leitor = PdfReader(io.BytesIO(conteudo))
    texto = "\n".join(pagina.extract_text() or "" for pagina in leitor.pages)
    texto = limpar_texto(texto)

    if len(texto) < 100:
        raise ValueError(
            "Não foi possível extrair texto suficiente deste PDF. "
            "Ele pode ser digitalizado como imagem e precisar de OCR."
        )
    return texto


def carregar_fontes(regulamento, organograma, cadeia) -> dict[str, str]:
    return {
        "regulamento": extrair_texto_pdf(regulamento),
        "organograma": extrair_texto_pdf(organograma),
        "cadeia": extrair_texto_pdf(cadeia),
    }


# ============================================================
# 4. PROMPT DO USUÁRIO: DADOS VARIÁVEIS DA AUDITORIA
# ============================================================

def montar_prompt_usuario(
    fontes: dict[str, str],
    objeto: str,
    objetivo: str,
    contexto: str,
) -> str:
    return f"""
=== DOCUMENTO 1: REGULAMENTO ===
{fontes["regulamento"]}

=== DOCUMENTO 2: ORGANOGRAMA ===
{fontes["organograma"]}

=== DOCUMENTO 3: CADEIA DE VALOR ===
{fontes["cadeia"]}

=== DADOS DA AUDITORIA ===
OBJETO DA AUDITORIA:
{objeto}

OBJETIVO DA AUDITORIA:
{objetivo}

INFORMAÇÕES COMPLEMENTARES SOBRE O PROCESSO:
{contexto or "Não informado pelo usuário."}

=== SOLICITAÇÃO ===
Elabore o tópico Aspecto Organizacional com base nos três documentos e nos dados
fornecidos. Faça uma varredura abrangente de todo o ciclo de contratação, desde a
governança, demanda e planejamento até licitação, orçamento, gestão, fiscalização,
recebimento, liquidação e pagamento. Considere os eixos descritos no prompt do
sistema e não pare nas primeiras unidades encontradas.

Não há quantidade predeterminada de unidades ou artigos. Identifique todas e
somente as unidades que tenham pertinência demonstrável com o objeto e o objetivo.
Examine cada eixo do ciclo como roteiro de busca, sem exigir que todos tenham artigo
ou unidade associados. Um eixo pode ter nenhum, um ou vários dispositivos pertinentes.
Quando não localizar competência expressa ou não conseguir identificar a unidade
participante, registre exatamente qual informação não foi localizada, em quais fontes
foi procurada e qual limitação permanece. Não conclua que a atividade ou unidade
inexiste apenas porque não aparece nos documentos fornecidos.

Verifique especialmente divergências entre siglas/unidades informadas no objeto e
as denominações atuais encontradas nas fontes. Preserve a fidelidade das competências
ao Regulamento e diferencie transcrição literal de síntese interpretativa.
"""


# ============================================================
# 5. VALIDAÇÃO E ANCORAGEM DOCUMENTAL
# ============================================================

def comprimir(texto: str) -> str:
    texto = unicodedata.normalize("NFKC", str(texto))
    texto = re.sub(
        r"\((?:inciso|artigo|caput|parágrafo|paragrafo|alínea|alinea)[^)]*\)",
        " ",
        texto,
        flags=re.IGNORECASE,
    )
    return re.sub(r"[\W_]+", "", texto.lower())


def numero_artigo(valor: str) -> str:
    resultado = re.search(r"(\d+(?:-[A-Za-z])?)", str(valor))
    return resultado.group(1).upper() if resultado else ""


def indexar_artigos(texto_reg: str) -> dict[str, str]:
    plano = re.sub(r"\s+", " ", texto_reg)
    indice = {}
    padrao = (
        r"Art\.?\s*(\d+(?:-[A-Z])?)\s*[.º°]*\s+"
        r"Compete\s+(?:à|ao|aos|às|a|o)\s+([^:.;]{3,200})"
    )
    for m in re.finditer(padrao, plano, flags=re.IGNORECASE):
        indice.setdefault(m.group(1).upper(), m.group(2).strip())
    return indice


def conferir_ancoragem(dados: dict[str, Any], texto_reg: str) -> dict[str, Any]:
    """
    Verificação auxiliar. Não substitui a conferência do auditor.
    Uma competência pode não ser encontrada literalmente por diferenças
    de extração, quebras de linha ou formatação do PDF.
    """
    reg = comprimir(texto_reg)
    indice = indexar_artigos(texto_reg)
    relatorio = []

    for unidade in dados.get("unidades", []):
        artigo = unidade.get("artigo", "")
        numero = numero_artigo(artigo)
        nome_reg = indice.get(numero)
        nome_unidade = unidade.get("unidade", "")

        if not numero:
            status_artigo = "sem_numero_identificavel"
        elif nome_reg is None:
            status_artigo = "artigo_nao_localizado_automaticamente"
        else:
            u = comprimir(nome_unidade)
            r = comprimir(nome_reg)
            status_artigo = (
                "nome_compativel" if u == r or u in r or r in u
                else "conferir_nome_da_unidade"
            )

        competencias = []
        for competencia in unidade.get("competencias", []):
            descricao = competencia.get("descricao", "")
            texto = comprimir(descricao)
            competencias.append({
                "inciso": competencia.get("inciso", ""),
                "ancoragem": (
                    "trecho_localizado" if texto and texto in reg
                    else "conferir_transcricao"
                ),
            })

        relatorio.append({
            "artigo": artigo,
            "unidade": nome_unidade,
            "status_artigo_unidade": status_artigo,
            "competencias": competencias,
        })

    return {"unidades": relatorio}


def validar_resultado(texto: str) -> dict[str, Any]:
    limpo = texto.strip()

    if limpo.startswith("```"):
        linhas = limpo.splitlines()
        if linhas and linhas[0].startswith("```"):
            linhas = linhas[1:]
        if linhas and linhas[-1].strip() == "```":
            linhas = linhas[:-1]
        limpo = "\n".join(linhas).strip()

    try:
        dados = json.loads(limpo)
    except json.JSONDecodeError as erro:
        raise ValueError(f"O Gemini não retornou JSON interno válido: {erro}") from erro

    if not isinstance(dados, dict):
        raise ValueError("A resposta do Gemini não é um objeto estruturado.")

    if not isinstance(dados.get("unidades"), list):
        raise ValueError("A resposta não contém a lista de unidades.")

    campos = ("artigo", "unidade", "papel_no_processo", "competencias")
    for posicao, unidade in enumerate(dados["unidades"], start=1):
        if not isinstance(unidade, dict):
            raise ValueError(f"O item {posicao} da lista de unidades é inválido.")
        faltantes = [campo for campo in campos if campo not in unidade]
        if faltantes:
            raise ValueError(
                f"A unidade {posicao} não contém os campos: {', '.join(faltantes)}"
            )
        if not isinstance(unidade["competencias"], list):
            raise ValueError(f"Competências da unidade {posicao} estão inválidas.")

    dados.setdefault("raciocinio_resumido", "")
    dados.setdefault("colegiados_relacionados", [])
    dados.setdefault("observacoes", [])
    return dados


# ============================================================
# 6. GERAÇÃO COM UMA ÚNICA CONFIGURAÇÃO
# ============================================================

def gerar_aspecto_organizacional(
    objeto: str,
    objetivo: str,
    contexto: str,
    pdf_regulamento,
    pdf_organograma,
    pdf_cadeia,
) -> tuple[dict[str, Any], dict[str, Any]]:
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise RuntimeError(
            "A variável de ambiente GEMINI_API_KEY não foi configurada."
        )

    if not objeto.strip() or not objetivo.strip():
        raise ValueError("Preencha o objeto e o objetivo da auditoria.")

    fontes = carregar_fontes(pdf_regulamento, pdf_organograma, pdf_cadeia)
    cliente = genai.Client(api_key=api_key)

    configuracao = types.GenerateContentConfig(
        system_instruction=PROMPT_SISTEMA,
        response_mime_type="application/json",
        temperature=CONFIG_GEMINI["temperature"],
        top_p=CONFIG_GEMINI["top_p"],
        top_k=CONFIG_GEMINI["top_k"],
        max_output_tokens=CONFIG_GEMINI["max_output_tokens"],
    )

    resposta = cliente.models.generate_content(
        model=MODELO,
        contents=montar_prompt_usuario(fontes, objeto, objetivo, contexto),
        config=configuracao,
    )

    if resposta.candidates:
        motivo = str(getattr(resposta.candidates[0], "finish_reason", ""))
        if "MAX_TOKENS" in motivo:
            raise RuntimeError(
                "A resposta foi interrompida por limite de tokens. "
                "Tente reduzir o tamanho dos documentos."
            )

    if not resposta.text or not resposta.text.strip():
        raise RuntimeError("O Gemini retornou uma resposta vazia.")

    dados = validar_resultado(resposta.text)
    conferencia = conferir_ancoragem(dados, fontes["regulamento"])
    return dados, conferencia


# ============================================================
# 7. RELATÓRIO FINAL EM TEXTO
# ============================================================

def gerar_relatorio_texto(
    objeto: str,
    objetivo: str,
    dados: dict[str, Any],
) -> str:
    partes = [
        "ENTENDIMENTO DO OBJETO",
        "ASPECTO ORGANIZACIONAL",
        "",
        f"Objeto da auditoria: {objeto.strip()}",
        f"Objetivo da auditoria: {objetivo.strip()}",
        "",
    ]

    raciocinio = dados.get("raciocinio_resumido", "").strip()
    if raciocinio:
        partes.extend(["Critério de identificação:", raciocinio, ""])

    for unidade in dados.get("unidades", []):
        partes.append(
            f"{unidade.get('unidade', 'Unidade não identificada')} "
            f"({unidade.get('artigo', 'Artigo não identificado')})"
        )

        caput = unidade.get("caput", "").strip()
        if caput:
            partes.append(caput)

        papel = unidade.get("papel_no_processo", "").strip()
        if papel:
            partes.append(f"Papel no processo: {papel}")

        for competencia in unidade.get("competencias", []):
            inciso = competencia.get("inciso", "Não identificado")
            descricao = competencia.get("descricao", "").strip()
            tipo = competencia.get("tipo", "")
            if descricao:
                if tipo == "sintese":
                    prefixo = "Relação com o processo (síntese)"
                    if inciso and inciso != "Não identificado":
                        prefixo += f" — referência ao inciso {inciso}"
                    prefixo += ": "
                else:
                    prefixo = f"Inciso {inciso}: " if inciso and inciso != "Não identificado" else "Competência (inciso não identificado): "
                partes.append(prefixo + descricao)

        pendencias = unidade.get("pontos_para_conferencia", [])
        if pendencias:
            partes.append("Pontos para conferência:")
            partes.extend(f"- {p}" for p in pendencias)

        partes.append("")

    colegiados = dados.get("colegiados_relacionados", [])
    if colegiados:
        partes.extend(["COLEGIADOS RELACIONADOS", ""])
        for colegiado in colegiados:
            partes.append(colegiado.get("nome", "Colegiado não identificado"))
            fundamento = colegiado.get("fundamento", "")
            if fundamento:
                partes.append(f"Fundamento: {fundamento}")
            partes.append("")

    observacoes = dados.get("observacoes", [])
    if observacoes:
        partes.extend(["OBSERVAÇÕES E LIMITAÇÕES", ""])
        partes.extend(f"- {obs}" for obs in observacoes)

    partes.extend([
        "",
        "Nota: o conteúdo deve ser conferido e validado pelo auditor "
        "antes de sua utilização oficial.",
    ])
    return "\n".join(partes)


def criar_docx(texto: str) -> bytes:
    documento = Document()
    for linha in texto.splitlines():
        if linha == "ENTENDIMENTO DO OBJETO":
            documento.add_heading(linha, level=1)
        elif linha == "ASPECTO ORGANIZACIONAL":
            documento.add_heading(linha, level=2)
        elif linha in ("COLEGIADOS RELACIONADOS", "OBSERVAÇÕES E LIMITAÇÕES"):
            documento.add_heading(linha, level=2)
        elif linha.strip():
            documento.add_paragraph(linha)
        else:
            documento.add_paragraph("")
    saida = io.BytesIO()
    documento.save(saida)
    return saida.getvalue()


# ============================================================
# 8. INTERFACE STREAMLIT — IDENTIDADE VISUAL REFEITA
# ============================================================

st.set_page_config(
    page_title="Núcleo | Aspecto Organizacional",
    page_icon="🏛️",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(r"""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Manrope:wght@500;600;700;800&display=swap');
:root { --ink:#172B3A; --muted:#647887; --teal:#087E82; --teal-dark:#075D63; --paper:#F4F7F6; --line:#DCE6E3; }
html, body, [class*="css"] { font-family:'DM Sans',sans-serif; font-size:18px; }
.stApp { background:var(--paper); color:var(--ink); }
.block-container { max-width:1240px; padding-top:2.2rem; padding-bottom:4rem; }
h1,h2,h3,h4 { font-family:'Manrope',sans-serif !important; color:var(--ink); letter-spacing:-.035em; }
h1 { font-size:2.55rem !important; font-weight:800 !important; }
h2 { font-size:1.65rem !important; font-weight:800 !important; }
h3 { font-size:1.22rem !important; font-weight:700 !important; }
p, label, .stMarkdown, .stCaption { font-size:1.02rem !important; line-height:1.7 !important; }
.stApp, .stApp p, .stApp label, .stApp span, .stApp li { color:var(--ink); }
small, .stCaption { color:var(--muted) !important; }
.hero { background:linear-gradient(120deg,#102F3D 0%,#075D63 72%,#0B8582 100%); color:white; padding:2.2rem 2.4rem; border-radius:24px; margin:0 0 1.6rem 0; box-shadow:0 16px 40px rgba(16,47,61,.14); }
.hero-kicker { color:#BDE7DF; text-transform:uppercase; letter-spacing:.16em; font-size:.78rem; font-weight:700; }
.hero-title { color:white; font-family:'Manrope',sans-serif; font-size:2.35rem; font-weight:800; line-height:1.15; margin:.55rem 0 .65rem; }
.hero-copy { color:#E0F0ED; max-width:760px; font-size:1.05rem; }
.pill { display:inline-block; padding:.35rem .75rem; border:1px solid rgba(255,255,255,.3); border-radius:99px; color:#E8F7F3; font-size:.82rem; margin-top:1rem; }
.section-card { background:white; border:1px solid var(--line); border-radius:20px; padding:1.35rem 1.5rem; margin:1rem 0; box-shadow:0 5px 18px rgba(23,43,58,.035); }
.section-kicker { color:var(--teal); text-transform:uppercase; letter-spacing:.12em; font-size:.75rem; font-weight:800; margin-bottom:.25rem; }
/* Contraste reforçado: campos e área do resultado sempre claros, com texto escuro */
div[data-testid="stTextArea"] textarea,
div[data-testid="stTextInput"] input,
div[data-testid="stSelectbox"] input,
textarea,
input {
  background-color:#FFFFFF !important;
  color:#172B3A !important;
  -webkit-text-fill-color:#172B3A !important;
  caret-color:#087E82 !important;
  font-size:1.08rem !important;
  line-height:1.65 !important;
  border:1px solid #B9CBC7 !important;
  border-radius:12px !important;
}
div[data-testid="stTextArea"] textarea::placeholder,
input::placeholder { color:#687D88 !important; -webkit-text-fill-color:#687D88 !important; opacity:1 !important; }
div[data-testid="stTextArea"] label,
div[data-testid="stTextInput"] label,
div[data-testid="stSelectbox"] label,
div[data-testid="stFileUploader"] label { color:#172B3A !important; font-weight:700 !important; }
/* Área de código/JSON e mensagens auxiliares também não podem ficar com texto azul sobre preto */
div[data-testid="stJson"], div[data-testid="stCode"] { background:#F7FAF9 !important; color:#172B3A !important; }
div[data-testid="stJson"] pre, div[data-testid="stCode"] pre,
div[data-testid="stJson"] code, div[data-testid="stCode"] code,
div[data-testid="stCode"] *, div[data-testid="stJson"] * {
  background:#F7FAF9 !important; color:#172B3A !important;
  -webkit-text-fill-color:#172B3A !important; font-size:1rem !important;
}
.stSelectbox div, .stFileUploader, .stButton button, .stDownloadButton button { font-size:1rem !important; }
.stButton button[kind="primary"], .stFormSubmitButton button[kind="primary"] { background:var(--teal) !important; border:0 !important; border-radius:13px !important; min-height:3.2rem; font-weight:700; }
.stButton button[kind="primary"]:hover, .stFormSubmitButton button[kind="primary"]:hover { background:var(--teal-dark) !important; }
.stDownloadButton button { border-radius:12px !important; min-height:3rem; }
div[data-testid="stExpander"] { background:white; border:1px solid var(--line); border-radius:14px; }
div[data-testid="stMetric"] { background:white; border:1px solid var(--line); border-radius:16px; padding:1rem; }
hr { border-color:var(--line); }
footer {visibility:hidden;}
</style>
<div class="hero">
  <div class="hero-kicker">Assistente de auditoria • TRT</div>
  <div class="hero-title">Aspecto Organizacional</div>
  <div class="hero-copy">Organize as fontes institucionais, gere uma proposta com IA e revise as informações antes de preparar o documento final.</div>
  <div class="pill">Regulamento Geral · Organograma · Cadeia de Valor</div>
</div>
""", unsafe_allow_html=True)

if "dados_ia" not in st.session_state:
    st.session_state.dados_ia = None
if "conferencia" not in st.session_state:
    st.session_state.conferencia = None

st.markdown('<div class="section-card"><div class="section-kicker">Etapa 01</div><h2>Dados da auditoria</h2><p>Informe o contexto que orientará a análise. O objeto e o objetivo podem mudar de uma auditoria para outra.</p></div>', unsafe_allow_html=True)
with st.form("form_auditoria"):
    objeto = st.text_area("Objeto da auditoria", height=130, placeholder="Descreva o objeto que será examinado...")
    objetivo = st.text_area("Objetivo da auditoria", height=110, placeholder="O que a auditoria pretende avaliar?")
    contexto = st.text_area("Contexto complementar (opcional)", height=110, placeholder="Participantes, etapas do processo ou informações já conhecidas.")
    st.markdown('<div class="section-kicker">Etapa 02 · Fontes obrigatórias</div>', unsafe_allow_html=True)
    st.write("Anexe os três documentos institucionais. O Regulamento Geral é a fonte normativa prioritária.")
    col1, col2, col3 = st.columns(3)
    with col1:
        st.markdown("**01 · Regulamento Geral**")
        pdf_regulamento = st.file_uploader("PDF do Regulamento", type=["pdf"], key="regulamento")
    with col2:
        st.markdown("**02 · Organograma**")
        pdf_organograma = st.file_uploader("PDF do Organograma", type=["pdf"], key="organograma")
    with col3:
        st.markdown("**03 · Cadeia de Valor**")
        pdf_cadeia = st.file_uploader("PDF da Cadeia de Valor", type=["pdf"], key="cadeia")
    enviar = st.form_submit_button("✦  Gerar proposta de Aspecto Organizacional", type="primary", use_container_width=True)

if enviar:
    if not objeto.strip() or not objetivo.strip():
        st.error("Preencha o objeto e o objetivo da auditoria.")
    elif not all([pdf_regulamento, pdf_organograma, pdf_cadeia]):
        st.error("Para iniciar, anexe os três documentos institucionais.")
    else:
        try:
            with st.spinner("Lendo as fontes e preparando a proposta..."):
                dados, conferencia = gerar_aspecto_organizacional(
                    objeto=objeto, objetivo=objetivo, contexto=contexto,
                    pdf_regulamento=pdf_regulamento,
                    pdf_organograma=pdf_organograma,
                    pdf_cadeia=pdf_cadeia,
                )
            st.session_state.dados_ia = dados
            st.session_state.conferencia = conferencia
            st.session_state.objeto = objeto
            st.session_state.objetivo = objetivo
            st.success("Proposta gerada. Siga para a revisão das informações.")
        except Exception as erro:
            st.error(f"Não foi possível concluir a análise: {erro}")

if st.session_state.dados_ia is not None:
    st.markdown('<div class="section-card"><div class="section-kicker">Etapa 03</div><h2>Revisão do conteúdo</h2><p>Confira nomes, artigos, competências e relações com o processo. A verificação automática é apenas auxiliar; a validação documental continua sendo humana.</p></div>', unsafe_allow_html=True)
    dados = st.session_state.dados_ia
    unidades = dados.get("unidades", [])
    st.markdown(f"**{len(unidades)} unidades identificadas**")
    st.caption("Não existe quantidade obrigatória de unidades ou artigos. A pertinência documental é o critério de inclusão; confira também as lacunas registradas por eixo.")
    indices_excluir = []
    for i, unidade in enumerate(unidades):
        nome = unidade.get("unidade", f"Unidade {i + 1}")
        with st.expander(f"{i + 1:02d}  ·  {nome}", expanded=False):
            unidade["unidade"] = st.text_input("Nome da unidade", value=unidade.get("unidade", ""), key=f"unidade_nome_{i}")
            unidade["artigo"] = st.text_input("Artigo do Regulamento", value=unidade.get("artigo", ""), key=f"unidade_artigo_{i}")
            unidade["caput"] = st.text_input("Caput", value=unidade.get("caput", ""), key=f"unidade_caput_{i}")
            unidade["papel_no_processo"] = st.text_area("Papel no processo", value=unidade.get("papel_no_processo", ""), key=f"unidade_papel_{i}")
            novas_competencias = []
            for j, competencia in enumerate(unidade.get("competencias", [])):
                st.markdown(f"**Competência {j + 1}**")
                c1, c2 = st.columns([1, 4])
                with c1:
                    inciso = st.text_input("Inciso", value=competencia.get("inciso", ""), key=f"inciso_{i}_{j}")
                with c2:
                    descricao = st.text_area("Descrição", value=competencia.get("descricao", ""), key=f"descricao_{i}_{j}")
                tipo = st.selectbox("Natureza", ["transcricao", "sintese"], index=0 if competencia.get("tipo", "transcricao") == "transcricao" else 1, key=f"tipo_{i}_{j}")
                novas_competencias.append({"inciso": inciso, "descricao": descricao, "tipo": tipo})
            if st.button("+ Adicionar competência", key=f"add_comp_{i}"):
                novas_competencias.append({"inciso": "", "descricao": "", "tipo": "transcricao"})
            unidade["competencias"] = novas_competencias
            unidade["pontos_para_conferencia"] = st.text_area("Pontos para conferir (um por linha)", value="\n".join(unidade.get("pontos_para_conferencia", [])), key=f"pendencias_{i}").splitlines()
            if st.checkbox("Marcar unidade para exclusão", key=f"excluir_{i}"):
                indices_excluir.append(i)
    col_del, col_add = st.columns(2)
    with col_del:
        if st.button("Aplicar exclusões", use_container_width=True):
            st.session_state.dados_ia["unidades"] = [item for i, item in enumerate(unidades) if i not in indices_excluir]
            st.rerun()
    with col_add:
        st.caption("Você também pode incluir uma unidade que não tenha sido identificada pela IA.")
    with st.expander("+ Adicionar unidade manualmente"):
        with st.form("form_nova_unidade"):
            novo_nome = st.text_input("Nome da unidade")
            novo_artigo = st.text_input("Artigo")
            novo_caput = st.text_input("Caput")
            novo_papel = st.text_area("Papel no processo")
            novo_inciso = st.text_input("Inciso")
            nova_descricao = st.text_area("Competência / descrição")
            adicionar = st.form_submit_button("Adicionar à revisão")
        if adicionar:
            if not novo_nome.strip():
                st.warning("Informe o nome da unidade.")
            else:
                st.session_state.dados_ia["unidades"].append({
                    "artigo": novo_artigo or "Não informado", "unidade": novo_nome,
                    "caput": novo_caput, "papel_no_processo": novo_papel,
                    "competencias": [{"inciso": novo_inciso or "Não informado", "descricao": nova_descricao, "tipo": "transcricao"}] if nova_descricao.strip() else [],
                    "pontos_para_conferencia": ["Unidade incluída manualmente; conferir fundamento documental."],
                })
                st.rerun()

    with st.expander("Colegiados relacionados"):
        colegiados_texto = st.text_area("Um por linha: nome | fundamento", value="\n".join(f"{c.get('nome', '')} | {c.get('fundamento', '')}" for c in dados.get("colegiados_relacionados", [])), key="colegiados_editados")
        dados["colegiados_relacionados"] = []
        for linha in colegiados_texto.splitlines():
            if linha.strip():
                pedacos = linha.split("|", 1)
                dados["colegiados_relacionados"].append({"nome": pedacos[0].strip(), "fundamento": pedacos[1].strip() if len(pedacos) > 1 else ""})
    dados["observacoes"] = st.text_area("Observações e limitações", value="\n".join(dados.get("observacoes", [])), key="observacoes_editadas").splitlines()
    st.session_state.dados_ia = dados

    with st.expander("Verificação automática de ancoragem"):
        st.warning("Resultado auxiliar: a localização automática de um trecho não comprova, por si só, sua correção. Confira o Regulamento original.")
        st.json(st.session_state.conferencia)

    st.markdown('<div class="section-card"><div class="section-kicker">Etapa 04</div><h2>Documento final</h2><p>O texto abaixo reúne a proposta revisada e pode ser exportado para edição ou utilização no Entendimento do Objeto.</p></div>', unsafe_allow_html=True)
    texto_final = gerar_relatorio_texto(st.session_state.get("objeto", ""), st.session_state.get("objetivo", ""), st.session_state.dados_ia)
    st.text_area("Aspecto Organizacional revisado", value=texto_final, height=620, help="Área de leitura com fundo claro e texto escuro. Revise o conteúdo antes de exportar.")
    col_txt, col_docx = st.columns(2)
    with col_txt:
        st.download_button("↓  Baixar em TXT", data=texto_final.encode("utf-8"), file_name="aspecto_organizacional.txt", mime="text/plain", use_container_width=True)
    with col_docx:
        st.download_button("↓  Baixar em Word", data=criar_docx(texto_final), file_name="aspecto_organizacional.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)

st.markdown("<div style='text-align:center;color:#71838D;font-size:.82rem;padding:2rem 0 0'>Ferramenta de apoio à elaboração do Aspecto Organizacional · Revisão humana necessária</div>", unsafe_allow_html=True)
