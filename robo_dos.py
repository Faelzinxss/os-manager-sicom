"""
ROBÔ-DOS — Baixa de OS no SICOM (COPASA) pelo emulador pw3270.

ETAPA 1 (este arquivo): ENTRADA NO APP.
  - conecta na janela do pw3270
  - lê a tela e identifica em qual programa do SICOM está (código SCxxxxxx)
  - navega pelos menus até a tela de baixa SC143410 (comando 4341)
  - ajusta a unidade quando preciso (PF9)
  - abre cada OS da planilha, lê os dados que o SICOM carregou e DESISTE (PF11)

Nada é gravado no SICOM nesta etapa: o robô nunca aperta PF5.
As telas seguintes (SC143401, SC143406, SC143403) entram na etapa 2.

Uso:
  python "ROBÔ-DOS.py" --autoteste        testa a leitura de tela sem tocar no SICOM
  python "ROBÔ-DOS.py" --diagnostico      conecta, lê a tela atual e mostra o que entendeu
  python "ROBÔ-DOS.py" --extrair GRBN     lê a lista SC143470 e gera o lote_os.xlsx
  python "ROBÔ-DOS.py" --preparar         adiciona as colunas da conferência da equipe
  python "ROBÔ-DOS.py" --baixar           ETAPA 2 em SIMULAÇÃO (nada é gravado)
  python "ROBÔ-DOS.py" --baixar --gravar  ETAPA 2 baixa REAL (dá o PF5 final)
  python "ROBÔ-DOS.py"                     percorre a planilha (abre e desiste de cada OS)

Antes de rodar: deixe o pw3270 conectado e logado no SICOM, em qualquer tela
de menu de "Atendimento e Servicos" (4, 4.3, 4.3.4) ou já na tela de baixa.
"""

import os
import re
import sys
import json
import time
import subprocess
from datetime import datetime

# ----------------------------------------------------------------------------
# CONFIGURAÇÃO
# ----------------------------------------------------------------------------
ARQUIVO_CARGA = "lote_os.xlsx"         # colunas: NUMERO_OS, UNIDADE_OS (opcional), STATUS_ROBO
PASTA_PRINTS = "prints_erros_sicom"
TITULO_JANELA = r"(?i)pw3270(?!\.exe).*"   # casa "pw3270 - 10.1.1.20:23", "PW3270 ...", etc.; ignora as ocultas "pw3270.exe"
UNIDADE_PADRAO = "GRBN"                # usada quando a linha não traz UNIDADE_OS

PAUSA_TECLA = 0.25                     # intervalo entre teclas (VPN lenta)
TIMEOUT_TELA = 12.0                    # segundos esperando a tela mudar
MAX_ERROS_SEGUIDOS = 3                 # disjuntor: para o lote (possível queda de VPN)

# Como o robô lê a tela do pw3270:
#   "ocr"       -> foto da janela + OCR do Windows (read_terminal.ps1). Não depende
#                  da área de transferência nem sofre com 32/64-bit. É o método do
#                  OSManager. Precisa do pacote de idioma de OCR instalado no Windows.
#   "clipboard" -> Ctrl+A/Ctrl+C (reserva). Use se o OCR não estiver disponível.
# Com "ocr", se a leitura falhar, cai automaticamente para o clipboard.
METODO_LEITURA = "ocr"
SCRIPT_LEITURA = "read_terminal.ps1"   # copie esse arquivo (do OSManager) para esta pasta

# Atalhos do pw3270 para copiar a tela inteira (método "clipboard"). Se o
# --diagnostico vier vazio, confira em Editar > Selecionar tudo / Copiar.
ATALHO_SELECIONAR_TUDO = ("ctrl", "a")
ATALHO_COPIAR = ("ctrl", "c")

# Tamanho dos campos (o robô preenche o campo inteiro para sobrescrever o que havia)
TAM_UNIDADE = 12
TAM_NUMERO_OS = 14

# ----------------------------------------------------------------------------
# TELAS E MENSAGENS DO SICOM (ver MAPEAMENTO_BAIXA_OS.md)
# ----------------------------------------------------------------------------
TELA_BAIXA = "SC143410"                # Baixa de Servicos (4.3.4.1.0)
TELA_LISTA = "SC143470"                # Baixa de Servicos Diversos / lista pre-baixa
TELA_PRINCIPAL = "SC100000"            # menu principal: PF3 aqui sairia do SICOM

# Atalho de comando confirmado na reuniao (MAPEAMENTO sec. 9.1): digitar 4341
# leva direto a SC143410. O campo da linha "Comando:" aceita o caminho empilhado.
COMANDO_BAIXA = "4341"
COMANDO_LISTA = "4347"                 # pre-baixa: abre o pop-up de filtro SC14347A
POPUP_FILTRO = "SC14347A"              # pop-up Unidade + Tipo Servico
TIPO_SERVICO = "199"                   # servico 1990100 (PDC REVISAO CADASTRO)
MAX_PAGINAS_LISTA = 300                # trava de seguranca na paginacao da lista
ARQUIVO_LISTA = "lote_os.xlsx"         # saida da extracao (vira a carga do lote)

# Navegação pelo campo "Opcao" (onde o cursor nasce em cada menu), a partir do
# menu principal SISTEMA INTEGRADO COMERCIAL (SC100000). Sequência FIXA, porque
# o OCR não lê o código da tela de forma confiável (SC100000 vira "SEI00000").
# 4 Atendimento -> 3 Gerenciamento -> 4 Baixa Geral -> 1 Baixa / 7 Pré-baixa.
SEQ_BAIXA = ["4", "3", "4", "1"]
SEQ_LISTA = ["4", "3", "4", "7"]

MSG_JA_BAIXADA = "JA FOI BAIXADO"
MSG_UNIDADE_ERRADA = "NAO PERTENCE A ESTA UNIDADE"
MSG_SEM_UNIDADE = "UNIDADES PARTICIPANTES DO SIGOS"
MSG_PF_INCORRETA = "INCORRETA"
MSG_SUCESSO = "BAIXADAS COM SUCESSO"
MSG_ULTIMA = "ULTIMA TELA"             # PF8 na última página da lista

# Etapa 2 — telas de preenchimento/baixa (MAPEAMENTO seção 2)
TELA_PERGUNTAS = "SC143401"            # Informacoes Complementares (4 páginas)
TELA_CADASTRO1 = "SC143406"            # Atualizacao Cadastro Comercial (economias)
TELA_CADASTRO2 = "SC143403"            # Atualizacao Cadastro Comercial (lacres) — PONTO SEM VOLTA
POPUP_ECON = "SC41ECON"                # pop-up Confirma Cat/Econ (aparece às vezes)
MSG_CONF_PF5 = "USANDO <PF5>"          # "Confirme a inclusao usando <PF5>"
MSG_OBRIGATORIO = "PREENCHIMENTO OBRIGATORIO"
MSG_INTERROMPIDA = "INTERROMPIDA"      # saiu sem confirmar (PF3/PF11)


# ----------------------------------------------------------------------------
# LEITURA DE TELA (funções puras: não tocam no teclado, dá para testar offline)
# ----------------------------------------------------------------------------
def codigo_tela(texto: str) -> str:
    """Devolve o código do programa (ex. 'SC143410') onde ele aparecer, ou ''.
    Procura na tela inteira e corrige confusões comuns do OCR (O->0, I/L->1)
    nos 6 caracteres do código, que na prática são todos dígitos."""
    m = re.search(r"\bSC[0-9A-Z]{6}\b", texto)
    if not m:
        return ""
    corpo = m.group(0)[2:].translate(str.maketrans("OILSBZ", "011582"))
    return "SC" + corpo


def parece_sicom(texto: str) -> bool:
    """A tela é do SICOM (tem a linha de comando ou o cabeçalho COPASA)?"""
    t = texto.upper()
    return "COMANDO" in t or "COPASA" in t


def parece_lista(texto: str) -> bool:
    """A tela parece a lista de pré-baixa SC143470 (mesmo com OCR impreciso)?"""
    if codigo_tela(texto) == "SC143470":
        return True
    t = texto.upper()
    marcas = sum(m in t for m in ("QTDE", "TIPO SERVICO", "NUMERO OS", "BX", "O.S"))
    return marcas >= 2 or bool(os_da_lista(texto))


def parece_baixa(texto: str) -> bool:
    """A tela parece a de baixa SC143410 (tem o campo 'Numero OS')?"""
    if codigo_tela(texto) == "SC143410":
        return True
    return "NUMERO OS" in texto.upper()


def parece_popup_filtro(texto: str) -> bool:
    """Pop-up que pede Unidade (+ Tipo Servico) após o comando 4347."""
    alto = texto.upper()
    return (POPUP_FILTRO in texto or "TIPO SERVICO" in alto
            or "UNIDADE CORRETA" in alto or "INFORME A UNIDADE" in alto)


def comando_rejeitado(texto: str) -> bool:
    alto = texto.upper()
    return "INVALID" in alto or "INCORRET" in alto or "NAO EXISTE" in alto


def _tem_campo_unidade(texto: str) -> bool:
    """A tela de menu tem um campo 'Unidade:' a preencher (SC143000/SC143400)?"""
    return bool(re.search(r"UNIDADE\s*[:_]", texto, re.I))


def navegar_menu(term, sequencia, unidade: str, chegou) -> str:
    """Desce os menus pelo campo 'Opcao', preenchendo 'Unidade' quando a tela pede.
    Começa no menu principal SISTEMA INTEGRADO COMERCIAL (SC100000)."""
    texto = term.ler()
    if not parece_sicom(texto):
        raise ErroTerminal(
            "A tela não parece do SICOM. Pare no menu SISTEMA INTEGRADO COMERCIAL "
            "e tente de novo.\nTexto lido:\n" + texto[:300]
        )
    for opcao in sequencia:
        if chegou(texto):
            return texto
        anterior = texto
        if _tem_campo_unidade(texto) and not chegou(texto):
            term.digitar(unidade.upper())     # cursor nasce no campo Unidade
            term.tecla("tab")                 # vai para o campo Opcao
        term.digitar(opcao)
        term.tecla("enter")
        texto = term.aguardar_mudanca(anterior)
    return texto


def mensagem_tela(texto: str) -> str:
    """Mensagem do sistema: fica na linha acima do cabeçalho 'COPASA-MG'."""
    partes = []
    for linha in texto.splitlines():
        if "COPASA-MG" in linha:
            break
        if linha.strip():
            partes.append(linha.strip())
    return " ".join(partes)


def _campo(texto: str, padrao: str) -> str:
    m = re.search(padrao, texto, flags=re.IGNORECASE)
    return m.group(1).strip(" _") if m else ""


def ler_dados_baixa(texto: str) -> dict:
    """Extrai o que o SICOM carregou na SC143410 depois de informar a OS."""
    dia_mes_ano = _campo(texto, r"Data Situacao\s*:\s*([\d_]{1,2}\s*/\s*[\d_]{1,2}\s*/\s*[\d_]{2,4})")
    hora = _campo(texto, r"Hora Atendimento\s*:\s*([\d_]{1,2}\s*:\s*[\d_]{2})")
    return {
        "UNIDADE_TELA": _campo(texto, r"Unidade:\s*([A-Z0-9]+)"),
        "NUMERO_OS_TELA": _campo(texto, r"Numero OS:\s*_*(\d+)"),
        "ENDERECO": _campo(texto, r"Endereco\s*:[ \t]*([^\r\n]*)"),
        "COD_SERVICO": _campo(texto, r"Cod\.Ser\.OS\s*:\s*(\d{7})"),
        "DESC_SERVICO": _campo(texto, r"Cod\.Ser\.OS\s*:\s*\d{7}[ \t]+([^\r\n]*)"),
        "SITUACAO": _campo(texto, r"Situacao\s*:\s*([A-Z])\b"),
        "DATA_SITUACAO": re.sub(r"\s+", "", dia_mes_ano).replace("_", ""),
        "HORA_ATENDIMENTO": re.sub(r"\s+", "", hora).replace("_", ""),
        "EQUIPE": _campo(texto, r"Codigo Equipe:\s*([A-Z0-9\-]+)"),
        "OBS": _campo(texto, r"Obs:\s*(.*?)\s*Result\. Reclamacao"),
    }


def os_carregada(texto: str) -> bool:
    """A OS abriu para baixa quando o SICOM preenche o código do serviço da OS."""
    return bool(re.search(r"Cod\.Ser\.OS\s*:\s*\d{7}", texto))


def normalizar_os(valor: str) -> str:
    """'127894271901' ou '00127894271901' -> 14 dígitos com zeros à esquerda."""
    digitos = re.sub(r"\D", "", str(valor))
    return digitos.zfill(TAM_NUMERO_OS) if digitos else ""


def os_da_lista(texto: str) -> list[str]:
    """Extrai os números de OS de uma página da lista SC143470.

    Heurística: na lista cada OS aparece como uma sequência longa de dígitos
    (12 a 14). Datas vêm com '/' e horas com ':', então não entram. Cada número
    é normalizado para 14 dígitos e a ordem de aparição é preservada, sem repetir.
    ATENÇÃO: confirme o layout real com --diagnostico na tela SC143470 antes de
    confiar; se a lista mostrar a OS noutro formato, ajuste o padrão abaixo.
    """
    achados = []
    for bruto in re.findall(r"(?<!\d)\d{12,14}(?!\d)", texto):
        num = normalizar_os(bruto)
        if num and num not in achados:
            achados.append(num)
    return achados


# ----------------------------------------------------------------------------
# ETAPA 2 — regras de correção e decisão (funções puras, testáveis offline)
# ----------------------------------------------------------------------------
# Campos que a equipe pode corrigir na planilha. Para cada um:
#   codigo  -> rótulo do campo no SIGOS/SICOM (ver MAPEAMENTO seção 6 e o guia 199_x.xlsx)
#   tela    -> em qual tela o valor é digitado (perguntas, cadastro1 ou cadastro2)
# Gera as colunas <codigo>_SICOM (o robô preenche) e <codigo>_CORRIGIDO (a equipe preenche).
CAMPOS_CORRIGIVEIS = [
    ("577", "Data de nascimento",        TELA_PERGUNTAS),
    ("80",  "Nome do cliente",           TELA_PERGUNTAS),
    ("924", "Telefone celular",          TELA_PERGUNTAS),
    ("569", "Ramo de atividade",         TELA_PERGUNTAS),
    ("42",  "Lacre do hidrometro",       TELA_PERGUNTAS),
    ("391", "Virada leitura (dig.pretos)", TELA_PERGUNTAS),  # varia: 4 ou 5, confere na foto
    ("998", "Suspeita irregularidade",   TELA_PERGUNTAS),
    ("999", "Imovel esgota rede",        TELA_PERGUNTAS),
    ("710", "Lacre cx policarbonato",    TELA_CADASTRO2),
    ("715", "Lacre virola",              TELA_CADASTRO2),
    ("AGUA_RES", "Economia agua Res",    TELA_CADASTRO1),
    ("ESG_RES",  "Economia esgoto Res",  TELA_CADASTRO1),
]
CODIGOS_CAMPOS = [c for c, _, _ in CAMPOS_CORRIGIVEIS]
TELA_DO_CAMPO = {c: tela for c, _, tela in CAMPOS_CORRIGIVEIS}


def corrigir_data_nascimento(valor: str, data_execucao: str = "") -> str:
    """577: SICOM não aceita hífen. 'AAAA-MM-DD' -> 'DDMMAAAA'. Data absurda
    (igual à da execução) -> apaga. (MAPEAMENTO 9.2)"""
    digitos = re.sub(r"\D", "", valor or "")
    if len(digitos) != 8:
        return ""                                  # sem data válida: apaga
    if "-" in (valor or ""):                        # veio AAAA-MM-DD
        ano, mes, dia = digitos[:4], digitos[4:6], digitos[6:8]
        data = dia + mes + ano
    else:
        data = digitos                              # já DDMMAAAA
    exec_dig = re.sub(r"\D", "", data_execucao or "")
    if exec_dig and data == exec_dig:               # nascimento = dia da execução: absurdo
        return ""
    return data


def corrigir_telefone(valor: str) -> str:
    """924: celular tem de ter 9 dígitos; fora disso apaga. (MAPEAMENTO 9.2)"""
    digitos = re.sub(r"\D", "", valor or "")
    return digitos if len(digitos) == 9 else ""


def corrigir_lacre(valor: str, tamanho_esperado: int = 0) -> str:
    """42/710/715: normaliza o lacre. Vira 'NA' quando é vazio, só zeros, muito
    curto, ou texto do agente tipo 'sem hd'/'nao tem virola'/'nao'. Lacre real
    (token alfanumérico) é mantido. Virola nova tem 7 números. (MAPEAMENTO 9.2)"""
    bruto = str(valor or "").strip().upper()
    if bruto in ("", "NA"):
        return "NA"
    # frases/negativas do agente ("sem hd", "nao tem lacre", "nao") -> NA
    if " " in bruto or any(p in bruto for p in ("NAO", "NÃO", "SEM", "TEM")):
        return "NA"
    token = bruto.replace("-", "")
    if token.isdigit() and set(token) <= {"0"}:
        return "NA"                                 # só zeros
    if len(token) < 5:
        return "NA"                                 # curto demais p/ ser lacre
    if tamanho_esperado and token.isdigit() and len(token) != tamanho_esperado:
        return "NA"                                 # fora do tamanho do lacre novo
    return token


def corrigir_lacre_virola(valor: str) -> str:
    """715: o lacre de virola NOVO tem 7 números (ex. '2067178'). Fora disso
    (ex. '09', ou o lacre antigo sem número) vira NA. (MAPEAMENTO 9.2)"""
    return corrigir_lacre(valor, tamanho_esperado=7)


def validar_digitos_pretos(valor: str) -> str:
    """391 'virada de leitura': quantidade de dígitos pretos do hidrômetro.
    Costuma ser 4, mas há hidrômetros com 5 (visto na reunião: 00537). Por isso
    NÃO se fixa em 4 — confere na foto. Aqui só normaliza o número informado."""
    dig = re.sub(r"\D", "", valor or "")
    return dig or ""


def diff_correcoes(linha: dict) -> list[tuple]:
    """Compara <codigo>_SICOM com <codigo>_CORRIGIDO. Devolve as mudanças a aplicar:
    [(codigo, tela, de, para), ...]. Só entra o que a equipe preencheu e que mudou."""
    mudancas = []
    for codigo in CODIGOS_CAMPOS:
        de = str(linha.get(f"{codigo}_SICOM", "") or "").strip()
        para = str(linha.get(f"{codigo}_CORRIGIDO", "") or "").strip()
        if para and para != de:
            mudancas.append((codigo, TELA_DO_CAMPO[codigo], de, para))
    return mudancas


# Campo do robô -> trecho do cabeçalho no export do "Extrator SIGOS".
MAPA_SIGOS = {
    "80":  "NOME DO CLIENTE",
    "577": "DATA DE NASCIMENTO",
    "569": "RAMO DE ATIVIDADE",
    "42":  "LACRE DO HIDROMETRO",
    "391": "DIGITOS/PONTEIROS",
    "710": "LACRE DA CX POLICARBONATO",
    "715": "NUMERO DO LACRE VIROLA",
    "998": "SUSPEITA DE IRREGULARIDADES",
    "999": "IMOVEL ESGOTA REDE",
    "924": "TELEFONE CELULAR",
}


def _codigo_tabelado(valor: str) -> str:
    """'07-NORMAL' -> '07'; '01-SIM' -> '01'; outros ficam como estão."""
    v = str(valor or "").strip()
    m = re.match(r"^(\d{1,2})\s*-", v)
    return m.group(1) if m else v


def _os_executada(status: str) -> bool:
    return "EXECUTADA" in str(status or "").upper()


def juntar_sigos(lote_path: str, sigos_path: str) -> dict:
    """Junta o export do SIGOS ao lote_os.xlsx: preenche <campo>_SICOM com os
    dados de cada OS, sugere <campo>_CORRIGIDO pela crítica automática e marca
    pendências em REVISAO_MANUAL. Devolve estatísticas."""
    import pandas as pd

    lote = pd.read_excel(lote_path, dtype=str, keep_default_na=False).fillna("")
    sig = pd.read_excel(sigos_path, sheet_name=0, dtype=str, keep_default_na=False).fillna("")

    def achar(trecho):
        for c in sig.columns:
            if trecho.upper() in str(c).upper():
                return c
        return None

    col_os, col_st = achar("Número da OS") or achar("Numero da OS"), achar("Status")
    col_mat, col_ddd = achar("Matrícula") or achar("Matricula"), achar("DDD CELULAR")
    col_exec = achar("Fim Execução") or achar("Fim Execucao")
    cols = {c: achar(h) for c, h in MAPA_SIGOS.items()}
    sig["_osn"] = sig[col_os].map(normalizar_os)
    por_os = {r["_osn"]: r for _, r in sig.iterrows()}

    # garante as colunas de conferência
    extras = ["STATUS_SIGOS", "MATRICULA", "CRITICA"]
    for coluna in COLUNAS_BAIXA + COLUNAS_CONTROLE + extras + CODIGOS_CAMPOS_COLS():
        if coluna not in lote.columns:
            lote[coluna] = ""

    achadas = exec_ok = com_critica = revisao = 0
    for i, row in lote.iterrows():
        osn = normalizar_os(row["NUMERO_OS"])
        s = por_os.get(osn)
        if s is None:
            lote.at[i, "CRITICA"] = "OS não encontrada no export SIGOS deste período"
            continue
        achadas += 1
        status = str(s[col_st]) if col_st else ""
        lote.at[i, "STATUS_SIGOS"] = status
        if col_mat:
            lote.at[i, "MATRICULA"] = str(s[col_mat])

        # preenche _SICOM (924 = só o número do celular; o DDD é outro campo)
        for code, c in cols.items():
            if not c:
                continue
            if code in ("998", "999"):
                val = _codigo_tabelado(s[c])
            else:
                val = str(s[c]).strip()
            lote.at[i, f"{code}_SICOM"] = val

        # crítica automática: só para OS executadas, e só nas regras mecânicas.
        d = lote.loc[i]
        notas = []
        if _os_executada(status):
            data_exec = (str(s[col_exec]).split()[0] if col_exec and str(s[col_exec]).strip() else "")
            sugestao = {
                "577": corrigir_data_nascimento(d["577_SICOM"], data_exec),
                "924": corrigir_telefone(d["924_SICOM"]),
                "42":  corrigir_lacre(d["42_SICOM"]),
                "710": corrigir_lacre(d["710_SICOM"]),
                "715": corrigir_lacre_virola(d["715_SICOM"]),
            }
            ramo = str(d["569_SICOM"]).upper()
            if any(p in ramo for p in ("RESIDENC", "AUTONOMO", "AUTÔNOMO", "INFORMAD")):
                sugestao["569"] = ""                 # não é ramo válido: apagar
            for code, v in sugestao.items():
                de = str(d[f"{code}_SICOM"]).strip()
                if v != de:
                    lote.at[i, f"{code}_CORRIGIDO"] = v
                    notas.append(f"{code}:{de or '∅'}>{v or '∅'}")

        # pendências -> revisão manual
        motivo = ""
        if not _os_executada(status):
            motivo = f"OS não executada no SIGOS ({status})"
        elif str(d["998_SICOM"]).strip() not in ("", "01", "NA"):
            motivo = f"Suspeita de irregularidade (998={d['998_SICOM']})"
        if motivo:
            lote.at[i, "REVISAO_MANUAL"] = motivo
            revisao += 1
        elif _os_executada(status):
            exec_ok += 1
        lote.at[i, "CRITICA"] = "; ".join(notas) if notas else "sem correções mecânicas"
        if notas:
            com_critica += 1

    lote.to_excel(lote_path, index=False)
    return {"total": len(lote), "achadas": achadas, "executadas_ok": exec_ok,
            "com_critica": com_critica, "revisao": revisao,
            "sem_match": len(lote) - achadas}


def planejar_baixa(linha: dict) -> tuple[str, str, list]:
    """Decide o que fazer com uma OS. Devolve (acao, motivo, mudancas).
    acao: BAIXAR | REVISAO_MANUAL | PULAR.
    Pendências (MAPEAMENTO 9.5 e 10) nunca são baixadas automaticamente."""
    motivo_revisao = str(linha.get("REVISAO_MANUAL", "") or "").strip()
    if motivo_revisao:
        return "REVISAO_MANUAL", motivo_revisao, []

    # Economia social: não apagar/alterar sem liberação (pendência 9.5.1)
    if str(linha.get("ECON_SOCIAL", "") or "").strip().upper() in ("S", "SIM", "1"):
        return "REVISAO_MANUAL", "Imóvel com economia social (pendência 9.5)", []

    # Irregularidade: 998 diferente de '01' (Não se aplica) exige desdobramento
    cod_998 = str(linha.get("998_CORRIGIDO", "") or linha.get("998_SICOM", "") or "").strip()
    if cod_998 and cod_998 not in ("01", "NA", ""):
        return "REVISAO_MANUAL", f"Suspeita de irregularidade (998={cod_998})", []

    if str(linha.get("APROVADO", "") or "").strip().upper() not in ("S", "SIM", "1"):
        return "PULAR", "OS ainda não aprovada pela equipe", []

    return "BAIXAR", "", diff_correcoes(linha)


# ----------------------------------------------------------------------------
# TERMINAL (tudo que mexe na janela do pw3270 fica aqui)
# ----------------------------------------------------------------------------
class ErroTerminal(Exception):
    pass


class Terminal:
    def __init__(self):
        import pyautogui
        import pyperclip
        from pywinauto import Application

        self.gui = pyautogui
        self.clip = pyperclip
        self.gui.FAILSAFE = True          # mouse no canto superior esquerdo aborta
        self.gui.PAUSE = PAUSA_TECLA
        try:
            app = Application(backend="win32").connect(title_re=TITULO_JANELA, timeout=5)
        except Exception as erro:
            raise ErroTerminal(
                "Não encontrei a janela do pw3270. Abra o emulador e faça o login no "
                "SICOM antes de conectar. Se ele já estiver aberto, veja o texto exato "
                "da barra de título da janela e ajuste TITULO_JANELA no ROBÔ-DOS.py."
            ) from erro
        self.janela = app.window(title_re=TITULO_JANELA)
        try:
            self.hwnd = int(self.janela.handle)
        except Exception:
            self.hwnd = 0
        self.ultimo_metodo = ""           # "ocr (janela visivel)" / "clipboard"

    def foco(self):
        self.janela.set_focus()
        time.sleep(0.15)

    def ler(self) -> str:
        """Lê a tela e devolve o texto. Usa OCR (read_terminal.ps1) quando
        configurado e disponível; senão, ou se o OCR falhar, usa o clipboard."""
        if METODO_LEITURA == "ocr" and self.hwnd and os.path.exists(SCRIPT_LEITURA):
            try:
                return self._ler_ocr()
            except Exception as erro:
                self.ultimo_metodo = f"clipboard (OCR falhou: {erro})"
        return self._ler_clipboard()

    def _ler_ocr(self) -> str:
        """Chama o read_terminal.ps1: foto da janela do pw3270 + OCR do Windows."""
        self.foco()                       # OCR da janela visível precisa dela à frente
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
             "-File", SCRIPT_LEITURA, "-WindowHandle", str(self.hwnd)],
            capture_output=True, text=True, timeout=30,
        )
        saida = (proc.stdout or "").strip()
        if not saida:
            raise ErroTerminal((proc.stderr or "sem saída do read_terminal").strip()[:200])
        dados = json.loads(saida)
        self.ultimo_metodo = "ocr (" + dados.get("method", "?") + ")"
        return dados.get("text", "") or ""

    def _ler_clipboard(self) -> str:
        """Reserva: copia a tela inteira via Ctrl+A/Ctrl+C."""
        self.foco()
        self.clip.copy("")
        self.gui.hotkey(*ATALHO_SELECIONAR_TUDO)
        time.sleep(0.1)
        self.gui.hotkey(*ATALHO_COPIAR)
        time.sleep(0.2)
        if not self.ultimo_metodo.startswith("clipboard"):
            self.ultimo_metodo = "clipboard"
        return self.clip.paste() or ""

    def tecla(self, nome: str):
        """Enter, PF1..PF12 (F1..F12 no teclado), Tab."""
        self.foco()
        nome = nome.lower()
        self.gui.press("f" + nome[2:] if nome.startswith("pf") else nome)

    def digitar(self, texto: str):
        self.foco()
        self.gui.write(texto, interval=0.03)

    def aguardar(self, condicao, timeout: float = TIMEOUT_TELA) -> tuple[bool, str]:
        """Relê a tela até condicao(texto) ser verdadeira. Devolve (ok, último texto)."""
        fim = time.time() + timeout
        texto = ""
        while time.time() < fim:
            texto = self.ler()
            if texto.strip() and condicao(texto):
                return True, texto
            time.sleep(0.5)
        return False, texto

    def aguardar_mudanca(self, anterior: str, timeout: float = TIMEOUT_TELA) -> str:
        _, texto = self.aguardar(lambda t: t != anterior, timeout)
        return texto

    def print_erro(self, rotulo: str) -> str:
        os.makedirs(PASTA_PRINTS, exist_ok=True)
        caminho = os.path.join(PASTA_PRINTS, f"erro_{rotulo}_{datetime.now():%Y%m%d_%H%M%S}.png")
        self.gui.screenshot(caminho)
        return caminho


# ----------------------------------------------------------------------------
# ENTRADA NO APP
# ----------------------------------------------------------------------------
def ir_para_tela_de_baixa(term: Terminal, unidade: str = UNIDADE_PADRAO) -> str:
    """Leva o terminal até a SC143410, de onde quer que ele esteja nos menus do SICOM."""
    texto = term.ler()
    if not texto.strip():
        raise ErroTerminal(
            "A leitura da tela veio vazia. Rode --diagnostico: se o método for OCR, "
            "confira o pacote de idioma do Windows; se for clipboard, os atalhos do pw3270."
        )
    # NÃO navega menus (pouco confiável às cegas). O operador abre a tela de baixa
    # (comando 4341 + unidade). O robô só confere que está nela.
    if parece_baixa(texto):
        if os_carregada(texto):              # sobrou uma OS aberta de execução anterior
            texto = desistir_da_os(term, texto)
        return texto
    raise ErroTerminal(
        "Abra a TELA DE BAIXA no pw3270 (comando 4341 + unidade, tela 'Baixa de "
        "Servicos' com o campo 'Numero OS') e rode de novo."
        "\nTexto lido:\n" + texto[:200]
    )


def trocar_unidade(term: Terminal, unidade: str) -> tuple[bool, str]:
    """PF9 libera o campo Unidade; digita a unidade e confirma com Enter.

    ATENÇÃO: sequência descrita na reunião ("aperta F9 e coloca a gerência"),
    ainda não validada tecla a tecla. O robô confere o resultado na tela.
    """
    term.tecla("pf9")
    time.sleep(0.6)
    term.digitar(unidade.upper().ljust(TAM_UNIDADE)[:TAM_UNIDADE])
    anterior = term.ler()                    # tela já com a unidade digitada, antes do Enter
    term.tecla("enter")
    ok, texto = term.aguardar(
        lambda t: t != anterior and ler_dados_baixa(t)["UNIDADE_TELA"] == unidade.upper()
    )
    return ok, texto


def desistir_da_os(term: Terminal, texto_atual: str) -> str:
    """PF11 (Desis) abandona a OS aberta sem gravar nada."""
    term.tecla("pf11")
    ok, texto = term.aguardar(lambda t: codigo_tela(t) == TELA_BAIXA and not os_carregada(t))
    if not ok:                               # plano B: PF3 volta ao menu; reentra pela opção 1
        term.tecla("pf3")
        texto = term.aguardar_mudanca(texto)
        if codigo_tela(texto) != TELA_BAIXA:
            texto = ir_para_tela_de_baixa(term)
    return texto


def abrir_os(term: Terminal, num_os: str, unidade: str) -> tuple[str, str, dict, str]:
    """Informa a OS na SC143410 e lê o que o SICOM carregou.

    Devolve (status, detalhe, dados, texto_da_tela). Status possíveis:
      ABERTA         OS carregada, pronta para a baixa (PF5 leva às perguntas)
      JA_BAIXADA     'Este servico (OS) ja foi baixado.'
      ERRO_UNIDADE   a OS é de outra unidade e a troca não funcionou
      ERRO_BUSCA     a tela não carregou a OS (timeout ou mensagem inesperada)
    """
    texto = ir_para_tela_de_baixa(term, unidade)

    if unidade and ler_dados_baixa(texto)["UNIDADE_TELA"] != unidade.upper():
        ok, texto = trocar_unidade(term, unidade)
        if not ok:
            return "ERRO_UNIDADE", f"Não consegui mudar a unidade para {unidade}", {}, texto

    # O cursor fica no campo Numero OS (linha 7, coluna 13). Os 14 dígitos ocupam
    # o campo inteiro, então sobrescrevem qualquer número que tivesse sobrado.
    term.digitar(num_os)
    anterior = term.ler()                    # tela já com o número digitado, antes do Enter:
    term.tecla("enter")                      # assim só a resposta do SICOM conta como mudança

    def respondeu(t: str) -> bool:
        m = t.upper()
        return t != anterior and (
            os_carregada(t) or MSG_JA_BAIXADA in m or MSG_UNIDADE_ERRADA in m or bool(mensagem_tela(t))
        )

    ok, texto = term.aguardar(respondeu)
    maiusculo = texto.upper()

    if MSG_JA_BAIXADA in maiusculo:
        return "JA_BAIXADA", mensagem_tela(texto), {}, texto
    if MSG_UNIDADE_ERRADA in maiusculo:
        return "ERRO_UNIDADE", mensagem_tela(texto) + " Preencha UNIDADE_OS na planilha.", {}, texto
    if not ok or not os_carregada(texto):
        return "ERRO_BUSCA", mensagem_tela(texto) or "A OS não carregou (timeout)", {}, texto

    dados = ler_dados_baixa(texto)
    if dados["NUMERO_OS_TELA"].zfill(TAM_NUMERO_OS) != num_os:
        return "ERRO_BUSCA", f"A tela mostra a OS {dados['NUMERO_OS_TELA']}, não a {num_os}", dados, texto
    return "ABERTA", "OS carregada na tela de baixa", dados, texto


# ----------------------------------------------------------------------------
# EXTRAÇÃO DA LISTA DE OS PENDENTES (SC143470) — só leitura, nada é gravado
# ----------------------------------------------------------------------------
def abrir_lista(term: Terminal, unidade: str, tipo: str = TIPO_SERVICO) -> str:
    """Leva o terminal à lista de pré-baixa SC143470 e aplica o filtro.

    Caminho (MAPEAMENTO sec. 2 e 9.1): comando 4347 abre o pop-up SC14347A,
    onde se informa Unidade + Tipo Servico e dá Enter.

    ATENÇÃO: a ordem dos campos no pop-up (Unidade -> Tab -> Tipo -> Enter)
    segue o que foi descrito na reunião, mas ainda não foi validada tecla a
    tecla. Rode --diagnostico na tela SC143470 e confira.
    """
    # NÃO navega menus. O operador abre a lista de pré-baixa (comando 4347 +
    # unidade + tipo 199). O robô só confere/pagina a partir dela.
    texto = term.ler()
    # Se parou no pop-up de filtro, ajuda preenchendo o tipo de serviço.
    if parece_popup_filtro(texto) and not parece_lista(texto):
        term.digitar(tipo)
        anterior = texto
        term.tecla("enter")
        _, texto = term.aguardar(lambda t: t != anterior)

    if not parece_lista(texto):
        raise ErroTerminal(
            "Abra a LISTA DE PRÉ-BAIXA no pw3270 (comando 4347 + unidade + tipo 199, "
            "a tela com a coluna 'Bx' e os números das OS) e rode de novo."
            "\nTexto lido:\n" + texto[:200]
        )
    return texto


def extrair_os(term: Terminal, unidade: str, tipo: str = TIPO_SERVICO) -> list[str]:
    """Pagina a lista SC143470 (PF8) e devolve todas as OS encontradas.

    Para quando o SICOM avisa 'Ultima tela.' ou quando uma página não traz
    nenhuma OS nova (proteção contra laço infinito).
    """
    texto = abrir_lista(term, unidade, tipo)
    coletadas: list[str] = []

    for pagina in range(MAX_PAGINAS_LISTA):
        novas = [n for n in os_da_lista(texto) if n not in coletadas]
        coletadas.extend(novas)
        print(f"  página {pagina + 1}: +{len(novas)} OS (total {len(coletadas)})")

        if MSG_ULTIMA in texto.upper() or not novas:
            break
        anterior = texto
        term.tecla("pf8")
        _, texto = term.aguardar(lambda t: t != anterior)
        if not parece_lista(texto):                 # saiu da lista por algum motivo
            break

    return coletadas


def salvar_lista(numeros: list[str], unidade: str, caminho: str = ARQUIVO_LISTA) -> int:
    """Grava as OS extraídas no formato que o rodar_lote() espera.

    Se o arquivo já existir, acrescenta só as OS que ainda não estão nele
    (não mexe no STATUS_ROBO das linhas já processadas).
    """
    import pandas as pd

    novas = pd.DataFrame({"NUMERO_OS": numeros, "UNIDADE_OS": unidade.upper()})
    if os.path.exists(caminho):
        antigo = pd.read_excel(caminho, dtype=str, keep_default_na=False).fillna("")
        ja_tem = set(antigo["NUMERO_OS"].map(normalizar_os)) if "NUMERO_OS" in antigo else set()
        novas = novas[~novas["NUMERO_OS"].isin(ja_tem)]
        df = pd.concat([antigo, novas], ignore_index=True)
    else:
        df = novas
    df.to_excel(caminho, index=False)
    return len(novas)


# ----------------------------------------------------------------------------
# ETAPA 2 — EXECUÇÃO DA BAIXA NO SICOM
#
# SEGURANÇA: por padrão roda em SIMULAÇÃO. Percorre SC143410 -> 401 -> 406 ->
# 403, aplica as correções e, em vez do último PF5 (o ponto sem volta da
# SC143403), sai com PF3 -> "Funcao interrompida" -> NADA é gravado. Isso é o
# que o Alessandro fez no vídeo (MAPEAMENTO 4.4 e 9.1). Só com gravar=True o
# robô dá o PF5 final que conclui a baixa.
# ----------------------------------------------------------------------------

# Como o robô posiciona o cursor para digitar cada campo. O pw3270 abre a tela
# com o cursor no 1º campo; TAB anda para o próximo. Até alguém confirmar a
# ordem dos campos com --diagnostico em cada tela, o índice fica None e o robô
# NÃO digita (apenas registra a intenção no log). Preencha depois de validar.
TAB_INDEX_CAMPO: dict[str, int | None] = {c: None for c in CODIGOS_CAMPOS}


def _esperar_tela(term: "Terminal", codigo: str, timeout: float = TIMEOUT_TELA):
    ok, texto = term.aguardar(lambda t: codigo_tela(t) == codigo, timeout)
    return ok, texto


def aplicar_correcoes_tela(term: "Terminal", texto: str, mudancas: list) -> list[str]:
    """Digita, na tela atual, as correções cujo campo pertence a ela.

    Retorna a lista de descrições do que foi (ou seria) alterado, para o log.
    Enquanto TAB_INDEX_CAMPO[codigo] for None, só registra — não digita —, para
    não escrever às cegas no campo errado de uma tela de cadastro.
    """
    tela = codigo_tela(texto)
    feitas = []
    for codigo, tela_campo, de, para in mudancas:
        if tela_campo != tela:
            continue
        idx = TAB_INDEX_CAMPO.get(codigo)
        if idx is None:
            feitas.append(f"{codigo}: {de or '∅'}→{para} (posição não configurada: NÃO digitado)")
            continue
        term.foco()
        for _ in range(idx):
            term.tecla("tab")
        term.digitar(str(para))
        feitas.append(f"{codigo}: {de or '∅'}→{para}")
    return feitas


def _confirmar_tela(term: "Terminal", texto: str, gravar_pf5: bool) -> tuple[bool, str, str]:
    """Padrão de cada tela: Enter (valida) e, se validou, PF5 (confirma).
    Devolve (validou, mensagem, texto). Não dá o PF5 se gravar_pf5 for False."""
    anterior = texto
    term.tecla("enter")
    _, texto = term.aguardar(lambda t: t != anterior)
    msg = mensagem_tela(texto).upper()
    if MSG_OBRIGATORIO in msg:
        return False, "Campo obrigatório em branco", texto
    if MSG_CONF_PF5 not in msg and "PF5" not in msg:
        return False, mensagem_tela(texto) or "Validação não confirmada", texto
    if gravar_pf5:
        anterior = texto
        term.tecla("pf5")
        _, texto = term.aguardar(lambda t: t != anterior)
    return True, mensagem_tela(texto), texto


def executar_baixa(term: "Terminal", num_os: str, unidade: str,
                   mudancas: list, gravar: bool = False) -> tuple[str, str]:
    """Percorre as telas de baixa aplicando as correções.

    gravar=False (padrão): simulação — sai com PF3 na SC143403, nada gravado.
    gravar=True: dá o PF5 final e conclui a baixa (ponto sem volta).
    Devolve (status, detalhe)."""
    status, detalhe, _dados, texto = abrir_os(term, num_os, unidade)
    if status != "ABERTA":
        return status, detalhe

    log = []
    try:
        # SC143410 --PF5--> SC143401
        term.tecla("pf5")
        ok, texto = _esperar_tela(term, TELA_PERGUNTAS)
        if not ok:
            desistir_da_os(term, texto)
            return "ERRO_FLUXO", f"Não abriu {TELA_PERGUNTAS} (msg: {mensagem_tela(texto)})"

        # SC143401: 4 páginas. Aplica correções e avança com PF8.
        for pagina in range(4):
            log += aplicar_correcoes_tela(term, texto, mudancas)
            if MSG_ULTIMA in texto.upper() or pagina == 3:
                break
            anterior = texto
            term.tecla("pf8")
            _, texto = term.aguardar(lambda t: t != anterior)

        # Fim das perguntas: Enter + PF5 -> SC143406 (pode passar pelo pop-up SC41ECON)
        validou, msg, texto = _confirmar_tela(term, texto, gravar_pf5=True)
        if not validou:
            desistir_da_os(term, texto)
            return "ERRO_FLUXO", f"SC143401 não validou: {msg}"
        if POPUP_ECON in texto or codigo_tela(texto) == POPUP_ECON:
            anterior = texto
            term.tecla("enter")                      # confirma Cat/Econ
            _, texto = term.aguardar(lambda t: t != anterior)

        # SC143406 (economias): aplica, Enter + PF5 -> SC143403
        if codigo_tela(texto) == TELA_CADASTRO1:
            log += aplicar_correcoes_tela(term, texto, mudancas)
            validou, msg, texto = _confirmar_tela(term, texto, gravar_pf5=True)
            if not validou:
                desistir_da_os(term, texto)
                return "ERRO_FLUXO", f"SC143406 não validou: {msg}"

        # SC143403 (lacres): aplica e valida com Enter
        if codigo_tela(texto) != TELA_CADASTRO2:
            desistir_da_os(term, texto)
            return "ERRO_FLUXO", f"Não cheguei à {TELA_CADASTRO2} (tela: {codigo_tela(texto)})"
        log += aplicar_correcoes_tela(term, texto, mudancas)

        resumo = "; ".join(log) if log else "sem correções"
        if not gravar:
            # PONTO SEM VOLTA evitado: valida com Enter e abandona com PF3
            anterior = texto
            term.tecla("enter")
            term.aguardar(lambda t: t != anterior, timeout=4)
            term.tecla("pf3")
            term.aguardar(lambda t: MSG_INTERROMPIDA in t.upper()
                          or codigo_tela(t) == TELA_BAIXA, timeout=6)
            return "SIMULADO", f"Percorreu até SC143403 e saiu sem gravar | {resumo}"

        # Baixa real: Enter + PF5 final
        validou, msg, texto = _confirmar_tela(term, texto, gravar_pf5=True)
        if MSG_SUCESSO in texto.upper():
            return "BAIXADA", f"Baixa concluída | {resumo}"
        return "ERRO_FLUXO", f"PF5 final não retornou sucesso (msg: {mensagem_tela(texto)})"

    except ErroTerminal as erro:
        try:
            desistir_da_os(term, term.ler())
        except Exception:
            pass
        return "ERRO_NAVEGACAO", str(erro)


# ----------------------------------------------------------------------------
# LOTE
# ----------------------------------------------------------------------------
COLUNAS_CONTROLE = ["STATUS_ROBO", "DATA_EXECUCAO", "MENSAGEM_TELA", "PRINT_ERRO"]
COLUNAS_LIDAS = ["UNIDADE_TELA", "ENDERECO", "COD_SERVICO", "SITUACAO",
                 "DATA_SITUACAO", "HORA_ATENDIMENTO", "EQUIPE", "OBS"]


def salvar(df):
    try:
        df.to_excel(ARQUIVO_CARGA, index=False)
    except PermissionError:
        print("AVISO: feche a planilha no Excel. Salvando cópia em backup_emergencia_sicom.csv")
        df.to_csv("backup_emergencia_sicom.csv", sep=";", index=False, encoding="utf-8-sig")


def rodar_lote():
    import pandas as pd

    if not os.path.exists(ARQUIVO_CARGA):
        raise SystemExit(
            f"Não achei a planilha '{ARQUIVO_CARGA}' em {os.getcwd()}.\n"
            "Coloque o lote_os.xlsx nesta pasta (colunas NUMERO_OS e UNIDADE_OS) e rode de novo."
        )
    df = pd.read_excel(ARQUIVO_CARGA, dtype=str, keep_default_na=False).fillna("")
    if "NUMERO_OS" not in df.columns:
        raise SystemExit(f"A planilha {ARQUIVO_CARGA} precisa da coluna NUMERO_OS.")
    for coluna in ["UNIDADE_OS"] + COLUNAS_CONTROLE + COLUNAS_LIDAS:
        if coluna not in df.columns:
            df[coluna] = ""

    term = Terminal()
    erros_seguidos = 0

    for idx, linha in df.iterrows():
        if linha["STATUS_ROBO"].strip().upper() not in ("", "PENDENTE"):
            continue
        num_os = normalizar_os(linha["NUMERO_OS"])
        unidade = linha["UNIDADE_OS"].strip().upper() or UNIDADE_PADRAO
        print_erro = ""

        if not num_os:
            status, detalhe, dados = "REVISAO_MANUAL", "Número da OS em branco", {}
        else:
            try:
                status, detalhe, dados, texto = abrir_os(term, num_os, unidade)
                if status == "ABERTA":
                    desistir_da_os(term, texto)      # etapa 1 não grava nada
                    status, detalhe = "ENTRADA_OK", "OS abriu na tela de baixa; nada foi gravado"
                elif status.startswith("ERRO_"):
                    print_erro = term.print_erro(num_os)
            except ErroTerminal as erro:
                status, detalhe, dados = "ERRO_NAVEGACAO", str(erro), {}
                print_erro = term.print_erro(num_os)

        df.at[idx, "STATUS_ROBO"] = status
        df.at[idx, "DATA_EXECUCAO"] = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        df.at[idx, "MENSAGEM_TELA"] = detalhe
        df.at[idx, "PRINT_ERRO"] = print_erro
        for coluna in COLUNAS_LIDAS:
            df.at[idx, coluna] = dados.get(coluna, "")
        salvar(df)
        print(f"{num_os or '(vazio)'}  {status}  {detalhe}")

        erros_seguidos = erros_seguidos + 1 if status.startswith("ERRO_") else 0
        if erros_seguidos >= MAX_ERROS_SEGUIDOS:
            print(f"PARADA DE SEGURANÇA: {MAX_ERROS_SEGUIDOS} erros seguidos (VPN ou sessão caiu?).")
            break


COLUNAS_BAIXA = ["APROVADO", "REVISAO_MANUAL", "ECON_SOCIAL", "MODIFICACOES"]


def preparar_baixa(caminho: str = ARQUIVO_CARGA):
    """Acrescenta ao lote_os.xlsx as colunas que a equipe usa na conferência:
    APROVADO, REVISAO_MANUAL, ECON_SOCIAL e, por campo, <codigo>_SICOM e
    <codigo>_CORRIGIDO. Não apaga nada do que já existe."""
    import pandas as pd

    if not os.path.exists(caminho):
        raise SystemExit(f"Não achei '{caminho}'. Rode --extrair antes.")
    df = pd.read_excel(caminho, dtype=str, keep_default_na=False).fillna("")
    novas = []
    for coluna in COLUNAS_BAIXA + COLUNAS_CONTROLE:
        if coluna not in df.columns:
            df[coluna] = ""; novas.append(coluna)
    for codigo in CODIGOS_CAMPOS:
        for sufixo in ("_SICOM", "_CORRIGIDO"):
            col = codigo + sufixo
            if col not in df.columns:
                df[col] = ""; novas.append(col)
    df.to_excel(caminho, index=False)
    print(f"Planilha preparada: {len(novas)} colunas novas em {caminho}.")
    print("Equipe preenche <codigo>_CORRIGIDO e marca APROVADO=SIM (ou REVISAO_MANUAL).")


def rodar_baixa(gravar: bool = False):
    """Lê o lote_os.xlsx já conferido pela equipe e executa a baixa.
    gravar=False: simulação (nada é gravado). gravar=True: baixa real."""
    import pandas as pd

    if not os.path.exists(ARQUIVO_CARGA):
        raise SystemExit(f"Não achei '{ARQUIVO_CARGA}'. Rode --extrair e --preparar antes.")
    df = pd.read_excel(ARQUIVO_CARGA, dtype=str, keep_default_na=False).fillna("")
    for coluna in COLUNAS_BAIXA + COLUNAS_CONTROLE + CODIGOS_CAMPOS_COLS():
        if coluna not in df.columns:
            df[coluna] = ""

    modo = "BAIXA REAL (grava no SICOM)" if gravar else "SIMULAÇÃO (nada é gravado)"
    print(f">>> Modo: {modo}\n")
    term = Terminal()
    erros_seguidos = 0

    for idx, linha in df.iterrows():
        if linha["STATUS_ROBO"].strip().upper() in ("BAIXADA", "SIMULADO"):
            continue
        num_os = normalizar_os(linha["NUMERO_OS"])
        unidade = linha["UNIDADE_OS"].strip().upper() or UNIDADE_PADRAO
        acao, motivo, mudancas = planejar_baixa(linha.to_dict())
        print_erro = ""

        if acao in ("REVISAO_MANUAL", "PULAR"):
            status, detalhe = acao, motivo
        else:
            try:
                status, detalhe = executar_baixa(term, num_os, unidade, mudancas, gravar=gravar)
                if status.startswith("ERRO_"):
                    print_erro = term.print_erro(num_os)
            except ErroTerminal as erro:
                status, detalhe = "ERRO_NAVEGACAO", str(erro)
                print_erro = term.print_erro(num_os)

        df.at[idx, "STATUS_ROBO"] = status
        df.at[idx, "DATA_EXECUCAO"] = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        df.at[idx, "MENSAGEM_TELA"] = detalhe
        df.at[idx, "MODIFICACOES"] = "; ".join(f"{c}:{de or '∅'}>{para}" for c, _, de, para in mudancas)
        df.at[idx, "PRINT_ERRO"] = print_erro
        salvar(df)
        print(f"{num_os}  {status}  {detalhe}")

        erros_seguidos = erros_seguidos + 1 if status.startswith("ERRO_") else 0
        if erros_seguidos >= MAX_ERROS_SEGUIDOS:
            print(f"PARADA DE SEGURANÇA: {MAX_ERROS_SEGUIDOS} erros seguidos (VPN ou sessão caiu?).")
            break


def CODIGOS_CAMPOS_COLS():
    return [c + s for c in CODIGOS_CAMPOS for s in ("_SICOM", "_CORRIGIDO")]


# ----------------------------------------------------------------------------
# DIAGNÓSTICO E AUTOTESTE
# ----------------------------------------------------------------------------
def diagnostico():
    term = Terminal()
    texto = term.ler()
    print("=" * 80)
    print(texto if texto.strip() else "(a leitura veio VAZIA: confira o OCR/atalhos do pw3270)")
    print("=" * 80)
    print("Método de leitura :", term.ultimo_metodo or "(desconhecido)")
    print("Linhas lidas      :", len(texto.splitlines()))
    print("Tela identificada :", codigo_tela(texto) or "(nenhuma)")
    print("Mensagem do SICOM :", mensagem_tela(texto) or "(nenhuma)")
    print("Parece SICOM?     :", parece_sicom(texto))
    print("Parece lista?     :", parece_lista(texto))
    print("Parece baixa?     :", parece_baixa(texto))
    if codigo_tela(texto) == TELA_BAIXA:
        print("OS carregada      :", os_carregada(texto))
        for chave, valor in ler_dados_baixa(texto).items():
            print(f"  {chave:<17}: {valor}")


TELA_EXEMPLO = """\
 Ordem de servico e Solicitacao de servico baixadas com sucesso.
 COPASA-MG                  Atendimento e Servicos                    04/12/26
 SICOM                      Baixa geral de Servicos                      10:08
 SC143410                     Baixa de Servicos                     ALESSANDRO
 Unidade: GRBN________                                                Emp:CSMG

 Numero OS: __127894271901      Programado: S    Equipe:
 Endereco : R QUATRO MIL SETECENTOS E TREZE , 161 CA A
            APOLONIA                              Localidade: 310620058
 -------------------------- DADOS DA SOLICITACAO  --------------- ------------
 Dt.Solicitacao        Hora       Dt.Lim.Atend.            Unid. Origem
 17 / 11 / 2026        01:39      07 / 12 / 2026           GRBN
 Cod.Ser.SS: 1990100 PDC REVISAO CADASTRO CONTRATADA
 --------------------------   DADOS DE BAIXA   -------------------------------
 Cod.Ser.OS   : 1990100 PDC REVISAO CADASTRO CONTRATADA
 Situacao     : E EXECUTADO                Data Limite Atend.  : 07/12/2026
 Ocorrencia   : __                         Codigo Resultado    : ___
 Data Situacao: 24 / 11 / 2026             Hora Atendimento    : 15 : 33
 Codigo Equipe: CPP-0060                   Informacoes adicionais(S/N/+): N
 Obs: IMOVEL LOCALIZADO_______________________________ Result. Reclamacao: __
      ________________________________________________ OS pendentes na SS:
 Comando: ___________________________________________________________ 4.3.4.1.0
 Enter-PF1---PF2---PF3---PF4---PF5---PF6---PF7---PF8---PF9---PF10--PF11--PF12---
       Ajuda Sug   Ret   UCom              Impr        Tr-u  V-Rep       13-24
"""

TELA_VAZIA = """\
 Este servico (OS) ja foi baixado.
 COPASA-MG                  Atendimento e Servicos                    04/12/26
 SICOM                      Baixa geral de Servicos                      09:47
 SC143410                     Baixa de Servicos                     ALESSANDRO
 Unidade: GRBN________
 Numero OS: __127894269501      Programado:      Equipe:
 Endereco :
 Cod.Ser.OS   :
 Situacao     : _                          Data Limite Atend.  :
 Data Situacao: __ / __ / ____             Hora Atendimento    : __ : 00
 Codigo Equipe: ________                   Informacoes adicionais(S/N/+): _
 Obs: ________________________________________________ Result. Reclamacao: __
"""


TELA_LISTA_EXEMPLO = """\
 COPASA-MG                  Atendimento e Servicos                    04/12/26
 SICOM             Baixa de Servicos Diversos / Origem SIGOS             10:12
 SC143470              Unidade: GRBN   Tipo Servico: 199        Qtde O.S's: 978
 Bx  Numero OS         Cod.Ser  Dt.Solic.    Endereco
 _   00127894271901    1990100  17/11/2026   R QUATRO MIL SETECENTOS, 161
 _   00127863359901    1990100  18/11/2026   AV DAS ACACIAS, 42
 _   00127863360501    1990100  18/11/2026   R DOIS, 7
 Comando: ______________________________________________________ 4.3.4.7.0
 Enter-PF1---PF2---PF3---PF4---PF5---PF6---PF7---PF8---PF9---PF10--PF11--PF12
"""


def autoteste():
    lista = os_da_lista(TELA_LISTA_EXEMPLO)
    assert lista == ["00127894271901", "00127863359901", "00127863360501"], lista
    assert "19901000" not in lista and "1990100" not in lista   # codigo de servico fora
    d = ler_dados_baixa(TELA_EXEMPLO)
    assert codigo_tela(TELA_EXEMPLO) == "SC143410"
    assert MSG_SUCESSO in mensagem_tela(TELA_EXEMPLO).upper()
    assert os_carregada(TELA_EXEMPLO)
    assert d["UNIDADE_TELA"] == "GRBN", d
    assert d["NUMERO_OS_TELA"] == "127894271901", d
    assert d["ENDERECO"].startswith("R QUATRO MIL"), d
    assert d["COD_SERVICO"] == "1990100", d
    assert d["SITUACAO"] == "E", d
    assert d["DATA_SITUACAO"] == "24/11/2026", d
    assert d["HORA_ATENDIMENTO"] == "15:33", d
    assert d["EQUIPE"] == "CPP-0060", d
    assert d["OBS"] == "IMOVEL LOCALIZADO", d
    assert not os_carregada(TELA_VAZIA)
    assert MSG_JA_BAIXADA in mensagem_tela(TELA_VAZIA).upper()
    assert ler_dados_baixa(TELA_VAZIA)["SITUACAO"] == ""
    assert ler_dados_baixa(TELA_VAZIA)["DATA_SITUACAO"] == "//"
    assert normalizar_os("127894271901") == "00127894271901"
    assert normalizar_os("0012789427190-1") == "00127894271901"
    assert normalizar_os("") == ""
    assert codigo_tela("texto qualquer") == ""

    # Etapa 2 — regras de correção
    assert corrigir_data_nascimento("2026-11-24") == "24112026"
    assert corrigir_data_nascimento("24112026") == "24112026"
    assert corrigir_data_nascimento("2026-11-24", data_execucao="24/11/2026") == ""
    assert corrigir_data_nascimento("") == ""
    assert corrigir_telefone("31 99999-8888".replace("31 ", "")) == "999998888"
    assert corrigir_telefone("31999998888") == ""        # 11 dígitos: apaga
    assert corrigir_telefone("99998888") == ""           # 8 dígitos: apaga
    assert corrigir_lacre("000") == "NA"
    assert corrigir_lacre("") == "NA"
    assert corrigir_lacre("SDG0331510") == "SDG0331510"
    assert corrigir_lacre("09", tamanho_esperado=7) == "NA"
    assert corrigir_lacre_virola("2067178") == "2067178"   # 7 números: lacre novo
    assert corrigir_lacre_virola("09") == "NA"             # fora de 7: apaga
    assert validar_digitos_pretos("5") == "5"              # 5 dígitos pretos é válido
    assert "391" in CODIGOS_CAMPOS                         # campo conferível, não valor fixo

    # Etapa 2 — diff e decisão
    linha_ok = {"NUMERO_OS": "1", "APROVADO": "SIM",
                "577_SICOM": "2026-11-24", "577_CORRIGIDO": "24112026",
                "42_SICOM": "000", "42_CORRIGIDO": "NA"}
    acao, motivo, mud = planejar_baixa(linha_ok)
    assert acao == "BAIXAR", (acao, motivo)
    assert ("577", TELA_PERGUNTAS, "2026-11-24", "24112026") in mud, mud
    assert ("42", TELA_PERGUNTAS, "000", "NA") in mud, mud

    assert planejar_baixa({"APROVADO": "SIM", "REVISAO_MANUAL": "foto divergente"})[0] == "REVISAO_MANUAL"
    assert planejar_baixa({"APROVADO": "SIM", "ECON_SOCIAL": "SIM"})[0] == "REVISAO_MANUAL"
    assert planejar_baixa({"APROVADO": "SIM", "998_CORRIGIDO": "08"})[0] == "REVISAO_MANUAL"
    assert planejar_baixa({"APROVADO": "NAO"})[0] == "PULAR"

    print("Autoteste OK: leitura de tela, lista, regras de baixa, diff e decisão funcionando.")


def extrair(unidade: str):
    """Modo --extrair: lê a lista de OS pendentes e grava em lote_os.xlsx."""
    term = Terminal()
    numeros = extrair_os(term, unidade)
    if not numeros:
        print("Nenhuma OS encontrada na lista. Confira --diagnostico na tela SC143470.")
        return
    novas = salvar_lista(numeros, unidade)
    print(f"\n{len(numeros)} OS lidas da unidade {unidade.upper()}; "
          f"{novas} novas gravadas em {ARQUIVO_LISTA}.")


def _valor_apos(flag: str, argumentos: list[str], padrao: str) -> str:
    """Lê o valor logo após uma flag (ex.: --extrair GRMO)."""
    if flag in argumentos:
        i = argumentos.index(flag)
        if i + 1 < len(argumentos) and not argumentos[i + 1].startswith("-"):
            return argumentos[i + 1]
    return padrao


if __name__ == "__main__":
    argumentos = sys.argv[1:]
    if "--autoteste" in argumentos:
        autoteste()
    elif "--diagnostico" in argumentos:
        diagnostico()
    elif "--extrair" in argumentos:
        extrair(_valor_apos("--extrair", argumentos, UNIDADE_PADRAO))
    elif "--preparar" in argumentos:
        preparar_baixa()
    elif "--baixar" in argumentos:
        rodar_baixa(gravar="--gravar" in argumentos)
    else:
        rodar_lote()
