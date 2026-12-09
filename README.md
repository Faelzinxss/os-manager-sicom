# OS Manager — Baixa de OS no SICOM (COPASA)

Aplicativo de desktop que automatiza a parte repetitiva da **baixa de Ordens de Serviço** do serviço **1990100 (PDC Revisão Cadastro Contratada)** no **SICOM**, pelo emulador **pw3270**.

A navegação de menus continua com o operador (mais confiável); o app faz o trabalho pesado: **extrair a lista de OS**, **juntar os dados do SIGOS com crítica automática**, e **dar baixa** linha a linha, com fase de simulação.

## Como funciona (fluxo)

1. **Extrair do SICOM** — com a lista de pré-baixa aberta no pw3270, o app lê os números das OS (paginando com PF8) e gera o `lote_os.xlsx`.
2. **Juntar SIGOS + crítica** — junta o export do "Extrator SIGOS" ao lote: preenche os dados de cada OS e **sugere as correções** (data sem hífen, lacre `NA`, ramo residencial apagado, telefone com 9 dígitos…). Marca para revisão as OS não executadas ou com irregularidade.
3. **Conferência** — a equipe abre o `lote_os.xlsx`, confere/ajusta e marca `APROVADO = SIM` (ou motivo em `REVISAO_MANUAL`).
4. **Iniciar baixa** — com a tela de baixa aberta no pw3270, o app percorre as telas e dá baixa. **Começa em simulação** (não grava); só grava quando a caixa "Gravar baixa de verdade" é marcada.

## Requisitos

- **Windows** com o **pw3270** instalado, **VPN** da COPASA conectada e acesso ao SICOM.
- **Python 3.11+** (no Windows já inclui o Tkinter).
- Pacote de **idioma de OCR** do Windows (em geral já vem instalado).
- Dependências Python: veja `requirements.txt`.

```bat
pip install -r requirements.txt
```

## Como rodar

Com o pw3270 aberto e logado no SICOM:

- **Dois cliques em `Abrir OS Manager.bat`** (não precisa de terminal nem VS Code), ou
- `python OSManager.py`

## Gerar o executável (.exe)

Para distribuir sem exigir Python na máquina da equipe, rode **uma vez** no Windows:

- **Dois cliques em `Gerar EXE.bat`**

O app fica em `dist/OS Manager/OS Manager.exe`. Copie a pasta `OS Manager` inteira para distribuir (o `read_terminal.ps1` vai junto).

## Arquivos

| Arquivo | O que é |
|---|---|
| `OSManager.py` | O aplicativo (interface + motor, arquivo único e autossuficiente). |
| `robo_dos.py` | Versão de linha de comando do motor, com autoteste (`python robo_dos.py --autoteste`). Opcional. |
| `read_terminal.ps1` | Leitor de tela do pw3270 por OCR (foto da janela + OCR do Windows). Fica junto do app. |
| `Abrir OS Manager.bat` | Abre o app com dois cliques. |
| `Gerar EXE.bat` | Empacota o app como `.exe` (PyInstaller). |

## Observações importantes

- **Leitura por OCR:** os números das OS são lidos por OCR. Antes de gravar baixas, confira por amostragem alguns números contra o pw3270.
- **Sempre simule antes de gravar.** A baixa real (PF5 final na SC143403) é o ponto sem volta.
- **Preenchimento dos campos na baixa:** a digitação campo a campo depende de validar a ordem dos campos de cada tela (ver `TAB_INDEX_CAMPO` no código). A extração e a crítica já estão prontas.
- Dados da operação (`lote_os.xlsx`, exports do SIGOS, prints de erro) **não são versionados** — veja `.gitignore`.

## Aviso

Ferramenta interna de operação. Use com acesso autorizado ao SICOM e sempre com conferência humana antes da baixa definitiva, para não gravar dados incorretos no sistema.
