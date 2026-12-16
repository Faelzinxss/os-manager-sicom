# Auditoria SIGOS + robô do SICOM

Programa para Windows que confere as ordens de serviço (OS) de atualização cadastral exportadas do SIGOS, mostra o que precisa ser corrigido e, depois da correção, atualiza o SICOM e dá a baixa.

## Como funciona

1. **Auditar:** lê a planilha e as fotos e pinta os erros em uma cópia da planilha.
2. **Corrigir:** uma pessoa arruma as células pintadas no Excel.
3. **Testar:** o robô digita as correções no SICOM, confere cada campo e sai sem gravar.
4. **Dar baixa:** o robô repete o caminho e grava. **Não tem volta.**

O robô só digita o que foi corrigido na planilha. A exceção é a data de nascimento: ele acerta o formato e apaga a data que é só o dia da visita.

## Arquivos

| Arquivo | Para que serve |
|---|---|
| `Abrir Auditoria.bat` | Abre o programa. Na primeira vez, instala o que falta |
| `AuditoriaSIGOS.py` | Auditoria da planilha e leitura das fotos |
| `OSManager.py` | Robô que usa o SICOM pelo pw3270 |
| `LEIA PRIMEIRO.txt` | Passo a passo para quem vai usar |

Os dois arquivos `.py` precisam ficar na mesma pasta.

## O que precisa ter no computador

- Windows
- Python 3.10 ou mais novo (usado até agora com o 3.13)
- Excel
- Para o robô: pw3270, VPN e um login próprio do SICOM
- Internet na primeira abertura

As bibliotecas são instaladas pelo `Abrir Auditoria.bat`: openpyxl, pillow, rapidocr, onnxruntime, pandas, pyautogui, pyperclip, pywinauto e keyring.

## Como instalar

1. Baixe os arquivos em uma pasta fora do OneDrive, como `Downloads\Auditoria SIGOS`.
2. Dê dois cliques em `Abrir Auditoria.bat` e espere a instalação.
3. No primeiro acesso ao robô, clique em **A equipe já tem cadastro: escolher a pasta** e escolha a pasta da equipe.

## Como usar

### 1. Auditar

1. Coloque na pasta `input` a planilha do SIGOS junto com as pastas de fotos `OS_...`, sem mudar os nomes.
2. Clique em **2. Auditar**. O botão **Parar** entrega o que já foi feito, e depois dá para continuar.
3. A planilha pronta sai na pasta `output`, com `_AUDITADA` no nome.

### 2. Corrigir

| Cor | O que quer dizer |
|---|---|
| Vermelho | Está errado, corrigir |
| Laranja | Pode estar errado, conferir |
| Roxo | Está vazio, preencher se tiver a informação |
| Amarelo | O programa só passou para maiúsculo |
| Verde | Já foi corrigido |

- **Aba Corrigir:** digite o valor certo em cima da célula. O motivo está em **O QUE CORRIGIR**.
- **Aba Hidrômetro:** olhe a foto e digite o número em **NÚMERO CERTO**.
- **CONFERIDO? (S):** use só quando já conferiu e está certo do jeito que está. O S libera a OS mesmo com erro apontado.

Salve e feche o Excel antes de continuar.

### 3. Testar e dar baixa

1. Abra uma janela só do pw3270, com a VPN ligada.
2. Clique em **4. Enviar correções ao robô do SICOM** e informe a unidade.
3. Dê dois cliques em cada OS, confira as mudanças e clique em **Aprovar selecionadas**.
4. Clique em **Conectar terminal** e depois em **Iniciar baixa**, com **Gravar baixa de verdade** desmarcado.
5. Só depois de **Teste deu certo**, um administrador pode marcar a caixa e fazer a baixa real.

Não use o mouse nem o teclado enquanto o robô estiver rodando. Se mudar a planilha, salve, feche e clique em **Trazer auditoria**.

## O que a auditoria confere

- Nome, CPF/CNPJ, data de nascimento e nome da mãe
- DDD, celular e e-mail
- Endereço, número do imóvel e vizinhos
- Ramo de atividade
- Número do hidrômetro (formato, repetição e comparação com a foto), quantidade de dígitos e leitura
- Lacres
- Campos vazios

A leitura das fotos é feita no próprio computador. As fotos não são enviadas para a internet.

## Travas de segurança

- A baixa real só aparece para o perfil Administrador, e cada OS precisa ser aprovada.
- OS com erro pendente não vai para o robô, a não ser com S em CONFERIDO.
- O mesmo hidrômetro em duas OS trava as duas, mesmo com S.
- Depois de digitar, o robô lê a tela. Se algum campo ficou diferente, sai sem gravar.
- Suspeita de irregularidade e economia social não são baixadas pelo robô.
- O login do SICOM é tentado uma vez só, para não bloquear o acesso. A senha, se salva, fica no cofre do Windows.

## Limites conhecidos

- O leitor de fotos funciona melhor com a etiqueta de código de barras. Número gravado no metal costuma ir para conferência manual.
- O leitor pode errar uma ou duas letras. O número lido nunca é copiado sozinho para a planilha.
- A observação e o tipo de fonte alternativa não são digitados no SICOM.
- Economias vazias e imóvel em obras sem data de término são recusados pelo próprio SICOM.

## Situação em 15/12/2026

| Item | Situação |
|---|---|
| Auditoria e leitura de fotos | Em uso |
| Baixa teste no SICOM real | Funcionou, inclusive com troca do número do hidrômetro |
| Troca da quantidade de dígitos | Falta testar no SICOM real |
| Baixa real (gravar) | **Ainda não testada.** Fazer primeiro com uma OS só e conferir no SICOM |

Regras para confirmar com a equipe:

- Ramo de atividade de casa: RESIDENCIAL ou NA
- O que preencher quando as economias estão vazias
- Se imóvel com economia social pode ter baixa pelo robô
- Data de término de imóvel em obras, quando não foi informada
- Quem analisa as OS com suspeita de irregularidade

## Dados que não podem ir para o GitHub

Estes arquivos têm dados de clientes ou da equipe e ficam só no computador:

- `input/`, `output/` e `dados/`
- `lote_os.xlsx` e `backups_lote/`
- `usuarios.json`
- `auditoria_baixas.log`, `auditoria_equipe.log` e `caminho_robo.log`
- `prints_erros_sicom/`

O repositório deve ficar **privado**.

## Deu erro?

Tire um print da tela e mande para o Rafael. Se foi no robô, mande também o `caminho_robo.log`, sem publicar no GitHub.
