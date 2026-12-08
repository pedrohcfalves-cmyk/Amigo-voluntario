# Seduc pag — Automações SIGEF  (versão 7.3.1)

> O aplicativo se chamava **Amigo**. Mudou só o nome que aparece na tela e o
> do executável (`Seduc pag.exe`); o código continua no pacote `amigo` e as
> configurações, o histórico e o login salvo do Chrome continuam os mesmos.

Automação de terminal para as rotinas de pagamento do **SIGEF** (Sistema
Integrado de Gestão Financeira), inspirada em fluxos de RPA (tipo Power
Automate Desktop), usando:

- **Playwright** — automação do navegador (as telas do SIGEF).
- **pywin32** — leitura e escrita no **próprio Microsoft Excel** aberto na
  tela do usuário (via COM), com cada escrita aparecendo imediatamente na
  planilha, em tempo real.

> ⚠️ **Ambiente de PRODUÇÃO.** Por padrão, o sistema aponta para o SIGEF de
> produção (`sigef.sefin.ro.gov.br`) — tudo que as automações fizerem tem
> efeito real. O único lugar que precisa ser alterado para trocar de
> ambiente é `DOMINIO_SIGEF`, em `amigo/constantes.py`.

## Novidades da versão 7.3.1

- **Novo nome: Seduc pag** (antes "Amigo") e executável `Seduc pag.exe`.
- **Sem planilha:** os dados das pessoas entram numa **tabela** que funciona
  como planilha (digitar, Tab/Enter, colar do Excel com Ctrl+V, abrir um
  `.xlsx`), com contorno nas células, a célula atual destacada e a coluna
  Conferência (✅/❗). Tela guiada por 5 passos com "👉 Próximo passo",
  escolha da **PP normal ou PP Ordem Cronológica** e da **Ordem Bancária em
  lote ou unitária**.
- **Ordem Bancária unitária** (nº 14): 1 OB para cada PP, com as mesmas
  conferências (PP, CPF e valor) da **Ordem Bancária em lote** (a antiga
  "Gerar OB", 30 PPs por OB).
- **CE confere a conta do CPF antes de abrir o SIGEF:** linha com CPF que
  não confere fica anotada na coluna da CE e é pulada; as outras seguem.
- **Correção da Ordem Bancária:** o popup de pesquisa não fica mais parado
  quando o SIGEF reaproveita uma janela já aberta, nem quando fecha no
  próprio clique de Confirmar.

## Novidades da versão 7.3.0

- **Conferência antes de QUALQUER automação**, em 2 etapas: primeiro a tela
  mostra só os dados que aquela automação vai usar (ex: CE = Data, Processo,
  Mês referência, Número Documento e o texto da Observação; PP Ordem
  Cronológica = parâmetros + Motivo da quebra, Natureza do rendimento e
  Justificativa) e pergunta **"Os dados estão corretos?"**; depois pergunta
  **"Deseja realmente continuar?"**. Automações sem dados próprios (as
  "Buscar ... já feita", Conferir contas, Apagar CE) mostram só a pergunta
  de continuar ou corrigir. Vale também no modo Sem planilha e no terminal.
- **Acessibilidade** (menu ⚙ Configurar > ♿ Acessibilidade): tamanho das
  letras (até 150%), alto contraste, contorno de foco visível, explicações
  que aparecem também pelo teclado (Tab), Enter aperta o botão em foco e
  atalhos (Ctrl+1..8 troca de tela, Ctrl+M mensagens, F1 lista de atalhos).
- **Mais leve**: o painel de mensagens é escrito em lote e guarda só as
  últimas 4000 linhas (a janela não fica lenta em execuções longas). A
  velocidade das automações no SIGEF não muda.
- **build_exe.bat** agora recompila sempre do zero (`--clean`), garantindo
  um Amigo.exe novo a cada build.

## Novidades da versão 7.2.9

- 🧾 **CE: número da CE esperado depois do "Incluir".** Antes ele era lido logo
  após o clique e às vezes vinha vazio: a linha ficava com CE '' na planilha
  (contando como feita) e a linha seguinte começava com a tela recarregando
  ("Target page ... has been closed"). Em 05/11 foram 12 linhas assim. Agora o
  Amigo espera o número (ou a mensagem de erro do SIGEF); sem resposta, grava
  "CONFIRA NO SIGEF" e avisa para conferir antes de rodar de novo.
- 🧾 **CE: clique no credor que fecha o popup** não é mais tratado como erro.
- ✂️ **Cancelar CE pula a linha cuja NL não foi cancelada** (coluna do Cancelar
  NL com "NÃO CANCELADA", "CONFIRA" ou "SIMULADO") - o SIGEF não apaga CE com NL
  ativa. Coluna vazia não bloqueia.
- ⚡ **Cancelar CE ~10s mais rápido por linha:** reabre a tela direto, sem
  esperar 5s pelo "Limpar" + 5s pelo "Voltar" (e sem um diagnóstico de erro
  por linha).
- 📊 **Excel em segundo plano:** corrigido "CoInitialize has not been called".
- 💬 **"O que fazer"** para as mensagens novas (CE com NL ativa, CE sem número,
  queda de rede, Excel) no resumo de erros do painel.
- 🧪 Os testes não gravam mais na pasta `diagnostico/` de verdade.

## Novidades da versão 7.2.8

- ⚡ **Seleção de combos mais rápida** (ex: Tipo de Ordem Bancária na PP): o
  estado do combo é lido numa ida só ao navegador (antes eram 4), mantendo a
  espera pela tela parada e a conferência do valor depois de selecionar.
- 🛑 **Tela que não limpa para a automação.** Se o "Limpar" falhar, a linha
  seguinte tenta limpar de novo antes de começar; se ainda assim não der, a
  automação (PP, NL e Cancelar NL) PARA com o aviso - antes ela
  seguia com a tela suja, arriscando herdar combo/domicílio da linha anterior.
- 🐞 **Cancelar CE com NL ainda ativa.** O SIGEF não deixa apagar a CE, mas a
  caixa "Inativo" fica visível mesmo assim: o Amigo achava que a CE tinha sido
  encontrada, clicava em Confirmar e anotava "Não é possível confirmar a
  operação sem pesquisar previamente". Agora só confirma com o campo
  "Situação" preenchido pela pesquisa; senão anota o motivo do SIGEF (ou "não
  encontrada") e não clica em nada.
- 🌐 **Queda de rede ao abrir a tela** (`ERR_NAME_NOT_RESOLVED` e parecidos):
  o Amigo tenta de novo até 3 vezes, 2s entre elas, em vez de parar.
- 🏦 **Conta com máscara de milhar** ("12.000") não perde mais os zeros na
  comparação com o SIGEF (virava "12").
- 🩺 **Domicílio bancário não encontrado** agora guarda HTML + foto do popup em
  `diagnostico/`, para descobrir a causa (formato, grade paginada ou conta
  inexistente no SIGEF).
- ⏱️ **Tempo por etapa mais detalhado:** o domicílio bancário aparece dividido
  (abrir popup / pesquisar / clicar / fechar) e cada espera de "rede parou"
  mostra o ponto do código (ex: `networkidle em pp.py:1053`) - base para as
  próximas otimizações.

## Novidades da versão 7.2.4 (acumulado desde a 7.1)

- 🔄 **A planilha é relida sozinha a cada automação.** Antes, depois de uma
  etapa (ex: a CE) era preciso clicar em "Conectar planilha" de novo para a
  próxima (a NL) enxergar os números gravados. Agora o programa relê o Excel
  logo antes de cada etapa — e reconecta sozinho se o Excel foi fechado ou se a
  planilha/aba escolhida em 🤖 Com planilha mudou. Se não conseguir atualizar, a
  etapa **não roda** (nunca usa dados antigos) e o motivo aparece no painel.
  "Conectar planilha" passa a ser necessário só uma vez.
- 📊 **Escolha da planilha por lista, na tela 🤖 Com planilha.** O Amigo detecta as
  planilhas abertas no Excel e mostra as abas da que for escolhida; se a
  planilha não estiver aberta, "Procurar arquivo..." abre o seletor. Basta
  clicar na planilha, na aba, informar a "Linha inicial" e clicar em
  "Conectar planilha" (que já grava a escolha). A lista é atualizada ao entrar na
  tela (ou em "Atualizar a lista"). A tela Parâmetros ficou só com data, processo,
  mês e os textos das automações.
- 🩺 **Diagnóstico geral em segundo plano (todas as automações).** Qualquer erro
  de qualquer automação grava sozinho, na pasta `diagnostico/`, um relatório com
  o erro, onde no código aconteceu, as últimas mensagens do log, os tempos por
  etapa e a **possível causa e o que fazer**, mais foto e HTML da tela do SIGEF
  naquele momento. Não muda o comportamento das automações. Tudo que tem mais de
  **1 dia é apagado sozinho** (ao abrir o programa e a cada hora). Limite de 25
  capturas por execução, para não pesar.
- ⏭ **Linhas já feitas são puladas sem abrir o SIGEF.** Na CE, NL, PP, PP Ordem
  Cronológica e Gerar OB, se a coluna de resultado da linha já tem o número do
  documento daquela etapa (ex: `2026NL001234`), a linha é pulada direto. Texto de
  erro ou "SIMULADO" na coluna não conta. Para refazer uma linha, apague o número.
- 🔁 **Refazer as linhas com erro.** Ao final de cada automação, o painel lista as
  linhas que deram erro e a causa de cada uma (com o que fazer), e o botão
  "Refazer as N linha(s) com erro", no quadro Andamento, roda a mesma automação
  só nelas. O resultado vai para a planilha como sempre; se der erro de novo, uma
  janela mostra a causa de cada linha.
- 🖱 **A roda do mouse não troca mais a opção das caixas de seleção** (ex: motivo
  e natureza da PP Ordem Cronológica): em cima delas, a roda rola a tela.
- 🌐 O Chrome aberto pelo botão "Abrir Chrome (SIGEF)" não atrasa mais as janelas
  que ficam atrás (popups do SIGEF).
- ⏲ **Cronômetro por etapa.** Ao final de cada automação, o painel mostra onde o
  tempo foi gasto (maiores primeiro), inclusive quantas vezes a espera da rede
  esgotou o teto. Serve para decidir o que otimizar com números reais.
- 🚀 **Esperas mais curtas:** a "calma" da página conta desde que ela terminou de
  carregar (não espera de novo uma página que já estava parada); as consultas de
  espera começam em 0,03 s; o `networkidle` tem teto de 2 s; o marcar de caixas
  da OB não espera mais 150 ms parado; e a seleção de combos (`select_option`)
  espera só o necessário para o que o combo faz (nada, a recarga real, ou a
  espera completa).
- 🌐 **Botão "Abrir Chrome (SIGEF)" na tela Início.** Abre o Chrome em modo
  debug (o que as automações precisam) já em
  `http://sigef.sefin.ro.gov.br/sigef/SIGEFPortal.html?p=1`, para entrar com a
  conta e a senha. Usa um perfil próprio do Chrome (o Chrome recente ignora o
  modo debug no perfil normal), então o login fica guardado entre as aberturas.
  Se um Chrome em modo debug já estiver aberto, só abre o SIGEF numa aba nova.
- ⏱ **PP Ordem Cronológica** (automação nº 11): a PP pelo caminho "Obedece
  Ordem Cronológica", justificando a quebra da ordem (motivo, data e texto
  definidos nos Parâmetros). Depois de confirmar a justificativa, o programa
  **fecha a janela dela clicando em "Fechar"** (se o botão não aparecer, o programa fecha a janela), volta para a tela principal e, em vez de ir direto para
  a aba Confirmação, passa pela **aba REINF**: escolhe a **natureza do rendimento**
  (definida nos Parâmetros) e marca o motivo de não retenção do IRRF como
  **9 - Outros**; só então clica em Confirmação. Veja "Configuração" abaixo.
  Se a tela da justificativa não responder ou a janela não fechar, o programa grava
  a evidência (relatório, foto da tela e HTML) na pasta `diagnostico/`, ao lado do
  programa — envie esses arquivos para análise.
- 🚫 **Cancelar NL** (automação nº 12): cancela a NL de cada linha na tela
  "Cancelar Liquidação de Despesa Certificada". Pesquisa a CE (coluna I),
  **confere a NL (coluna J) e o Valor Líquido (coluna H)** na grade do SIGEF e só
  então marca a NL; se não conferir, nada é cancelado, o motivo vai para a coluna
  de resultado e a automação segue para a próxima linha. O **motivo** do
  cancelamento (padrão `0014`, com mudança automática para a 2ª página da tabela
  de motivos quando o código está lá) e a **observação** (vazia = o texto que o
  próprio SIGEF preenche para o motivo) são escolhidos em Parâmetros > Cancelar NL.
  Funciona na planilha (com o modo simulação, que para antes de "Incluir") e na
  tela **Sem planilha**, no quadro "⑥ Cancelar uma NL". O resultado vai para uma
  nova coluna das Colunas Retráteis (padrão **O**).
- 🗑 **Apagar CE** (automação nº 13, "Cancelar CE" no Relatório): apaga a CE de
  cada linha na tela "Cancelar Saldo de Despesa Certificada". Preenche a unidade
  gestora (160001) e a gestão (1), pesquisa a CE lida da coluna **I**, marca a
  caixa "Inativo" (conferindo que ficou marcada) e confirma. Se o SIGEF não achar
  a CE, ou recusar, **nada é apagado**: o motivo vai para a coluna de resultado e
  a automação segue para a próxima linha. A célula da CE na planilha **não é
  apagada** — o resultado ("CE ... cancelada" ou o motivo) vai para uma nova coluna
  das Colunas Retráteis (padrão **P**). No modo simulação ela pesquisa e marca a
  caixa, mas para antes de confirmar. Também funciona na tela **Sem planilha**,
  no quadro "⑦ Apagar uma CE".
- 🛡 A leitura do Excel agora tenta de novo quando ele está ocupado (ex: uma
  célula em edição), em vez de devolver a planilha "vazia".

## Novidades da versão 7.0

- 🗓 **Virada de ano automática.** As telas do SIGEF mudam de endereço todo
  ano (`/SIGEF2026/` → `/SIGEF2027/`). O ano agora sai da **Data** dos
  Parâmetros (Data `15012027` → SIGEF2027) e os documentos passam a sair como
  `2027CE…`, `2027NL…`, `2027PP…`, `2027OB…` sem mexer no código. Para casos
  especiais (ex: lançar em janeiro ainda no exercício anterior) existe o campo
  **"Ano do SIGEF (exercício)"** nos Parâmetros. Abas antigas do navegador de
  outro exercício não são mais reaproveitadas por engano.
- 🧪 **Modo simulação.** Marque "Modo simulação" no painel lateral: a
  automação abre o SIGEF de verdade, preenche e confere tudo, mas **para antes
  do botão final** — nada é gerado. No lugar do número, a planilha (ou a tela
  do Sem planilha) recebe `SIMULADO ✓ …` ou `SIMULADO ✗ motivo`. As etapas
  seguintes pulam linhas simuladas, e a simulação não entra nas Estatísticas.
- ⏹ **Botão Parar + andamento.** Nas automações da planilha aparece
  "linha X de Y" e o botão **"Parar depois da linha atual"** — a automação
  termina a linha em andamento e para com segurança.
- 📝 **Textos de observação personalizáveis** (CE e OB), nos Parâmetros e no
  Sem planilha: use o texto padrão ou escreva o seu, com as marcações
  `{mes}` e `{processo}` e uma prévia ao vivo.
- ✅ **Testes automáticos** (`rodar_testes.bat`), com um "SIGEF de mentira"
  que confere CE, NL, PP, OB, simulação, Parar e a virada de ano sem abrir o
  SIGEF nem o Excel.
- 🗂 Projeto versionado em **Git**. O `historico.json` (base do Relatório e
  das Estatísticas) também: depois de cada automação o programa grava um
  commit só desse arquivo, em segundo plano (sem Git instalado, ele só
  segue normalmente). Nada é enviado para a internet sozinho.

## O que o sistema automatiza

| # | Automação | O que faz |
|---|---|---|
| 1 | **CE** | Lança uma Despesa Certificada no SIGEF. |
| 2 | **Raspar CE** | Recupera o número de uma CE já lançada. |
| 3 | **NL** | Liquida a Despesa Certificada (gera a Nota de Lançamento). |
| 4 | **Raspar NL** | Recupera o número de uma NL já gerada. |
| 5 | **PP** | Prepara o pagamento (Preparação de Pagamento). |
| 6 | **Raspar PP** | Recupera o número de uma PP já gerada. |
| 7 | **Raspar contas** | Confere banco/agência/conta gravados no SIGEF. |
| 8 | **Ordem Bancária em lote** | Gera a Ordem Bancária, juntando até 30 PPs em cada OB. |
| 9 | **Raspar OB** | *(reservado — ainda não implementado)* |
| 10 | **Confirmar OB** | *(ainda não implementado)* |
| 11 | **PP Ordem Cronológica** | A mesma PP, mas pelo caminho *Obedece Ordem Cronológica*: justifica a quebra da ordem (motivo + data + texto) antes de seguir; depois preenche a aba REINF (natureza do rendimento + motivo de não retenção do IRRF 9). |
| 12 | **Cancelar NL** | Cancela a NL (confere NL e valor líquido antes), com o motivo e a observação definidos nos Parâmetros. Fora da cadeia: usa a CE, a NL e o valor já na planilha. |
| 13 | **Apagar CE** (Cancelar CE) | Apaga a CE lida da coluna da CE (marca "Inativo" e confirma). Não apaga a célula da planilha: o resultado vai para a coluna P. Fora da cadeia. |
| 14 | **Ordem Bancária unitária** | A mesma Ordem Bancária, com as mesmas conferências (PP, CPF e valor), mas 1 OB para cada PP. |

As automações formam uma cadeia: **CE → NL → PP → Raspar contas → OB**.
Cada etapa lê, da planilha, o número gerado pela etapa anterior.

## Colunas Retráteis

O sistema **não exige um layout fixo de planilha**. No menu principal,
em **"Configurar colunas"**, você escolhe em qual coluna está (ou deve
ser salvo) cada dado — uma tabela visual mostra o layout atual e bloqueia
qualquer tentativa de colocar dois dados na mesma coluna, pedindo para
corrigir antes de salvar. O padrão de fábrica é:

| Coluna | Dado |
|---|---|
| B | CPF do credor/favorecido |
| D | Nota de Empenho |
| E | Banco |
| F | Agência |
| G | Conta |
| H | Valor |
| I | CE (gerada pela CE; lida pela NL/Raspar PP) |
| J | NL (gerada pela NL; lida pela PP/Raspar PP) |
| K | PP (gerada pela PP; lida pela Raspar contas/Gerar OB) |
| L | OB (gerada pela Gerar OB) |
| M | Observação da Raspar PP / Resultado da Raspar contas |
| N | Conferência da Raspar contas |
| O | Resultado do Cancelar NL (NL cancelada, ou o motivo de não ter cancelado) |
| P | Resultado do Apagar CE (CE cancelada, ou o motivo de não ter apagado) |

## Estrutura do projeto

```
Amigo/
├── Amigo.bat                   # atalho de duplo clique (abre a interface gráfica)
├── Amigo.exe                   # aplicativo empacotado (não versionado - gerado por build_exe.bat)
├── build_exe.bat               # gera o Amigo.exe (PyInstaller), sozinho, sem perguntas
├── rodar_testes.bat            # roda os testes automáticos
├── main.py                     # ponto de entrada do modo terminal (python main.py)
├── main_gui.py                 # ponto de entrada da interface gráfica (python main_gui.py)
├── config.json                 # sua configuração local (não versionado)
├── config.example.json         # modelo de config.json
├── requirements.txt
├── tests/                      # testes automáticos (SIGEF de mentira em tests/sigef_falso.py)
└── amigo/
    ├── log.py                  # mensagens padronizadas (terminal + interface gráfica)
    ├── constantes.py           # URLs do SIGEF (com o ano do exercício), timeouts, regex
    ├── execucao.py             # modo simulação, botão Parar e andamento (linha X de Y)
    ├── observacoes.py          # textos de observação da CE e da OB (padrão ou personalizado)
    ├── playwright_compat.py    # import do Playwright com fallback
    ├── colunas.py              # "Colunas Retráteis": layout configurável
    ├── config_io.py            # leitura/gravação crua de config.json
    ├── config.py               # parâmetros gerais + menus de configuração (terminal)
    ├── setup_dependencias.py   # checa/baixa automaticamente o que faltar (interface gráfica)
    ├── gui.py                  # interface gráfica (Tkinter)
    ├── excel.py                # conectar/ler/gravar no Excel (COM)
    ├── navegador.py            # utilidades genéricas do Playwright
    ├── utils.py                # formatação de CPF, valores, documentos
    ├── relatorio.py            # histórico de execuções (historico.json) - aba "Relatório"
    ├── historico_git.py        # commit automático do historico.json no Git
    ├── estatisticas.py         # tempo economizado x tempo manual, projeção de escala - aba "Estatísticas"
    ├── ordem_cronologica.py    # parâmetros e validação da PP Ordem Cronológica (motivo da quebra, texto, natureza do rendimento)
    ├── cancelar_nl.py          # parâmetros e validação do Cancelar NL (motivo, observação)
    ├── lancamento_manual.py    # CE -> NL -> PP -> OB com dados digitados, sem planilha - aba "Lançamento Manual"
    ├── menu.py                 # menu principal e execução das automações (terminal)
    └── automacoes/
        ├── ce.py                 # CE + Raspar CE
        ├── nl.py                 # NL + Raspar NL
        ├── cancelar_nl.py        # Cancelar NL
        ├── cancelar_ce.py        # Apagar CE (Cancelar CE)
        ├── pp.py                 # PP + PP Ordem Cronológica + Raspar PP
        ├── raspar_contas.py      # Raspar contas
        └── ob.py                 # Gerar OB, Raspar OB, Confirmar OB
```

## Requisitos

- Windows, com o **Microsoft Excel** instalado.
- Python 3.10+.
- Acesso ao SIGEF (rede/VPN da instituição).

## Instalação

### Opção 1 — Executável (`Amigo.exe`)

Dê dois cliques em **`Amigo.exe`**. Não precisa ter Python instalado nem
rodar nenhum comando — o executável já leva tudo que o programa precisa
para abrir a interface gráfica. Na primeira vez que uma automação for
usada, ele mesmo baixa o navegador do Playwright, se ainda não estiver
presente.

Se `Amigo.exe` ainda não existir nesta pasta (ex: acabou de clonar o
repositório), gere-o dando dois cliques em **`build_exe.bat`** — ele
instala o PyInstaller e as dependências do projeto, empacota tudo e deixa
o `Amigo.exe` pronto nesta mesma pasta (esse passo precisa de Python
instalado só na máquina que vai *gerar* o executável; a máquina que vai
só *usar* o `Amigo.exe` pronto não precisa).

### Opção 2 — Interface gráfica via Python

Dê dois cliques em **`Amigo.bat`**. Na primeira vez, o próprio aplicativo
baixa e instala tudo que faltar (pacotes Python, navegador do Playwright)
antes de abrir a janela principal — não é preciso rodar nenhum comando.
Só é necessário ter o **Python instalado** no computador (o `Amigo.bat`
avisa e indica onde baixar, caso não encontre).

### Opção 3 — Terminal / manual

```bash
pip install -r requirements.txt
playwright install chromium
```

## Configuração

Na primeira execução, `config.json` é criado automaticamente com valores
padrão (o mesmo formato de `config.example.json`). Você também pode
copiar `config.example.json` para `config.json` e preencher à mão:

| Campo | Descrição |
|---|---|
| `data` | Data de referência das automações (ex: `30062026`). |
| `processo` | Número do processo administrativo. |
| `mes_referencia` | Mês de referência (**sempre o mês anterior**). |
| `numero_documento` | "Número Documento" da CE (até 20 letras). Vazio = usa o mês referência, como antes. O mês referência continua indo para o Mês de competência e para as observações. Vale também para o ✍ Sem planilha. |
| `linha_inicial` | Primeira linha da planilha a ser lida. |
| `caminho_planilha` | Caminho completo do arquivo `.xlsx`. |
| `aba_planilha` | Nome da aba (vazio = usa a 1ª). |
| `colunas` | Layout de colunas (ver "Colunas Retráteis" acima). |
| `ano_sigef` | Ano do exercício do SIGEF (vazio = usa o ano da `data`). |
| `observacao_ce` | Texto de observação da CE (vazio = texto padrão). Aceita `{mes}` e `{processo}`. |
| `observacao_ob` | Texto de observação da OB (vazio = texto padrão). Aceita `{mes}` e `{processo}`. |
| `pp_oc_motivo` | PP Ordem Cronológica: código do motivo da quebra (`0001` a `0006`). Obrigatório para essa automação. |
| `pp_oc_justificativa` | PP Ordem Cronológica: texto da justificativa (até 400 letras; aceita `{mes}` e `{processo}`). Obrigatório para essa automação. |
| `pp_oc_natureza_rendimento` | PP Ordem Cronológica: natureza do rendimento da aba REINF, com 5 números (ex: `17099` = Demais serviços, `14002` = Prêmios...). Obrigatório para essa automação; o programa confere se o código existe na grade do SIGEF. |
| `cancelar_nl_motivo` | Cancelar NL: código do motivo do cancelamento (padrão `0014`; vazio também usa `0014`). |
| `cancelar_nl_observacao` | Cancelar NL: texto da observação (vazio = o texto que o SIGEF preenche para o motivo; aceita `{mes}` e `{processo}`). |

A **PP Ordem Cronológica** usa a `data` acima como data de publicação da justificativa.
Os três campos `pp_oc_*` ficam na aba *Parâmetros* (cartão "PP Ordem Cronológica") e só
valem para essa automação. No modo simulação ela preenche tudo, mas para antes de
confirmar a justificativa (a aba REINF não é tocada na simulação).

## Uso

**Interface gráfica** (janela com botões, recomendado para o dia a dia):

```bash
python main_gui.py
```
ou dois cliques em `Amigo.bat`. A janela abre na tela **Início** (botão para abrir
o Chrome do SIGEF e a escolha entre lançar com ou sem planilha) e tem um menu lateral com as telas — **Automações**
(conectar a planilha e rodar cada etapa), **Lançamento Manual** (ver
abaixo), **Parâmetros** (data, processo,
mês de referência e textos; a planilha, a aba e a linha inicial ficam em **Automações**), **Colunas Retráteis**
(a mesma tabela do modo terminal, com os campos em conflito destacados em
vermelho e o botão "Salvar colunas" bloqueado até corrigir), **Estatísticas**
(tempo economizado com a automação frente a uma estimativa de tempo manual
ajustável, e uma projeção de tempo para volumes maiores de itens — dados
para embasar um estudo de implementação em larga escala) e **Relatório**
(quantas CE/NL/PP/OB foram feitas por mês) — mais um painel de log
embaixo, sempre visível.

### Lançamento Manual (sem planilha)

Alternativa à planilha: na aba **Lançamento Manual** o usuário digita, para
cada pessoa, CPF, Nota de Empenho, Banco, Agência, Conta e Valor (ex:
`1400` = R$ 1.400,00). Cada campo é conferido e padronizado na hora (CPF
com dígito verificador, NE no formato do SIGEF, valor em reais etc.), e o
programa faz **CE → NL → PP → OB, uma pessoa de cada vez**: a CE gerada é
usada na NL, a NL na PP e a PP na OB (1 OB por pessoa).

- **Nada é salvo**: nem na planilha, nem em arquivo, nem no histórico do
  Relatório/Estatísticas. Os 4 números aparecem na tabela "Resultados", com
  o botão "Copiar resultados" (cola direto no Excel/Word).
- Se uma pessoa parar em alguma etapa, o motivo aparece ao clicar na linha,
  e "Tentar de novo as que pararam" continua da etapa em que parou, sem
  refazer (nem duplicar no SIGEF) as anteriores.
- Usa exatamente as mesmas automações da planilha, com uma "planilha em
  memória" (`lancamento_manual.PlanilhaVirtual`) — a automação normal da
  planilha não muda. Só 1 automação usa o navegador do SIGEF por vez: enquanto
  uma roda, os botões da outra ficam bloqueados.
- No quadro **⑥ Cancelar uma NL** dá para cancelar uma NL que já existe (CE, NL e
  valor líquido digitados, ou trazidos de uma pessoa dos Resultados), com o
  motivo e a observação escolhidos ali. É a mesma automação "Cancelar NL" da
  planilha e só cancela se a NL e o valor conferirem no SIGEF.
- No quadro **⑦ Apagar uma CE** dá para apagar uma CE que já existe (número digitado, ou
  trazido de uma pessoa dos Resultados). É a mesma automação "Apagar CE" da planilha.
- Tem **parâmetros próprios** (Data, Processo e Mês referência, no mesmo
  formato da aba **Parâmetros**), guardados à parte em `config.json`
  (chave `parametros_lancamento_manual`) — não alteram os da planilha.

**Modo terminal** (equivalente, por menus numerados):

```bash
python main.py
```

Em ambos os modos: configurar parâmetros, executar uma automação, trocar
de planilha, mudar a linha inicial, configurar colunas e ver as
configurações atuais. As duas interfaces leem e gravam o mesmo
`config.json` e chamam exatamente as mesmas automações — é só uma questão
de preferência.

## Testes automáticos

Dê dois cliques em `rodar_testes.bat` (ou rode
`python -m unittest discover -s tests -t . -v`). Os testes **não** abrem o
SIGEF nem o Excel: usam um SIGEF de mentira (`tests/sigef_falso.py`) e uma
planilha em memória, e conferem as automações CE/NL/PP/OB (normal e
simulação), o botão Parar, o andamento, a virada de ano, os textos de
observação, a padronização dos dados, a cadeia do Sem planilha, as
Estatísticas e as Colunas Retráteis, a PP Ordem Cronológica, o Cancelar NL, o Apagar CE, a releitura
automática da planilha, a lista de planilhas/abas e a abertura do Chrome.

## Licença

Copyright (c) 2026 **Pedro Henrique Carpina Farias Alves**. Todos os
direitos reservados.

Software **proprietário**: é proibido copiar, modificar, distribuir,
publicar ou usar este programa sem autorização prévia e por escrito do
titular. Os termos completos estão em [`LICENSE`](LICENSE).

As bibliotecas de terceiros usadas pelo programa (Python, Tkinter,
Playwright, pywin32, PyInstaller) seguem as próprias licenças - veja
[`THIRD-PARTY-NOTICES.md`](THIRD-PARTY-NOTICES.md).
