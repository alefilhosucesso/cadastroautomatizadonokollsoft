"""
Configuracoes do programa de cadastro de empresas.

Este e o UNICO arquivo que voce precisa editar no dia a dia.
O cadastro_empresas.py le tudo daqui.
"""

# ---------------------------------------------------------------------------
# ARQUIVOS
# ---------------------------------------------------------------------------

# Arquivo .txt com a lista de CNPJs (um por linha, com ou sem pontuacao).
ARQUIVO_ENTRADA = "cnpjs.txt"

# Planilha .xlsx que sera gerada com o resultado.
ARQUIVO_SAIDA = "cadastro_empresas_resultado.xlsx"

# Pasta onde os arquivos de log sao gravados (um por execucao).
PASTA_LOGS = "logs"


# ---------------------------------------------------------------------------
# FONTES DE DADOS DA RECEITA (Razao Social, CEP, Numero, Regime Tributario)
# ---------------------------------------------------------------------------
# O programa tenta as fontes NA ORDEM abaixo. Se a primeira estiver com limite
# de trafego, ele passa para a proxima automaticamente, em vez de ficar esperando.
# Todas retornam o mesmo formato de dados, entao pode reordenar a vontade.
#
#   brasilapi     -> rapida, mas com limite de consultas por minuto bem baixo
#   minhareceita  -> fonte upstream, mais lenta porem com limite mais generoso
#   cnpjws        -> alternativa publica (limite aproximado de 3 consultas/minuto)
#   receitaws     -> limite baixo (3 por minuto), mas e a que melhor informa se a
#                    empresa e optante do Simples. Fica por ultimo: so entra
#                    quando as outras nao souberem dizer o regime.
#
# Para desativar uma fonte, basta remover (ou comentar) a linha dela.
FONTES_RECEITA = [
    "brasilapi",
    "minhareceita",
    "cnpjws",
    "receitaws",
]

URLS_RECEITA = {
    "brasilapi": "https://brasilapi.com.br/api/cnpj/v1/{cnpj}",
    "minhareceita": "https://minhareceita.org/{cnpj}",
    "cnpjws": "https://publica.cnpj.ws/cnpj/{cnpj}",
    "receitaws": "https://receitaws.com.br/v1/cnpj/{cnpj}",
}


# ---------------------------------------------------------------------------
# INSCRICAO ESTADUAL
# ---------------------------------------------------------------------------

# Consultar Inscricao Estadual? Deixe False para pular essa etapa
# (fica mais rapido, e a coluna sai em branco para preencher a mao).
BUSCAR_INSCRICAO_ESTADUAL = True

# ATENCAO: esta NAO e uma API oficial. E o endpoint interno do site
# inscricaoestadualfacil.com.br. Pode falhar ou mudar sem aviso, entao
# confira a IE antes de usar em um cadastro oficial.
URL_INSCRICAO_ESTADUAL = "https://www.inscricaoestadualfacil.com.br/api/Sefaz/{cnpj}?uf={uf}"


# ---------------------------------------------------------------------------
# VELOCIDADE E TENTATIVAS
# ---------------------------------------------------------------------------

# Tempo maximo (segundos) de espera por resposta de cada site.
TIMEOUT = 15

# Pausa (segundos) entre um CNPJ e o proximo.
# Aumente se estiver tomando muito bloqueio por trafego; diminua para ir mais rapido.
PAUSA_ENTRE_CNPJS = 2

# Quando uma fonte responde "trafego alto" (HTTP 429), quantos segundos esperar
# antes de tentar de novo NA MESMA fonte. Com 0 ele nao espera e ja pula direto
# para a proxima fonte da lista, que costuma ser bem mais rapido.
# Aumente (ex: 10) apenas se TODAS as fontes estiverem falhando por trafego.
ESPERA_APOS_BLOQUEIO = 0

# Numero maximo de tentativas por fonte antes de passar para a proxima.
TENTATIVAS_POR_FONTE = 2


# ---------------------------------------------------------------------------
# PREENCHIMENTO AUTOMATICO (PYAUTOGUI) - usado pelo preencher_cadastro.py
# ---------------------------------------------------------------------------

# SEGURANCA: com True o programa preenche os campos mas NAO salva, para voce
# conferir se esta tudo certo. Deixe True nos primeiros testes.
MODO_TESTE = False

# Resolucao da tela em que as coordenadas abaixo foram capturadas.
# O pegar_coordenadas.py preenche isso sozinho. Serve para o programa avisar
# caso voce rode em outro PC ou com outra resolucao, onde as coordenadas
# apontariam para o lugar errado. Deixe None para nao conferir.
RESOLUCAO_TELA = (1600, 900)

# Ordem em que os campos aparecem no sistema de destino.
# O programa clica direto em cada campo, na ordem abaixo.
#   campo       -> coluna da planilha
#   coordenada  -> (x, y) onde clicar. Pegue com o pegar_coordenadas.py.
#   enter_apos  -> apertar ENTER depois de digitar (o CEP precisa, para o
#                  sistema buscar o endereco sozinho)
#   pausa_apos  -> segundos de espera depois do campo (3s no CEP, que faz a busca)
CAMPOS_CADASTRO = [
    {"campo": "cnpj",               "coordenada": (617, 184), "enter_apos": False, "pausa_apos": 0.3},
    {"campo": "razao_social",       "coordenada": (801, 186), "enter_apos": False, "pausa_apos": 0.3},
    {"campo": "cep",                "coordenada": (979, 223), "enter_apos": True,  "pausa_apos": 5.0},
    {"campo": "numero",             "coordenada": (963, 247), "enter_apos": False, "pausa_apos": 0.3},
    {"campo": "regime_tributario",  "coordenada": (1052, 318), "enter_apos": False, "pausa_apos": 0.3},
    {"campo": "inscricao_estadual", "coordenada": (672, 355), "enter_apos": False, "pausa_apos": 0.3},
]

# Digitar CNPJ e CEP com mascara (00.000.000/0001-00 e 00000-000)
# ou apenas os numeros? Este sistema aceita so os numeros, sem ponto nem traco.
CNPJ_COM_MASCARA = False
CEP_COM_MASCARA = False

# O regime tributario e um dropdown por codigo no sistema de destino:
#   1 = Simples Nacional
#   3 = Regime Normal
# A Receita devolve os nomes do lado esquerdo; convertemos para o codigo.
# OBS: MEI esta como 1 por ser enquadrado no Simples Nacional. Se no seu sistema
# o MEI entrar como outro codigo, e so trocar aqui.
REGIME_TRIBUTARIO_DE_PARA = {
    "SIMPLES NACIONAL": "1",
    "MEI": "1",
    "REGIME NORMAL": "3",
    "LUCRO REAL": "3",
    "LUCRO PRESUMIDO": "3",
    "LUCRO ARBITRADO": "3",
    "ISENTO DO IRPJ": "3",
    "IMUNE DE IRPJ": "3",
}

# Codigo usado quando a Receita nao informa o regime (ou vem algo fora da lista).
# Deixe None para PULAR a empresa e registrar no log, em vez de chutar um regime.
REGIME_PADRAO = None

# O dropdown do regime nao aceita digitacao: e preciso clicar nele para abrir a
# lista e depois clicar na opcao. Aqui ficam as coordenadas de cada OPCAO, ja com
# a lista aberta. O pegar_coordenadas.py captura isso para voce.
REGIME_OPCOES_COORDENADA = {
    "1": (1000, 334),  # opcao "1 - Simples Nacional"
    "3": (1016, 363),  # opcao "3 - Regime Normal"
}

# Tempo (segundos) que a lista leva para abrir depois do clique no dropdown.
PAUSA_ABRIR_DROPDOWN = 1.0

# Quando a empresa NAO tem Inscricao Estadual, o sistema pede a palavra ISENTO
# no campo da IE e, no campo LOGO DEPOIS (alcancado com TAB), o codigo 2.
# Quando a IE existe, digita so o numero e nao mexe no campo seguinte.
IE_TEXTO_QUANDO_ISENTO = "ISENTO"
IE_CODIGO_QUANDO_ISENTO = "2"


# Botao que salva o cadastro (capturado pelo pegar_coordenadas.py).
COORDENADA_SALVAR = (905, 143)

# Botao que abre a tela de um novo cadastro, usado depois de salvar.
COORDENADA_NOVO_CADASTRO = (583, 143)

# Pausas do pyautogui (segundos).
PAUSA_ANTES_DE_INICIAR = 5   # tempo para voce deixar a tela do sistema aberta
PAUSA_APOS_SALVAR = 2.0      # espera o sistema gravar antes do proximo
INTERVALO_DIGITACAO = 0.02   # tempo entre cada tecla digitada
