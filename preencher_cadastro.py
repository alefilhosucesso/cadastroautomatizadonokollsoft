"""
Preenche o cadastro no sistema a partir da planilha gerada pelo cadastro_empresas.py.

Uso:
    python preencher_cadastro.py [planilha]

    Sem argumento, usa o ARQUIVO_SAIDA definido no config.py.

ANTES DE RODAR:
    1. Preencha as coordenadas no config.py (use o pegar_coordenadas.py).
    2. Deixe MODO_TESTE = True nas primeiras vezes (preenche mas nao salva).
    3. Deixe a tela do sistema JA NO CADASTRO NOVO, em branco, pronta para
       digitar - o programa nao clica em "Novo Cadastro" antes da primeira
       empresa, so entre uma empresa e a seguinte.
    4. Nao mexa no mouse nem no teclado enquanto estiver rodando.

PARA ABORTAR: jogue o mouse no canto superior esquerdo da tela.
"""

import logging
import sys
import time
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

import config

try:
    import pyautogui
except ImportError:
    print("pyautogui nao instalado. Rode: pip install pyautogui")
    sys.exit(1)

logger = logging.getLogger("preencher_cadastro")

# Jogar o mouse no canto da tela aborta o programa.
pyautogui.FAILSAFE = True


def configurar_log() -> Path:
    pasta = Path(config.PASTA_LOGS)
    pasta.mkdir(exist_ok=True)
    arquivo_log = pasta / f"preencher_cadastro_{datetime.now():%Y%m%d_%H%M%S}.log"

    logger.setLevel(logging.INFO)
    formato = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S")

    handler_arquivo = logging.FileHandler(arquivo_log, encoding="utf-8")
    handler_arquivo.setFormatter(formato)
    logger.addHandler(handler_arquivo)

    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, OSError):
        pass

    handler_console = logging.StreamHandler(sys.stdout)
    handler_console.setFormatter(logging.Formatter("%(message)s"))
    logger.addHandler(handler_console)

    return arquivo_log


def so_numeros(texto: str) -> str:
    return "".join(ch for ch in str(texto) if ch.isdigit())


def formatar_valor(campo: str, valor) -> str:
    """Ajusta o valor conforme o campo antes de digitar."""
    texto = "" if valor is None else str(valor).strip()

    if campo == "cnpj":
        num = so_numeros(texto)
        if len(num) == 14 and config.CNPJ_COM_MASCARA:
            return f"{num[0:2]}.{num[2:5]}.{num[5:8]}/{num[8:12]}-{num[12:14]}"
        return num

    if campo == "cep":
        num = so_numeros(texto)
        if len(num) == 8 and config.CEP_COM_MASCARA:
            return f"{num[0:5]}-{num[5:8]}"
        return num

    if campo == "inscricao_estadual":
        return so_numeros(texto) or texto

    return texto


def converter_regime(valor: str) -> str | None:
    """Converte o nome do regime da Receita para o codigo do sistema.

    Retorna None quando nao da para determinar (a empresa e entao pulada).
    """
    chave = (valor or "").strip().upper()
    if chave in config.REGIME_TRIBUTARIO_DE_PARA:
        return config.REGIME_TRIBUTARIO_DE_PARA[chave]
    return config.REGIME_PADRAO


def ler_planilha(caminho: Path) -> list[dict]:
    ws = load_workbook(caminho).active
    linhas = list(ws.iter_rows(values_only=True))
    if len(linhas) < 2:
        return []

    # Liga o titulo da coluna na planilha com o nome interno do campo.
    titulos = {
        "cnpj": "cnpj",
        "razao social": "razao_social",
        "cep": "cep",
        "numero": "numero",
        "regime tributario": "regime_tributario",
        "inscricao estadual": "inscricao_estadual",
        "observacao": "observacao",
    }

    cabecalho = [titulos.get(str(c or "").strip().lower(), str(c or "")) for c in linhas[0]]
    return [dict(zip(cabecalho, linha)) for linha in linhas[1:]]


def digitar_campo(definicao: dict, valor: str) -> None:
    """Clica no campo e digita o valor."""
    coordenada = definicao.get("coordenada")
    if not coordenada:
        raise ValueError(f"Falta a coordenada do campo '{definicao['campo']}' no config.py")

    pyautogui.click(*coordenada)

    # Limpa o que estiver no campo antes de digitar.
    pyautogui.hotkey("ctrl", "a")
    pyautogui.press("delete")
    pyautogui.write(valor, interval=config.INTERVALO_DIGITACAO)

    if definicao.get("enter_apos"):
        pyautogui.press("enter")

    time.sleep(definicao.get("pausa_apos", 0.3))


def salvar_cadastro() -> None:
    if not config.COORDENADA_SALVAR:
        raise ValueError("Configure COORDENADA_SALVAR no config.py")
    pyautogui.click(*config.COORDENADA_SALVAR)
    time.sleep(config.PAUSA_APOS_SALVAR)


def abrir_novo_cadastro() -> None:
    if not config.COORDENADA_NOVO_CADASTRO:
        raise ValueError("Configure COORDENADA_NOVO_CADASTRO no config.py")
    pyautogui.click(*config.COORDENADA_NOVO_CADASTRO)
    time.sleep(config.PAUSA_APOS_SALVAR)


def selecionar_regime(definicao: dict, codigo: str) -> None:
    """O dropdown do regime nao aceita digitacao: abre a lista e clica na opcao."""
    coordenada = definicao.get("coordenada")
    if not coordenada:
        raise ValueError("Falta a coordenada do campo regime_tributario no config.py")

    opcao = config.REGIME_OPCOES_COORDENADA.get(codigo)
    if not opcao:
        raise ValueError(
            f"Falta a coordenada da opcao '{codigo}' em REGIME_OPCOES_COORDENADA no config.py"
        )

    pyautogui.click(*coordenada)          # abre a lista
    time.sleep(config.PAUSA_ABRIR_DROPDOWN)
    pyautogui.click(*opcao)               # escolhe a opcao (a lista fecha sozinha)
    time.sleep(definicao.get("pausa_apos", 0.3))


def preencher_ie_isento(definicao: dict) -> None:
    """Empresa sem IE: escreve ISENTO e, no campo seguinte, o codigo de isento."""
    digitar_campo(definicao, config.IE_TEXTO_QUANDO_ISENTO)

    pyautogui.press("tab")
    pyautogui.hotkey("ctrl", "a")
    pyautogui.press("delete")
    pyautogui.write(config.IE_CODIGO_QUANDO_ISENTO, interval=config.INTERVALO_DIGITACAO)
    time.sleep(definicao.get("pausa_apos", 0.3))


def preencher_empresa(empresa: dict) -> bool:
    """Preenche os campos. Retorna True se a empresa entrou como isenta de IE."""
    isento = False

    for definicao in config.CAMPOS_CADASTRO:
        campo = definicao["campo"]
        valor = empresa.get(campo, "")

        if campo == "regime_tributario":
            selecionar_regime(definicao, converter_regime(valor))
            continue

        valor = formatar_valor(campo, valor)

        if campo == "inscricao_estadual" and not valor:
            preencher_ie_isento(definicao)
            isento = True
            continue

        digitar_campo(definicao, valor or "")

    return isento


def validar_config() -> list[str]:
    """Confere o que falta preencher no config.py antes de mexer no mouse."""
    problemas = []

    faltando = [d["campo"] for d in config.CAMPOS_CADASTRO if not d.get("coordenada")]
    if faltando:
        problemas.append("Faltam coordenadas dos campos: " + ", ".join(faltando))

    sem_opcao = [cod for cod, coord in config.REGIME_OPCOES_COORDENADA.items() if not coord]
    if sem_opcao:
        problemas.append(
            "Faltam as coordenadas das opcoes do dropdown de regime: "
            + ", ".join(sem_opcao)
            + " (rode o pegar_coordenadas.py)"
        )

    # As coordenadas so valem na tela em que foram capturadas.
    esperada = getattr(config, "RESOLUCAO_TELA", None)
    if esperada:
        atual = tuple(pyautogui.size())
        if tuple(esperada) != atual:
            problemas.append(
                f"Tela diferente: as coordenadas foram capturadas em {esperada[0]}x{esperada[1]} "
                f"e este PC esta em {atual[0]}x{atual[1]}. "
                "Rode o pegar_coordenadas.py neste PC antes de continuar."
            )

    if not config.MODO_TESTE:
        if not config.COORDENADA_SALVAR:
            problemas.append("Falta a coordenada do botao Salvar (COORDENADA_SALVAR)")
        if not config.COORDENADA_NOVO_CADASTRO:
            problemas.append("Falta a coordenada do botao Novo Cadastro (COORDENADA_NOVO_CADASTRO)")

    return problemas


def main() -> None:
    arquivo_log = configurar_log()
    logger.info(f"Log desta execucao: {arquivo_log.resolve()}")

    planilha = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(config.ARQUIVO_SAIDA)
    if not planilha.exists():
        logger.error(f"Planilha nao encontrada: {planilha}. Rode antes o cadastro_empresas.py")
        sys.exit(1)

    problemas = validar_config()
    if problemas:
        logger.error("Configuracao incompleta no config.py:")
        for p in problemas:
            logger.error(f"  - {p}")
        sys.exit(1)

    empresas = ler_planilha(planilha)
    if not empresas:
        logger.error(f"Nenhuma empresa encontrada em {planilha}")
        sys.exit(1)

    # So preenche quem tem os dados minimos.
    validas, puladas = [], []
    for e in empresas:
        if not e.get("razao_social"):
            puladas.append((e.get("cnpj"), "sem dados da Receita"))
        elif converter_regime(e.get("regime_tributario")) is None:
            puladas.append((e.get("cnpj"), f"regime nao mapeado: {e.get('regime_tributario')}"))
        else:
            validas.append(e)

    for cnpj, motivo in puladas:
        logger.warning(f"PULADA {cnpj}: {motivo}")

    if not validas:
        logger.error("Nenhuma empresa apta para cadastro.")
        sys.exit(1)

    if config.MODO_TESTE:
        logger.info("MODO_TESTE ligado: vai preencher os campos mas NAO vai salvar.")

    logger.info(f"{len(validas)} empresa(s) para cadastrar.")
    logger.info("ATENCAO: deixe a tela do sistema JA NO CADASTRO NOVO, em branco.")
    logger.info(f"Comecando em {config.PAUSA_ANTES_DE_INICIAR}s... (mouse no canto da tela aborta)")
    time.sleep(config.PAUSA_ANTES_DE_INICIAR)

    total = len(validas)
    sucesso = 0

    for i, empresa in enumerate(validas, start=1):
        cnpj = empresa.get("cnpj")
        try:
            isento = preencher_empresa(empresa)
            marca_ie = " | IE: ISENTO" if isento else ""

            if config.MODO_TESTE:
                logger.info(f"[{i}/{total}] {cnpj} preenchido (nao salvo - MODO_TESTE){marca_ie}")
                logger.info("Confira a tela. Encerrando para voce validar o resultado.")
                break

            salvar_cadastro()
            sucesso += 1
            logger.info(f"[{i}/{total}] {cnpj} -> cadastrado e salvo{marca_ie}")

            if i < total:
                abrir_novo_cadastro()

        except pyautogui.FailSafeException:
            logger.error(f"Abortado pelo usuario durante {cnpj} (mouse no canto da tela).")
            break
        except Exception as exc:
            logger.error(f"[{i}/{total}] {cnpj} -> ERRO: {exc}")
            logger.error("Parando para evitar preencher a tela errada. Confira o sistema.")
            break

    if not config.MODO_TESTE:
        logger.info(f"Concluido: {sucesso} de {total} cadastrado(s).")


if __name__ == "__main__":
    main()
