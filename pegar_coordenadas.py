"""
Captura as coordenadas dos campos e grava direto no config.py.

Uso:
    python pegar_coordenadas.py

Como funciona:
    O programa pede um campo por vez, faz uma contagem regressiva e captura a
    posicao onde o mouse estiver quando zerar. Voce nao precisa clicar nem
    voltar para o terminal - so deixar o mouse parado em cima do campo.

ANTES DE COMECAR:
    Abra a tela de cadastro do sistema, MAXIMIZADA, do mesmo jeito que ela vai
    ficar na hora de rodar o preenchimento.
"""

import re
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path

try:
    import pyautogui
except ImportError:
    print("pyautogui nao instalado. Rode: pip install pyautogui")
    raise SystemExit(1)

CONFIG = Path(__file__).parent / "config.py"

SEGUNDOS_PARA_POSICIONAR = 5

# Mais tempo para as opcoes do dropdown: da para abrir a lista e so entao
# levar o mouse ate a opcao.
SEGUNDOS_PARA_DROPDOWN = 10

# Campos na mesma ordem do config.py, com um texto amigavel.
CAMPOS = [
    ("cnpj", "campo CNPJ"),
    ("razao_social", "campo Razao Social / Nome"),
    ("cep", "campo CEP"),
    ("numero", "campo Numero"),
    ("regime_tributario", "campo Regime Tributario"),
    ("inscricao_estadual", "campo Inscricao Estadual"),
]

# Botoes capturados depois dos campos.
BOTOES = [
    ("COORDENADA_SALVAR", "botao SALVAR"),
    ("COORDENADA_NOVO_CADASTRO", "botao NOVO CADASTRO"),
]

# Opcoes de dentro do dropdown de regime. Para capturar estas, a lista precisa
# estar ABERTA - o proprio programa avisa na hora.
OPCOES_REGIME = [
    ("1", "opcao '1 - Simples Nacional' (com a lista JA ABERTA)"),
    ("3", "opcao '3 - Regime Normal' (com a lista JA ABERTA)"),
]


def perguntar_sim_nao(pergunta: str) -> bool:
    while True:
        resposta = input(f"{pergunta} (s/n): ").strip().lower()
        if resposta in ("s", "sim"):
            return True
        if resposta in ("n", "nao", "não"):
            return False


def capturar(descricao: str, segundos: int = SEGUNDOS_PARA_POSICIONAR) -> tuple[int, int]:
    """Conta ate zero e captura onde o mouse estiver."""
    print(f"\n>> Posicione o mouse sobre o {descricao}")
    for restante in range(segundos, 0, -1):
        print(f"   capturando em {restante}... ", end="\r", flush=True)
        time.sleep(1)

    x, y = pyautogui.position()
    print(f"   capturado: ({x}, {y})                 ")
    return x, y


def capturar_com_confirmacao(descricao: str, segundos: int = SEGUNDOS_PARA_POSICIONAR) -> tuple[int, int]:
    while True:
        coord = capturar(descricao, segundos)
        if perguntar_sim_nao("   Esta certo?"):
            return coord
        print("   Vamos de novo.")


def gravar_no_config(campos: dict, botoes: dict, opcoes_regime: dict | None = None) -> None:
    texto = CONFIG.read_text(encoding="utf-8")

    for codigo, (x, y) in (opcoes_regime or {}).items():
        # Troca so a linha daquele codigo dentro de REGIME_OPCOES_COORDENADA.
        padrao = rf'(^\s*"{codigo}":\s*)(\([^)]*\)|None)(\s*,)'
        texto, trocas = re.subn(padrao, rf"\g<1>({x}, {y})\g<3>", texto, flags=re.MULTILINE)
        if trocas != 1:
            raise RuntimeError(f"Nao consegui atualizar a opcao de regime '{codigo}' no config.py")

    for campo, (x, y) in campos.items():
        # Troca so o "coordenada" da linha daquele campo, preservando o resto.
        padrao = rf'("campo":\s*"{campo}"\s*,\s*"coordenada":\s*)(\([^)]*\)|None)'
        novo_texto, trocas = re.subn(padrao, rf"\g<1>({x}, {y})", texto)
        if trocas != 1:
            raise RuntimeError(f"Nao consegui atualizar o campo '{campo}' no config.py")
        texto = novo_texto

    for nome, (x, y) in botoes.items():
        padrao = rf"^({nome}\s*=\s*).*$"
        texto, trocas = re.subn(padrao, rf"\g<1>({x}, {y})", texto, flags=re.MULTILINE)
        if trocas != 1:
            raise RuntimeError(f"Nao consegui atualizar {nome} no config.py")

    # Guarda a resolucao para o preencher_cadastro.py avisar se rodar em outro PC.
    largura, altura = pyautogui.size()
    texto, trocas = re.subn(
        r"^(RESOLUCAO_TELA\s*=\s*).*$",
        rf"\g<1>({largura}, {altura})",
        texto,
        flags=re.MULTILINE,
    )
    if trocas != 1:
        raise RuntimeError("Nao consegui atualizar RESOLUCAO_TELA no config.py")

    backup = CONFIG.with_suffix(f".py.bak_{datetime.now():%Y%m%d_%H%M%S}")
    shutil.copy2(CONFIG, backup)
    CONFIG.write_text(texto, encoding="utf-8")

    print(f"\nconfig.py atualizado. Copia de seguranca: {backup.name}")


def main() -> None:
    if not CONFIG.exists():
        print(f"config.py nao encontrado em {CONFIG}")
        sys.exit(1)

    largura, altura = pyautogui.size()
    print(f"Resolucao da tela: {largura} x {altura}")
    print("\nDeixe a tela de cadastro do sistema aberta e MAXIMIZADA.")
    print("Se ela mudar de tamanho ou lugar depois, as coordenadas param de valer.\n")

    total = len(CAMPOS) + len(BOTOES)
    print(f"Serao {total} capturas: {len(CAMPOS)} campos e {len(BOTOES)} botoes.")
    print(f"A cada uma voce tera {SEGUNDOS_PARA_POSICIONAR} segundos para posicionar o mouse.")
    input("\nAperte ENTER quando estiver pronto...")

    campos = {}
    for campo, descricao in CAMPOS:
        campos[campo] = capturar_com_confirmacao(descricao)

    botoes = {}
    for nome, descricao in BOTOES:
        botoes[nome] = capturar_com_confirmacao(descricao)

    print("\n" + "-" * 60)
    print("Agora as OPCOES de dentro do dropdown de Regime Tributario.")
    print(f"Voce tera {SEGUNDOS_PARA_DROPDOWN} segundos para, NESTA ordem:")
    print("   1. clicar no dropdown para abrir a lista")
    print("   2. levar o mouse ate a opcao e deixar parado ali")
    print("Nao volte para o terminal antes de capturar - isso fecha a lista.")
    print("-" * 60)

    opcoes_regime = {}
    for codigo, descricao in OPCOES_REGIME:
        opcoes_regime[codigo] = capturar_com_confirmacao(descricao, SEGUNDOS_PARA_DROPDOWN)

    print("\n" + "=" * 50)
    print("RESUMO")
    print("=" * 50)
    for campo, coord in campos.items():
        print(f"  {campo:24} {coord}")
    for nome, coord in botoes.items():
        print(f"  {nome:24} {coord}")
    for codigo, coord in opcoes_regime.items():
        print(f"  {'regime opcao ' + codigo:24} {coord}")
    print("=" * 50)

    if not perguntar_sim_nao("\nGravar no config.py?"):
        print("Nada foi alterado.")
        return

    gravar_no_config(campos, botoes, opcoes_regime)

    print("\nDepois rode:  python preencher_cadastro.py")
    print("Deixe MODO_TESTE = True na primeira vez.")


if __name__ == "__main__":
    main()
