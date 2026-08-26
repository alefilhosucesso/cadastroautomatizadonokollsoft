"""
Busca em lote de dados de empresas por CNPJ para preenchimento de cadastro.

Uso:
    python cadastro_empresas.py [arquivo_entrada] [arquivo_saida]

    Sem argumentos, usa os caminhos definidos no config.py.

Para ajustar fontes, tempos de espera e arquivos, edite o config.py.
"""

import logging
import sys
import time
from datetime import datetime
from pathlib import Path

import requests
from openpyxl import Workbook
from openpyxl.styles import Font

import config

logger = logging.getLogger("cadastro_empresas")


def configurar_log() -> Path:
    pasta = Path(config.PASTA_LOGS)
    pasta.mkdir(exist_ok=True)
    arquivo_log = pasta / f"cadastro_empresas_{datetime.now():%Y%m%d_%H%M%S}.log"

    logger.setLevel(logging.INFO)
    formato = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S")

    handler_arquivo = logging.FileHandler(arquivo_log, encoding="utf-8")
    handler_arquivo.setFormatter(formato)
    logger.addHandler(handler_arquivo)

    # O console do Windows costuma nao aceitar acentos; sem isso a saida na tela
    # sai com caracteres trocados (o arquivo de log ja e gravado em UTF-8).
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, OSError):
        pass

    handler_console = logging.StreamHandler(sys.stdout)
    handler_console.setFormatter(logging.Formatter("%(message)s"))
    logger.addHandler(handler_console)

    return arquivo_log


def limpar_cnpj(cnpj: str) -> str:
    return "".join(ch for ch in cnpj if ch.isdigit())


def cnpj_valido(cnpj: str) -> bool:
    if len(cnpj) != 14 or len(set(cnpj)) == 1:
        return False

    def digito_verificador(base: str) -> str:
        pesos = ([6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2] if len(base) == 13
                 else [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2])
        soma = sum(int(d) * p for d, p in zip(base, pesos))
        resto = soma % 11
        return "0" if resto < 2 else str(11 - resto)

    d1 = digito_verificador(cnpj[:12])
    d2 = digito_verificador(cnpj[:12] + d1)
    return cnpj[-2:] == d1 + d2


def formatar_cnpj(cnpj: str) -> str:
    return f"{cnpj[0:2]}.{cnpj[2:5]}.{cnpj[5:8]}/{cnpj[8:12]}-{cnpj[12:14]}"


def _extrair_padrao(dados: dict) -> dict:
    """Formato usado pela BrasilAPI e pela minhareceita.org (mesmo schema)."""
    if dados.get("opcao_pelo_mei"):
        regime = "MEI"
    elif dados.get("opcao_pelo_simples"):
        regime = "SIMPLES NACIONAL"
    else:
        historico = dados.get("regime_tributario") or []
        if historico:
            ultimo = max(historico, key=lambda r: r.get("ano") or 0)
            regime = ultimo.get("forma_de_tributacao") or ""
        elif dados.get("opcao_pelo_simples") is False:
            # Nao optante do Simples e sem escrituracao no SPED: e Regime Normal.
            regime = "REGIME NORMAL"
        else:
            regime = ""

    return {
        "razao_social": dados.get("razao_social") or dados.get("nome_fantasia") or "",
        "cep": dados.get("cep") or "",
        "numero": dados.get("numero") or "",
        "uf": dados.get("uf") or "",
        "regime_tributario": regime,
        "situacao_cadastral": dados.get("descricao_situacao_cadastral") or "",
    }


def _extrair_cnpjws(dados: dict) -> dict:
    """Formato da publica.cnpj.ws, que aninha o endereco em 'estabelecimento'."""
    est = dados.get("estabelecimento") or {}
    simples = dados.get("simples") or {}

    if simples.get("mei") == "Sim":
        regime = "MEI"
    elif simples.get("simples") == "Sim":
        regime = "SIMPLES NACIONAL"
    elif simples.get("simples") in ("Não", "Nao"):
        regime = "REGIME NORMAL"
    else:
        regime = ""

    return {
        "razao_social": dados.get("razao_social") or est.get("nome_fantasia") or "",
        "cep": est.get("cep") or "",
        "numero": est.get("numero") or "",
        "uf": (est.get("estado") or {}).get("sigla") or "",
        "regime_tributario": regime,
        "situacao_cadastral": (est.get("situacao_cadastral") or "").upper(),
    }


def _extrair_receitaws(dados: dict) -> dict:
    """Formato da receitaws.com.br. E a fonte que melhor informa o Simples."""
    if dados.get("status") == "ERROR":
        raise ValueError(dados.get("message") or "CNPJ nao encontrado")

    simples = dados.get("simples") or {}
    simei = dados.get("simei") or {}

    if simei.get("optante") is True:
        regime = "MEI"
    elif simples.get("optante") is True:
        regime = "SIMPLES NACIONAL"
    elif simples.get("optante") is False:
        regime = "REGIME NORMAL"
    else:
        regime = ""

    return {
        "razao_social": dados.get("nome") or dados.get("fantasia") or "",
        "cep": dados.get("cep") or "",
        "numero": dados.get("numero") or "",
        "uf": dados.get("uf") or "",
        "regime_tributario": regime,
        "situacao_cadastral": (dados.get("situacao") or "").upper(),
    }


EXTRATORES = {
    "brasilapi": _extrair_padrao,
    "minhareceita": _extrair_padrao,
    "cnpjws": _extrair_cnpjws,
    "receitaws": _extrair_receitaws,
}


def buscar_dados_receita(cnpj: str) -> tuple[dict, str]:
    """Tenta as fontes do config na ordem. Retorna (dados, nome_da_fonte).

    Se uma fonte estiver bloqueada por trafego ou fora do ar, passa para a
    proxima em vez de ficar esperando muito tempo na mesma.
    """
    erros = []

    for fonte in config.FONTES_RECEITA:
        url = config.URLS_RECEITA.get(fonte)
        if not url:
            continue
        url = url.format(cnpj=cnpj)

        for tentativa in range(config.TENTATIVAS_POR_FONTE):
            try:
                resp = requests.get(url, timeout=config.TIMEOUT)
            except requests.RequestException as exc:
                erros.append(f"{fonte}: {exc}")
                break

            if resp.status_code == 429:
                if tentativa + 1 < config.TENTATIVAS_POR_FONTE and config.ESPERA_APOS_BLOQUEIO > 0:
                    logger.info(f"    {fonte} com trafego alto, aguardando {config.ESPERA_APOS_BLOQUEIO}s...")
                    time.sleep(config.ESPERA_APOS_BLOQUEIO)
                    continue
                erros.append(f"{fonte}: trafego alto")
                break

            if resp.status_code == 404:
                raise ValueError("CNPJ nao encontrado na base da Receita Federal")

            if not resp.ok:
                erros.append(f"{fonte}: HTTP {resp.status_code}")
                break

            try:
                return EXTRATORES[fonte](resp.json()), fonte
            except (ValueError, KeyError, AttributeError) as exc:
                erros.append(f"{fonte}: resposta inesperada ({exc})")
                break

    raise ValueError("Nenhuma fonte respondeu - " + "; ".join(erros))


def complementar_regime(cnpj: str, fonte_usada: str) -> str:
    """Consulta outra fonte so para descobrir o regime, quando a primeira nao soube.

    Algumas fontes devolvem 'opcao_pelo_simples' vazio em vez de sim/nao. Como o
    sistema de destino so tem Simples (1) ou Regime Normal (3), vale a pena
    conferir numa segunda fonte antes de desistir da empresa.
    """
    for fonte in config.FONTES_RECEITA:
        if fonte == fonte_usada:
            continue
        url = config.URLS_RECEITA.get(fonte)
        if not url:
            continue
        try:
            resp = requests.get(url.format(cnpj=cnpj), timeout=config.TIMEOUT)
            if not resp.ok:
                continue
            regime = EXTRATORES[fonte](resp.json())["regime_tributario"]
        except (requests.RequestException, ValueError, KeyError, AttributeError):
            continue
        if regime:
            logger.info(f"    regime obtido em {fonte}: {regime}")
            return regime
    return ""


def buscar_inscricao_estadual(cnpj: str, uf: str) -> tuple[str, str]:
    """Retorna (inscricao_estadual, observacao)."""
    if not config.BUSCAR_INSCRICAO_ESTADUAL:
        return "", "Consulta de IE desativada no config.py"

    if not uf:
        return "", "UF desconhecida - nao foi possivel consultar IE"

    headers = {
        "User-Agent": "Mozilla/5.0",
        "Referer": f"https://www.inscricaoestadualfacil.com.br/consulta-ie-{uf.lower()}.html",
    }
    url = config.URL_INSCRICAO_ESTADUAL.format(cnpj=cnpj, uf=uf)

    for tentativa in range(config.TENTATIVAS_POR_FONTE):
        try:
            resp = requests.get(url, headers=headers, timeout=config.TIMEOUT)
        except requests.RequestException as exc:
            return "", f"Erro ao consultar IE: {exc}"

        if resp.status_code == 429:
            if tentativa + 1 < config.TENTATIVAS_POR_FONTE and config.ESPERA_APOS_BLOQUEIO > 0:
                time.sleep(config.ESPERA_APOS_BLOQUEIO)
                continue
            return "", "Site de IE com trafego alto, consulte manualmente"

        if resp.status_code == 404:
            try:
                msg = resp.json().get("mensagem", "CNPJ nao cadastrado como contribuinte nessa UF")
            except ValueError:
                msg = "CNPJ nao cadastrado como contribuinte nessa UF"
            return "", msg

        if not resp.ok:
            return "", f"Erro ao consultar IE (HTTP {resp.status_code})"

        try:
            dados = resp.json()
        except ValueError:
            return "", "Resposta invalida do site de IE"

        ie = dados.get("ie") or ""
        if not ie or ie == "---":
            return "", "Empresa sem IE registrada na SEFAZ desse estado"
        return ie, "IE de fonte nao oficial, confira antes de usar"

    return "", "Falha ao consultar IE"


def ler_cnpjs(caminho: Path) -> list[str]:
    linhas = caminho.read_text(encoding="utf-8-sig").splitlines()
    return [l.strip() for l in linhas if l.strip() and not l.strip().startswith("#")]


def processar(cnpjs_brutos: list[str]) -> list[dict]:
    resultados = []
    total = len(cnpjs_brutos)

    for i, cnpj_bruto in enumerate(cnpjs_brutos, start=1):
        cnpj = limpar_cnpj(cnpj_bruto)
        linha = {
            "cnpj": formatar_cnpj(cnpj) if len(cnpj) == 14 else cnpj_bruto,
            "razao_social": "",
            "cep": "",
            "numero": "",
            "regime_tributario": "",
            "inscricao_estadual": "",
            "observacao": "",
        }

        if not cnpj_valido(cnpj):
            linha["observacao"] = "CNPJ invalido"
            logger.warning(f"[{i}/{total}] {cnpj_bruto} -> CNPJ invalido")
            resultados.append(linha)
            continue

        try:
            dados, fonte = buscar_dados_receita(cnpj)
        except (ValueError, requests.RequestException) as exc:
            linha["observacao"] = str(exc)
            logger.error(f"[{i}/{total}] {linha['cnpj']} -> ERRO: {exc}")
            resultados.append(linha)
            continue

        linha["razao_social"] = dados["razao_social"]
        linha["cep"] = dados["cep"]
        linha["numero"] = dados["numero"]

        # Se a fonte nao soube o regime, tenta descobrir em outra antes de desistir.
        regime = dados["regime_tributario"] or complementar_regime(cnpj, fonte)
        linha["regime_tributario"] = regime or "Nao informado"

        observacoes = []
        if not regime:
            observacoes.append("Regime tributario nao informado - confira manualmente")
        if dados["situacao_cadastral"] and dados["situacao_cadastral"] != "ATIVA":
            observacoes.append(f"Situacao cadastral: {dados['situacao_cadastral']}")

        ie, obs_ie = buscar_inscricao_estadual(cnpj, dados["uf"])
        linha["inscricao_estadual"] = ie
        if obs_ie:
            observacoes.append(obs_ie)
        linha["observacao"] = " | ".join(observacoes)

        logger.info(
            f"[{i}/{total}] {linha['cnpj']} -> {linha['razao_social']} "
            f"| IE: {ie or '(nao encontrada)'} | fonte: {fonte}"
        )
        if linha["observacao"]:
            logger.warning(f"         obs: {linha['observacao']}")

        resultados.append(linha)
        time.sleep(config.PAUSA_ENTRE_CNPJS)

    return resultados


def salvar_planilha(resultados: list[dict], caminho: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Cadastro"

    colunas = [
        ("CNPJ", "cnpj"),
        ("Razao Social", "razao_social"),
        ("CEP", "cep"),
        ("Numero", "numero"),
        ("Regime Tributario", "regime_tributario"),
        ("Inscricao Estadual", "inscricao_estadual"),
        ("Observacao", "observacao"),
    ]

    ws.append([titulo for titulo, _ in colunas])
    for cel in ws[1]:
        cel.font = Font(bold=True)

    for linha in resultados:
        ws.append([linha[chave] for _, chave in colunas])

    for col in ws.columns:
        maior = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(maior + 2, 50)

    wb.save(caminho)


def main() -> None:
    arquivo_log = configurar_log()

    entrada = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(config.ARQUIVO_ENTRADA)
    saida = Path(sys.argv[2]) if len(sys.argv) > 2 else Path(config.ARQUIVO_SAIDA)

    logger.info(f"Log desta execucao: {arquivo_log.resolve()}")
    logger.info(f"Fontes configuradas: {', '.join(config.FONTES_RECEITA)}")

    if not entrada.exists():
        logger.error(f"Arquivo de entrada nao encontrado: {entrada}")
        sys.exit(1)

    cnpjs = ler_cnpjs(entrada)
    if not cnpjs:
        logger.error(f"Nenhum CNPJ encontrado em {entrada}")
        sys.exit(1)

    logger.info(f"{len(cnpjs)} CNPJ(s) para processar...")
    resultados = processar(cnpjs)
    salvar_planilha(resultados, saida)

    com_erro = sum(1 for r in resultados if not r["razao_social"])
    sem_ie = sum(1 for r in resultados if r["razao_social"] and not r["inscricao_estadual"])
    logger.info(
        f"Concluido: {len(resultados)} processado(s), {com_erro} com erro, {sem_ie} sem IE."
    )
    logger.info(f"Planilha salva em: {saida.resolve()}")


if __name__ == "__main__":
    main()
