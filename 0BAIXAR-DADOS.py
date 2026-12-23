import argparse
import calendar
import datetime
import os
import re
import shutil
import sys
import time
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

import config
import utils

# Endpoint oficial do GeoFTP do IBGE para dados diarios da RBMC em RINEX 2 (15s)
URL_GEOFTP_RINEX2 = (
    "https://geoftp.ibge.gov.br/informacoes_sobre_posicionamento_geodesico/"
    "rbmc/dados/{ano}/{doy_3}/{estacao_lower}{doy_3}{sessao}.zip"
)

# Padrao de nome de arquivo de observacao RINEX 2: ex. poli1211.25d ou poli1211.25o
PADRAO_RINEX2 = re.compile(r"\.\d{2}[dDoO]$")


def print_etapa(etapa):
    print(f"\n{'='*40}\n[ETAPA] {etapa}\n{'='*40}")


def gerar_datas_periodo(data_str=None, mes_str=None):
    """
    Recebe um dia especifico (YYYY-MM-DD) ou um mes especifico (YYYY-MM)
    e retorna a lista ordenada de objetos datetime.date correspondente.
    """
    if bool(data_str) == bool(mes_str):
        raise ValueError("Informe exatamente um periodo: --data YYYY-MM-DD ou --mes YYYY-MM.")

    if data_str:
        dia = datetime.datetime.strptime(data_str.strip(), "%Y-%m-%d").date()
        return [dia], dia.strftime("%b_%y").upper(), dia.strftime("%Y-%m-%d")

    dt_mes = datetime.datetime.strptime(mes_str.strip(), "%Y-%m").date()
    _, ultimo_dia = calendar.monthrange(dt_mes.year, dt_mes.month)
    datas = [datetime.date(dt_mes.year, dt_mes.month, d) for d in range(1, ultimo_dia + 1)]
    mes_ano = dt_mes.strftime("%b_%y").upper()
    return datas, mes_ano, mes_ano


def resolver_pasta_destino(estacao, label_periodo, destino_cli=None):
    """
    Define onde os arquivos .zip diarios serao salvos.
    - Se --destino for passado, usa diretamente esse caminho.
    - Caso contrario, usa config.IBGE_ZIP: se for um arquivo .zip, usa a pasta
      pai dele; se for uma pasta, usa ela mesma. Dentro dela cria uma subpasta
      dedicada para a estacao e periodo (ex.: POLI_MAY_25 ou POLI_2025-05-01).
    """
    if destino_cli:
        return Path(destino_cli)

    base = Path(config.IBGE_ZIP)
    if base.suffix.lower() == ".zip":
        base = base.parent

    return base / f"{estacao.upper()}_{label_periodo}"


def validar_zip_rinex2(caminho_zip):
    """
    Confirma que o arquivo baixado eh um ZIP integro e contem dados RINEX 2
    (.YYd ou .YYo), garantindo obrigatoriamente o formato RINEX 2.
    """
    if not caminho_zip.exists() or caminho_zip.stat().st_size == 0:
        return False, "arquivo vazio"

    if not zipfile.is_zipfile(caminho_zip):
        return False, "arquivo nao e um ZIP valido"

    try:
        with zipfile.ZipFile(caminho_zip, "r") as z:
            corrompido = z.testzip()
            if corrompido is not None:
                return False, f"ZIP corrompido (item: {corrompido})"

            nomes = z.namelist()
            if any(PADRAO_RINEX2.search(Path(n).name) for n in nomes):
                return True, None
            return False, f"ZIP sem arquivos RINEX 2 (.YYd/.YYo): {nomes[:5]}"
    except Exception as e:
        return False, f"erro ao inspecionar ZIP: {e}"


def _tentar_download_url(url, destino_tmp, timeout=60):
    """Baixa uma URL para um arquivo temporario."""
    req = urllib.request.Request(
        url,
        headers={"User-Agent": "Mozilla/5.0 (GNSS-RBMC-Downloader)"},
    )
    with urllib.request.urlopen(req, timeout=timeout) as response, open(destino_tmp, "wb") as out_file:
        shutil.copyfileobj(response, out_file)


def baixar_dia_rinex2(estacao, data_obj, pasta_destino, max_tentativas=3, sobrescrever=False):
    """
    Baixa o ZIP diario em RINEX 2 de uma estacao RBMC diretamente do GeoFTP
    do IBGE para a data informada (tenta sessao 1 e, se nao existir, sessao 0).
    """
    ano = data_obj.year
    doy = data_obj.timetuple().tm_yday
    doy_3 = f"{doy:03d}"
    estacao_lower = estacao.lower()
    estacao_upper = estacao.upper()

    nome_padrao = f"{estacao_lower}{doy_3}1.zip"
    caminho_final = pasta_destino / nome_padrao
    caminho_tmp = pasta_destino / f"{nome_padrao}.part"

    if not sobrescrever:
        for candidato in (caminho_final, pasta_destino / f"{estacao_lower}{doy_3}0.zip"):
            if candidato.exists():
                valido, motivo = validar_zip_rinex2(candidato)
                if valido:
                    print(f"   ⏭️  Dia {data_obj} (DOY {doy_3}) ja existe e e valido: {candidato.name}")
                    return candidato
                print(f"   ⚠️  Arquivo existente invalido ({candidato.name}: {motivo}). Baixando novamente...")
                candidato.unlink(missing_ok=True)

    urls_candidatas = [
        (
            "GeoFTP IBGE (sessao 1)",
            URL_GEOFTP_RINEX2.format(ano=ano, doy_3=doy_3, estacao_lower=estacao_lower, sessao="1"),
        ),
        (
            "GeoFTP IBGE (sessao 0)",
            URL_GEOFTP_RINEX2.format(ano=ano, doy_3=doy_3, estacao_lower=estacao_lower, sessao="0"),
        ),
    ]

    for origem, url in urls_candidatas:
        for tentativa in range(1, max_tentativas + 1):
            try:
                print(f"   🌐 [{origem}] Baixando {data_obj} (DOY {doy_3}) - tentativa {tentativa}/{max_tentativas}...")
                _tentar_download_url(url, caminho_tmp)

                valido, motivo = validar_zip_rinex2(caminho_tmp)
                if not valido:
                    print(f"   ⚠️  Resposta invalida de {origem}: {motivo}")
                    caminho_tmp.unlink(missing_ok=True)
                    break

                caminho_tmp.replace(caminho_final)
                tamanho_kb = caminho_final.stat().st_size / 1024
                print(f"   ✅ Salvo: {caminho_final.name} ({tamanho_kb:.1f} KB)")
                return caminho_final

            except urllib.error.HTTPError as e:
                caminho_tmp.unlink(missing_ok=True)
                print(f"   ⚠️  HTTP {e.code} em {origem} ({url})")
                if e.code in (400, 404):
                    break
                if tentativa < max_tentativas:
                    time.sleep(3)
            except (urllib.error.URLError, TimeoutError) as e:
                caminho_tmp.unlink(missing_ok=True)
                print(f"   ⚠️  Falha de rede em {origem}: {e}")
                if tentativa < max_tentativas:
                    time.sleep(3)
            except Exception as e:
                caminho_tmp.unlink(missing_ok=True)
                print(f"   ❌ Erro inesperado em {origem}: {e}")
                break

    print(f"   ❌ Nao foi possivel baixar RINEX 2 para {estacao_upper} em {data_obj} (DOY {doy_3}).")
    return None


def obter_argumentos():
    parser = argparse.ArgumentParser(
        description="Baixa dados diarios da RBMC (IBGE) obrigatoriamente em formato RINEX 2."
    )
    parser.add_argument(
        "--estacao",
        default="POLI",
        help="Sigla de 4 letras da estacao RBMC (padrao: POLI).",
    )
    grupo_periodo = parser.add_mutually_exclusive_group()
    grupo_periodo.add_argument(
        "--data",
        help="Dia especifico no formato YYYY-MM-DD (ex.: 2025-05-15).",
    )
    grupo_periodo.add_argument(
        "--mes",
        help="Mes inteiro especifico no formato YYYY-MM (ex.: 2025-05).",
    )
    parser.add_argument(
        "--destino",
        help="Pasta de destino dos arquivos .zip (opcional; padrao deriva de config.IBGE_ZIP).",
    )
    parser.add_argument(
        "--sobrescrever",
        action="store_true",
        help="Forca o novo download mesmo se o arquivo do dia ja existir.",
    )
    return parser.parse_args()


def solicitar_periodo_interativo(estacao_padrao="POLI"):
    """Fallback interativo caso o script seja executado diretamente sem argumentos."""
    print("Nenhum periodo informado via argumento. Informe manualmente:")
    estacao = input(f"Estacao RBMC [{estacao_padrao}]: ").strip().upper() or estacao_padrao
    print("Escolha o tipo de periodo:")
    print("  1 - Dia especifico (YYYY-MM-DD)")
    print("  2 - Mes inteiro (YYYY-MM)")
    opcao = input("Opcao [1/2]: ").strip()

    if opcao == "1":
        return estacao, input("Data (YYYY-MM-DD): ").strip(), None
    if opcao == "2":
        return estacao, None, input("Mes (YYYY-MM): ").strip()

    raise ValueError("Opcao invalida. Escolha 1 ou 2.")


def main():
    print("📡 DOWNLOAD RBMC (IBGE) - FORMATO RINEX 2")

    args = obter_argumentos()
    estacao = args.estacao.strip().upper()
    data_str = args.data
    mes_str = args.mes

    if not data_str and not mes_str:
        try:
            estacao, data_str, mes_str = solicitar_periodo_interativo(estacao)
        except ValueError as e:
            print(f"❌ Erro: {e}")
            sys.exit(1)

    if len(estacao) != 4 or not estacao.isalnum():
        print(f"❌ Erro: Estacao invalida '{estacao}'. Use a sigla de 4 caracteres (ex.: POLI).")
        sys.exit(1)

    try:
        datas, mes_ano, label_periodo = gerar_datas_periodo(data_str=data_str, mes_str=mes_str)
    except ValueError as e:
        print(f"❌ Erro no periodo informado: {e}")
        sys.exit(1)

    pasta_destino = resolver_pasta_destino(estacao, label_periodo, args.destino)
    os.makedirs(pasta_destino, exist_ok=True)

    print_etapa(f"Baixando {len(datas)} dia(s) | Estacao: {estacao} | Periodo: {label_periodo}")
    print(f"📁 Pasta de destino: {pasta_destino}")

    baixados = []
    falhas = []

    for data_obj in datas:
        resultado = baixar_dia_rinex2(
            estacao=estacao,
            data_obj=data_obj,
            pasta_destino=pasta_destino,
            sobrescrever=args.sobrescrever,
        )
        if resultado is not None:
            baixados.append(resultado)
        else:
            falhas.append(data_obj)

    print_etapa("RESUMO DO DOWNLOAD")
    print(f"✅ Arquivos validos (RINEX 2): {len(baixados)}/{len(datas)}")
    if falhas:
        datas_falha = ", ".join(d.isoformat() for d in falhas)
        print(f"⚠️  Dias sem dados/falha ({len(falhas)}): {datas_falha}")

    if not baixados:
        print("❌ Nenhum arquivo RINEX 2 disponivel para processar.")
        sys.exit(1)

    utils.salvar_estado("ibge_zip", pasta_destino)
    utils.salvar_estado("mes_ano", mes_ano)
    utils.salvar_estado("estacao", estacao)
    print(f"🚀 Pronto para o script 1 (1IBGE-RBMC.py) usando: {pasta_destino}")


if __name__ == "__main__":
    main()
