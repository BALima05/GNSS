import subprocess
import sys
import time


FLUXOS = {
    "dia": [
        [sys.executable, "1IBGE-RBMC.py"],
        [sys.executable, "2BAIXAR-PRODUTOS.py"],
        [sys.executable, "3RTKlib-PPP.py"],
        # No modo dia o 4ANALISE-DADOS.py nao e executado, entao usamos --forcar
        # para ignorar apenas a trava que exige Dados_Serie_*.csv.
        [sys.executable, "4-LIMPEZA.py", "--forcar"],
    ],
    "mes": [
        [sys.executable, "1IBGE-RBMC.py"],
        [sys.executable, "2BAIXAR-PRODUTOS.py"],
        [sys.executable, "3RTKlib-PPP.py"],
        [sys.executable, "4ANALISE-DADOS.py"],
        [sys.executable, "4-LIMPEZA.py"],
    ],
}


def executar_comando(cmd, rotulo=None):
    """Executa um script em subprocesso e retorna True se terminar com codigo 0."""
    nome = rotulo or " ".join(cmd[1:])
    print(f"\n▶️ Executando: {nome}...")
    processo = subprocess.run(cmd)

    if processo.returncode != 0:
        print(f"\n❌ ERRO CRÍTICO: O script {nome} falhou.")
        print("A execução em cadeia foi interrompida.")
        return False

    print(f"✅ {nome} finalizado com sucesso.")
    return True


def baixar_dados(estacao, data=None, mes=None):
    """Chama o script 0BAIXAR-DADOS.py para um dia ou mes especifico."""
    cmd = [sys.executable, "0BAIXAR-DADOS.py", "--estacao", estacao]
    if data:
        cmd.extend(["--data", data])
        rotulo = f"0BAIXAR-DADOS.py ({data})"
    else:
        cmd.extend(["--mes", mes])
        rotulo = f"0BAIXAR-DADOS.py ({mes})"

    return executar_comando(cmd, rotulo=rotulo)


def executar_fluxo(tipo):
    """Executa a sequencia de scripts para 'dia' ou 'mes'."""
    for cmd in FLUXOS[tipo]:
        if not executar_comando(cmd):
            return False
    return True


def main():
    print("📡 PROCESSAMENTO DE DADOS GNSS EM CADEIA 📡")
    print("===========================================")

    estacao = input(
        "Qual estação deseja obter os dados? (Obs.: Deve ser sigla da RBMC, ex.: 'ABCD')\n> "
    ).strip().upper()
    tipo = input(
        "Deseja processar qual período, um dia, um mês ou um ano? (Digite 'dia', 'mes' ou 'ano')\n> "
    ).strip().lower()

    if tipo not in ("dia", "mes", "ano"):
        print("Opção inválida. Encerrando o programa.")
        sys.exit(1)

    if tipo == "dia":
        data = input("Digite a data no formato YYYY-MM-DD (ex.: 2023-01-15):\n> ").strip()
        print(f"\nProcessando os dados da estação {estacao} para o dia {data}.")
        time.sleep(1)

        print("🚀 INICIANDO PROCESSAMENTO EM CADEIA")
        print("===================================")
        t_inicio = time.time()

        if not baixar_dados(estacao, data=data) or not executar_fluxo("dia"):
            sys.exit(1)

    elif tipo == "mes":
        mes = input("Digite o mês no formato YYYY-MM (ex.: 2023-01):\n> ").strip()
        print(f"\nProcessando os dados da estação {estacao} para o mês {mes}.")
        time.sleep(1)

        print("🚀 INICIANDO PROCESSAMENTO EM CADEIA")
        print("===================================")
        t_inicio = time.time()

        if not baixar_dados(estacao, mes=mes) or not executar_fluxo("mes"):
            sys.exit(1)

    else:  # tipo == "ano"
        ano = input("Digite o ano no formato YYYY (ex.: 2023):\n> ").strip()
        print(f"\nProcessando os dados da estação {estacao} para o ano {ano}.")
        time.sleep(1)

        print("🚀 INICIANDO PROCESSAMENTO EM CADEIA")
        print("===================================")
        t_inicio = time.time()

        for mes_num in range(1, 13):
            mes_str = f"{ano}-{mes_num:02d}"
            print(f"\n📅 Realizando o processamento para o mês {mes_num:02d} do ano {ano}...")

            if not baixar_dados(estacao, mes=mes_str) or not executar_fluxo("mes"):
                sys.exit(1)

        if not executar_comando([sys.executable, "5ANALISE-ANUAL.py"]):
            sys.exit(1)

    t_total = (time.time() - t_inicio) / 60
    print("\n===================================")
    print(f"🏁 TUDO PRONTO! Tempo total: {t_total:.1f} minutos.")


if __name__ == "__main__":
    main()
