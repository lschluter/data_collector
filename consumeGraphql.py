"""
Script para coletar dados históricos da Defesa Civil de Santa Catarina
Realiza requisições GraphQL em intervalos de 90 dias e salva os dados em Excel
"""

import requests
import json
import pandas as pd
import time
from datetime import datetime, timedelta

# Configuração do endpoint GraphQL
url = 'https://monitoramento.defesacivil.sc.gov.br/graphql'
consulta = """
query Historico($codigo: String!, $dataInicial: DateTime, $dataFinal: DateTime) {
  historico: estacao_getHistoricalData(
    codigo: $codigo
    intervalo: Int15min
    dataIni: $dataInicial
    dataFim: $dataFinal
  ) {
    timestamp
    codigo
    chuva_hora
    chuva_acum
    rio_nivel
    barramento_nivel
    barramento_porc
  }
}
"""

# Parâmetros de configuração da coleta
codigo_estacao = "DCSC-00020"  # Código da estação meteorológica
data_inicial = "2023-01-01T00:00:00.000-03:00"  # Data de início da coleta
data_final = "2025-09-01T00:00:00.000-03:00"    # Data final da coleta

# Configuração dos intervalos de tempo
FORMATO_DATA = "%Y-%m-%dT%H:%M:%S.000-03:00"
inicio = datetime.strptime(data_inicial, FORMATO_DATA)
fim = datetime.strptime(data_final, FORMATO_DATA)
intervalo = timedelta(days=90)  # Intervalo de 90 dias entre requisições - o GraphQL limita a quantidade de dados retornados a 90 dias

# Inicialização das variáveis de controle
historico_completo = []  # Lista para armazenar todos os dados coletados
total_requisicoes = 0    # Contador de requisições realizadas

# Início do processo de coleta
print("\n================ INÍCIO DA COLETA DE DADOS ================\n")
processo_inicio = time.time()  # Marca o tempo inicial do processo

def criar_variaveis_consulta(codigo: str, data_inicial: str, data_final: str) -> dict:
    """Cria as variáveis para a consulta GraphQL."""
    return {
        "codigo": codigo,
        "dataInicial": data_inicial,
        "dataFinal": data_final
    }

def realizar_consulta_graphql(variaveis: dict) -> list:
    """Realiza uma consulta GraphQL e retorna os dados históricos."""
    tempo_inicial = time.time()
    try:
        resposta = requests.post(
            url, 
            json={
                "operationName": "Historico",
                "query": consulta,
                "variables": variaveis
            }
        )
        resposta.raise_for_status()
        dados = resposta.json()
        dados_historico = dados.get("data", {}).get("historico", [])
        print(f"\033[92m[SUCESSO] {len(dados_historico)} entradas recebidas neste intervalo.\033[0m")
        return dados_historico
    except Exception as e:
        print(f"\033[91m[ERRO] Falha na requisição: {e}\033[0m")
        return []
    finally:
        tempo_final = time.time()
        print(f"\033[93m[TEMPO] Tempo da requisição: {tempo_final - tempo_inicial:.2f} segundos.\033[0m\n")

# Loop principal de coleta de dados
data_corrente = inicio
while data_corrente < fim:
    # Prepara o período da consulta
    data_inicio_periodo = data_corrente.strftime(FORMATO_DATA)
    data_proximo_periodo = data_corrente + intervalo
    data_fim_periodo = min(data_proximo_periodo, fim).strftime(FORMATO_DATA)
    
    print(f"\033[94m[REQUISIÇÃO] {data_inicio_periodo} até {data_fim_periodo}\033[0m")
    
    # Realiza a consulta e coleta os dados
    variaveis = criar_variaveis_consulta(codigo_estacao, data_inicio_periodo, data_fim_periodo)
    dados_periodo = realizar_consulta_graphql(variaveis)
    
    # Atualiza contadores e acumuladores
    historico_completo.extend(dados_periodo)
    total_requisicoes += 1
    print(f"\033[96m[TOTAL ATUAL] {len(historico_completo)} entradas coletadas até agora.\033[0m")
    
    # Avança para o próximo período
    data_corrente = data_proximo_periodo

# Processamento final dos dados
historico_completo.sort(key=lambda x: x["timestamp"])  # Ordena dados por data/hora

# Finalização e métricas
processo_fim = time.time()
tempo_total = processo_fim - processo_inicio
print("\n================ FIM DA COLETA DE DADOS ================\n")
print(f"Tempo total do processo: {tempo_total:.2f} segundos")
print(f"Total de requisições realizadas: {total_requisicoes}")

# Salvamento dos dados em Excel
nome_arquivo = f"historico_{codigo_estacao}.xlsx"
df = pd.DataFrame(historico_completo)
df.to_excel(nome_arquivo, index=False)
print(f"Arquivo salvo: {nome_arquivo}")
print(f"Total de registros: {len(historico_completo)}")