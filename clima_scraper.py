"""
Automação de Coleta Meteorológica
"""

import os
import time
import logging
import requests
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# =========================
# CONFIGURAÇÃO
# =========================

HORARIOS = ["04:00", "10:00", "16:00", "22:00"]
LATITUDE = -12.97   # Salvador, BA — ajuste conforme necessário
LONGITUDE = -38.50

BASE_DIR = os.path.join(os.path.expanduser("~"), "Desktop", "dados_meteorologia")
os.makedirs(BASE_DIR, exist_ok=True)

ARQUIVO_XLSX = os.path.join(BASE_DIR, "clima.xlsx")
LOG_FILE     = os.path.join(BASE_DIR, "scraper.log")

# =========================
# LOGGING
# =========================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger(__name__)

# =========================
# COLETA DE DADOS (SCRAPING via API REST)
# =========================

def buscar_dados() -> dict:
    """
    Consulta a Open-Meteo API e retorna um dicionário com os dados atuais.
    Lança exceção se a requisição falhar ou os campos esperados não existirem.
    """
    url = (
        "https://api.open-meteo.com/v1/forecast"
        f"?latitude={LATITUDE}&longitude={LONGITUDE}"
        "&current=temperature_2m,relative_humidity_2m,pressure_msl,"
        "wind_speed_10m,precipitation,weather_code"
        "&wind_speed_unit=kmh"
        "&timezone=America%2FSao_Paulo"
    )

    resposta = requests.get(url, timeout=15)
    resposta.raise_for_status()          # lança HTTPError em status 4xx/5xx

    dados = resposta.json()
    atual = dados["current"]

    return {
        "temperatura":  atual["temperature_2m"],
        "umidade":      atual["relative_humidity_2m"],
        "pressao":      atual["pressure_msl"],
        "vento_kmh":    atual["wind_speed_10m"],
        "precipitacao": atual["precipitation"],
        "codigo_tempo": atual["weather_code"],
    }

# =========================
# XLSX — CRIAÇÃO E ESCRITA
# =========================

CABECALHO = ["Data", "Hora", "Temp (°C)", "Umidade (%)", "Pressão (hPa)",
             "Vento (km/h)", "Precip. (mm)", "Código Tempo"]

def _estilo_cabecalho(ws):
    """Aplica formatação profissional à linha de cabeçalho."""
    fill   = PatternFill("solid", fgColor="1F4E79")
    fonte  = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    borda  = Border(
        bottom=Side(style="medium", color="FFFFFF"),
        right=Side(style="thin", color="FFFFFF"),
    )
    alinha = Alignment(horizontal="center", vertical="center")

    for col_idx, titulo in enumerate(CABECALHO, start=1):
        cel = ws.cell(row=1, column=col_idx, value=titulo)
        cel.fill   = fill
        cel.font   = fonte
        cel.border = borda
        cel.alignment = alinha

    ws.row_dimensions[1].height = 22

    larguras = [12, 10, 12, 14, 15, 14, 14, 14]
    for i, larg in enumerate(larguras, start=1):
        ws.column_dimensions[get_column_letter(i)].width = larg


def inicializar_xlsx() -> None:
    """Cria o arquivo .xlsx com cabeçalho formatado se ainda não existir."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Coletas"
    ws.append(CABECALHO)
    _estilo_cabecalho(ws)
    wb.save(ARQUIVO_XLSX)
    log.info("Arquivo xlsx criado: %s", ARQUIVO_XLSX)
    wb.close()

def salvar_linha(dados: dict) -> None:
    """Acrescenta uma linha de dados ao xlsx existente."""
    agora = datetime.now()

    if not os.path.exists(ARQUIVO_XLSX):
        inicializar_xlsx()

    wb = load_workbook(ARQUIVO_XLSX)
    ws = wb.active

    # Linhas alternadas para facilitar leitura
    prox_linha = ws.max_row + 1
    fill_linha  = PatternFill("solid", fgColor="D6E4F0" if prox_linha % 2 == 0 else "FFFFFF")

    valores = [
        agora.strftime("%Y-%m-%d"),
        agora.strftime("%H:%M:%S"),
        dados["temperatura"],
        dados["umidade"],
        dados["pressao"],
        dados["vento_kmh"],
        dados["precipitacao"],
        dados["codigo_tempo"],
    ]

    ws.append(valores)

    for col_idx in range(1, len(CABECALHO) + 1):
        cel = ws.cell(row=prox_linha, column=col_idx)
        cel.fill      = fill_linha
        cel.font      = Font(name="Arial", size=10)
        cel.alignment = Alignment(horizontal="center")

    wb.save(ARQUIVO_XLSX)
    log.info("Linha salva — %s %s | %.1f°C | %d%% UR | %.1f hPa",
             valores[0], valores[1], dados["temperatura"],
             dados["umidade"], dados["pressao"])

# =========================
# GERAÇÃO DE GRÁFICOS
# =========================

def gerar_graficos() -> None:
    """
    Lê o xlsx e gera três gráficos:
      - Temperatura ao longo do tempo
      - Umidade ao longo do tempo
      - Temperatura × Umidade (eixo duplo)
    """
    wb = load_workbook(ARQUIVO_XLSX, data_only=True)
    ws = wb.active

    datas, temps, umids, pressoes = [], [], [], []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            try:
                dt = datetime.strptime(f"{row[0]} {row[1]}", "%Y-%m-%d %H:%M:%S")
                datas.append(dt)
                temps.append(float(row[2]))
                umids.append(float(row[3]))
                pressoes.append(float(row[4]))
            except (TypeError, ValueError):
                continue

    if len(datas) < 2:
        log.warning("Dados insuficientes para gerar gráficos (%d registro(s)).", len(datas))
        return

    fmt = mdates.DateFormatter("%d/%m %Hh")

    # --- Gráfico 1: Temperatura ---
    fig, ax = plt.subplots(figsize=(10, 4))
    ax.plot(datas, temps, color="#E74C3C", linewidth=2, marker="o", markersize=4, label="Temperatura")
    ax.set_title("Variação de Temperatura", fontsize=13, fontweight="bold")
    ax.set_ylabel("°C")
    ax.xaxis.set_major_formatter(fmt)
    plt.xticks(rotation=35)
    ax.grid(alpha=0.3)
    fig.tight_layout()
    fig.savefig(os.path.join(BASE_DIR, "grafico_temperatura.png"), dpi=120)
    plt.close(fig)

    # --- Gráfico 2: Umidade ---
    fig, ax = plt.subplots(figsize=(10, 4))
    ax.plot(datas, umids, color="#2980B9", linewidth=2, marker="s", markersize=4, label="Umidade")
    ax.set_title("Variação de Umidade Relativa", fontsize=13, fontweight="bold")
    ax.set_ylabel("%")
    ax.set_ylim(0, 105)
    ax.xaxis.set_major_formatter(fmt)
    plt.xticks(rotation=35)
    ax.grid(alpha=0.3)
    fig.tight_layout()
    fig.savefig(os.path.join(BASE_DIR, "grafico_umidade.png"), dpi=120)
    plt.close(fig)

    # --- Gráfico 3: Duplo eixo Temperatura × Pressão ---
    fig, ax1 = plt.subplots(figsize=(10, 4))
    ax2 = ax1.twinx()
    ax1.plot(datas, temps,    color="#E74C3C", linewidth=2, label="Temperatura (°C)")
    ax2.plot(datas, pressoes, color="#27AE60", linewidth=2, linestyle="--", label="Pressão (hPa)")
    ax1.set_ylabel("Temperatura (°C)", color="#E74C3C")
    ax2.set_ylabel("Pressão (hPa)",    color="#27AE60")
    ax1.xaxis.set_major_formatter(fmt)
    plt.xticks(rotation=35)
    ax1.set_title("Temperatura e Pressão Atmosférica", fontsize=13, fontweight="bold")
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=9)
    fig.tight_layout()
    fig.savefig(os.path.join(BASE_DIR, "grafico_temp_pressao.png"), dpi=120)
    plt.close(fig)

    log.info("Gráficos gerados em: %s", BASE_DIR)

# =========================
# LOOP AUTOMÁTICO
# =========================

def main():
    if not os.path.exists(ARQUIVO_XLSX):
        inicializar_xlsx()

    executados: set[str] = set()
    log.info("Sistema iniciado. Coletas agendadas: %s", HORARIOS)

    while True:
        agora      = datetime.now()
        hora_atual = agora.strftime("%H:%M")

        # Limpa o set no início de cada novo dia
        if hora_atual == "00:00":
            executados.clear()

        if hora_atual in HORARIOS and hora_atual not in executados:
            log.info("Iniciando coleta agendada: %s", hora_atual)
            try:
                dados = buscar_dados()
                salvar_linha(dados)
                gerar_graficos()
                executados.add(hora_atual)
            except requests.exceptions.Timeout:
                log.error("Timeout na requisição. Tentará novamente no próximo ciclo.")
            except requests.exceptions.HTTPError as e:
                log.error("Erro HTTP: %s", e)
            except KeyError as e:
                log.error("Campo inesperado na resposta da API: %s", e)
            except Exception as e:
                log.exception("Erro inesperado: %s", e)

        time.sleep(30)

if __name__ == "__main__":
    dados = buscar_dados()
    print(dados)
    salvar_linha(dados)
    gerar_graficos()

if __name__ == "__main__":
    main()
