"""
╔══════════════════════════════════════════════════════════════════════════════╗
║   DISTÂNCIAS RODOVIÁRIAS REAIS — OSRM (OpenStreetMap)  [VERSÃO OTIMIZADA]  ║
║   5.570 municípios brasileiros × 4 origens                                  ║
╠══════════════════════════════════════════════════════════════════════════════╣
║   ✅ 100% GRATUITO — sem chave de API, sem billing, sem cadastro             ║
║                                                                              ║
║   OTIMIZAÇÕES vs versão original:                                            ║
║     • OSRM /table: até BATCH_SIZE destinos por requisição (vs 1 por vez)    ║
║     • ThreadPoolExecutor: 4 origens em paralelo                              ║
║     • Resultado: ~20-40× mais rápido (~5 min vs ~3-5 horas)                 ║
║                                                                              ║
║   REQUISITOS:                                                                ║
║     pip install requests openpyxl                                            ║
║                                                                              ║
║   USO:                                                                       ║
║     python gerar_distancias_rodoviarias.py                                   ║
║                                                                              ║
║   RETOMADA AUTOMÁTICA:                                                       ║
║     Salva progresso em "progresso.json". Se interrompido,                   ║
║     rode novamente — continua de onde parou.                                 ║
╚══════════════════════════════════════════════════════════════════════════════╝
"""

import requests
import time
import math
import csv
import json
import os
import sys
import openpyxl
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta

# ──────────────────────────────────────────────────────────────────────────────
# ★ CONFIGURAÇÕES
# ──────────────────────────────────────────────────────────────────────────────
SPEED_KM_DAY   = 500
BATCH_SIZE     = 100               # destinos por requisição OSRM /table
PAUSE_BETWEEN  = 0.5               # pausa entre lotes (mais generoso — lotes são maiores)
MAX_RETRIES    = 3
OUTPUT_FILE    = "Distancias_Rodoviarias_5570_Municipios.xlsx"
MUNICIPIOS_CSV = "municipios_brasil.csv"
PROGRESSO_FILE = "progresso.json"
MAX_WORKERS    = 4                 # origens em paralelo (1 thread por origem)

# OSRM público — endpoint de tabela de distâncias (muito mais eficiente)
OSRM_TABLE_URL = "http://router.project-osrm.org/table/v1/driving/{coords}?sources=0&annotations=distance"

# Base de dados — kelvins/municipios-brasileiros (MIT License)
CSV_URL = "https://raw.githubusercontent.com/kelvins/municipios-brasileiros/main/csv/municipios.csv"

UF_MAP = {
    11:"RO", 12:"AC", 13:"AM", 14:"RR", 15:"PA", 16:"AP", 17:"TO",
    21:"MA", 22:"PI", 23:"CE", 24:"RN", 25:"PB", 26:"PE", 27:"AL",
    28:"SE", 29:"BA", 31:"MG", 32:"ES", 33:"RJ", 35:"SP", 41:"PR",
    42:"SC", 43:"RS", 50:"MS", 51:"MT", 52:"GO", 53:"DF"
}

# ──────────────────────────────────────────────────────────────────────────────
# ORIGENS
# ──────────────────────────────────────────────────────────────────────────────
ORIGINS = [
    {"label": "Linhares ES",            "lat": -19.3939, "lon": -40.0647},
    {"label": "São José dos Pinhais PR","lat": -25.5350, "lon": -49.2073},
    {"label": "Eusébio CE",             "lat":  -3.8897, "lon": -38.4544},
    {"label": "Serra ES",               "lat": -20.1286, "lon": -40.3083},
]

# ──────────────────────────────────────────────────────────────────────────────
# ESTILOS EXCEL
# ──────────────────────────────────────────────────────────────────────────────
HDR_BG     = "1A3A6B"
GRP_COLORS = ["D6E4F0", "D5F5E3", "FDEBD0", "F9EBEA"]
ALT_LIGHT  = "F2F2F2"
BORDER_CLR = "BDBDBD"

def hfill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def brd():
    t = Side(style="thin", color=BORDER_CLR)
    return Border(left=t, right=t, top=t, bottom=t)


# ──────────────────────────────────────────────────────────────────────────────
# STEP 1 — Baixar / carregar base de municípios
# ──────────────────────────────────────────────────────────────────────────────
def carregar_municipios():
    if not os.path.exists(MUNICIPIOS_CSV):
        print("📥 Baixando base de municípios do GitHub...")
        r = requests.get(CSV_URL, timeout=30)
        r.raise_for_status()
        with open(MUNICIPIOS_CSV, "w", encoding="utf-8") as f:
            f.write(r.text)
        print(f"   ✔ Salvo em '{MUNICIPIOS_CSV}'")
    else:
        print(f"📂 Usando base local: '{MUNICIPIOS_CSV}'")

    municipios = []
    with open(MUNICIPIOS_CSV, encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            try:
                cod_uf   = int(row["codigo_uf"])
                uf       = UF_MAP.get(cod_uf, "??")
                nome     = row["nome"].strip()
                lat      = float(row["latitude"])
                lon      = float(row["longitude"])
                cod_ibge = int(row["codigo_ibge"])
                municipios.append((nome, uf, lat, lon, cod_ibge))
            except (ValueError, KeyError):
                continue

    municipios.sort(key=lambda x: (x[1], x[0]))
    print(f"   ✔ {len(municipios):,} municípios carregados")
    return municipios


# ──────────────────────────────────────────────────────────────────────────────
# STEP 2 — Progresso (retomada automática)
# ──────────────────────────────────────────────────────────────────────────────
_prog_lock = threading.Lock()

def carregar_progresso(n_municipios):
    if os.path.exists(PROGRESSO_FILE):
        with open(PROGRESSO_FILE, encoding="utf-8") as f:
            salvo = json.load(f)
        prog = {int(k): v for k, v in salvo.items()}
        calculados = sum(
            1 for oi in range(len(ORIGINS))
            for v in prog.get(oi, []) if v is not None
        )
        print(f"♻  Progresso encontrado — {calculados:,} rotas já calculadas")
    else:
        prog = {}

    for i in range(len(ORIGINS)):
        if i not in prog or len(prog[i]) != n_municipios:
            existing = prog.get(i, [])
            while len(existing) < n_municipios:
                existing.append(None)
            prog[i] = existing[:n_municipios]

    return prog


def salvar_progresso(prog):
    with _prog_lock:
        with open(PROGRESSO_FILE, "w", encoding="utf-8") as f:
            json.dump({str(k): v for k, v in prog.items()}, f)


# ──────────────────────────────────────────────────────────────────────────────
# STEP 3 — OSRM /table: uma origem → até BATCH_SIZE destinos por requisição
# ──────────────────────────────────────────────────────────────────────────────
def get_distances_batch(orig_lat, orig_lon, destinos):
    """
    Consulta OSRM /table com 1 origem e N destinos (até BATCH_SIZE).
    Retorna lista de distâncias em km (float ou None) na mesma ordem de `destinos`.
    `destinos` é lista de (lat, lon).
    """
    # Formato: origem primeiro, depois destinos
    coords_parts = [f"{orig_lon},{orig_lat}"]
    for lat_d, lon_d in destinos:
        coords_parts.append(f"{lon_d},{lat_d}")

    coords_str = ";".join(coords_parts)
    url = OSRM_TABLE_URL.format(coords=coords_str)

    for tentativa in range(MAX_RETRIES):
        try:
            resp = requests.get(url, timeout=30)
            if resp.status_code == 429:
                time.sleep(10)
                continue
            data = resp.json()
            if data.get("code") == "Ok":
                # distances[0] = linha da origem (índice 0) para todos os destinos
                row = data["distances"][0]
                # row[0] = distância da origem para ela mesma (0), row[1..] = destinos
                result = []
                for metros in row[1:]:  # pula o índice 0 (origem → origem)
                    if metros is None:
                        result.append(None)
                    else:
                        result.append(round(metros / 1000, 1))
                return result
            else:
                return [None] * len(destinos)
        except requests.exceptions.Timeout:
            time.sleep(3)
        except Exception:
            time.sleep(2)
    return [None] * len(destinos)


# ──────────────────────────────────────────────────────────────────────────────
# STEP 4 — Processar uma origem completa (chamada em thread separada)
# ──────────────────────────────────────────────────────────────────────────────
def processar_origem(orig_idx, orig, municipios, prog, print_lock):
    n = len(municipios)

    # Verificar se já está completo
    calculados = sum(1 for v in prog[orig_idx] if v is not None)
    if calculados == n:
        with print_lock:
            print(f"\n✅ [{orig['label']}] já completo ({n:,}/{n:,}), pulando.")
        return

    # Identificar índices pendentes
    pendentes = [i for i in range(n) if prog[orig_idx][i] is None]

    with print_lock:
        print(f"\n📍 [{orig['label']}]  {calculados:,}/{n:,} já calculados  |  {len(pendentes):,} pendentes")

    req_ok = req_err = 0
    inicio = time.time()
    total_pendentes = len(pendentes)

    # Processar em lotes
    for batch_start in range(0, total_pendentes, BATCH_SIZE):
        lote_idx = pendentes[batch_start : batch_start + BATCH_SIZE]
        destinos  = [(municipios[i][2], municipios[i][3]) for i in lote_idx]  # (lat, lon) — índices 2,3 da tupla (nome,uf,lat,lon,cod_ibge)

        distancias = get_distances_batch(orig["lat"], orig["lon"], destinos)

        for i_mun, km in zip(lote_idx, distancias):
            prog[orig_idx][i_mun] = km
            if km is not None:
                req_ok += 1
            else:
                req_err += 1

        # Salvar progresso a cada lote
        salvar_progresso(prog)

        # Log de progresso
        feitos    = batch_start + len(lote_idx)
        pct       = round(feitos / total_pendentes * 100)
        bar       = "█" * (pct // 5) + "░" * (20 - pct // 5)
        decorrido = time.time() - inicio
        vel       = feitos / decorrido if decorrido > 0 else 1
        restam    = total_pendentes - feitos
        eta       = timedelta(seconds=int(restam / vel)) if vel > 0 else "?"
        with print_lock:
            print(
                f"\r   [{orig['label'][:18]:<18}] [{bar}] {pct:3d}%  "
                f"{feitos:,}/{total_pendentes:,}  ✔{req_ok:,} ✘{req_err}  ETA:{eta}   ",
                end="", flush=True
            )

        time.sleep(PAUSE_BETWEEN)

    with print_lock:
        print(f"\n   ✔ [{orig['label']}] concluído — {req_ok:,} rotas  |  {req_err} sem rota")


# ──────────────────────────────────────────────────────────────────────────────
# STEP 5 — Calcular todas as distâncias (paralelo por origem)
# ──────────────────────────────────────────────────────────────────────────────
def calcular_distancias(municipios):
    n    = len(municipios)
    prog = carregar_progresso(n)

    total_rotas     = n * len(ORIGINS)
    rotas_feitas    = sum(
        1 for oi in range(len(ORIGINS)) for v in prog[oi] if v is not None
    )
    rotas_restantes = total_rotas - rotas_feitas
    lotes_restantes = math.ceil(rotas_restantes / BATCH_SIZE)
    tempo_est       = timedelta(seconds=int(lotes_restantes * PAUSE_BETWEEN))

    print(f"\n⏱  {rotas_restantes:,} rotas restantes em ~{lotes_restantes} lotes")
    print(f"   Tempo estimado (paralelo, {MAX_WORKERS} origens simultâneas): {tempo_est}")

    print_lock = threading.Lock()

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = {
            executor.submit(processar_origem, oi, orig, municipios, prog, print_lock): orig["label"]
            for oi, orig in enumerate(ORIGINS)
        }
        for future in as_completed(futures):
            label = futures[future]
            try:
                future.result()
            except Exception as exc:
                with print_lock:
                    print(f"\n⚠️  Erro em [{label}]: {exc}")

    return prog


# ──────────────────────────────────────────────────────────────────────────────
# STEP 6 — Gerar Excel
# ──────────────────────────────────────────────────────────────────────────────
def gerar_excel(municipios, prog):
    n = len(municipios)
    print(f"\n📊 Gerando Excel com {n:,} linhas...")

    wb = openpyxl.Workbook()

    # ── Aba principal ──────────────────────────────────────────────────────────
    ws = wb.active
    ws.title = "Distâncias e Leadtime"
    ws.freeze_panes = "F3"

    last_col = get_column_letter(5 + len(ORIGINS) * 2)
    ws.merge_cells(f"A1:{last_col}1")
    ws["A1"] = (
        f"📦 DISTÂNCIAS RODOVIÁRIAS (OSRM/OpenStreetMap) — {n:,} MUNICÍPIOS  |  "
        f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    )
    ws["A1"].font      = Font(bold=True, size=12, color="FFFFFF", name="Arial")
    ws["A1"].fill      = hfill(HDR_BG)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    headers = ["Cód. IBGE", "Município", "Estado", "Lat", "Lon"]
    for orig in ORIGINS:
        headers.append(f"Dist KM\n{orig['label']}")
        headers.append(f"Lead (dias)\n{orig['label']}")

    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=2, column=ci, value=h)
        if ci <= 5:
            c.fill = hfill(HDR_BG)
            c.font = Font(bold=True, size=9, color="FFFFFF", name="Arial")
        else:
            grp    = (ci - 6) // 2
            c.fill = hfill(GRP_COLORS[grp % len(GRP_COLORS)])
            c.font = Font(bold=True, size=9, name="Arial")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = brd()
    ws.row_dimensions[2].height = 36

    for r_idx in range(n):
        nome, uf, lat, lon, cod_ibge = municipios[r_idx]
        is_alt    = (r_idx % 2 == 0)
        row_vals  = [cod_ibge, nome, uf, lat, lon]

        for orig_idx in range(len(ORIGINS)):
            km = prog[orig_idx][r_idx]
            row_vals.append(km)
            row_vals.append(max(math.ceil(km / SPEED_KM_DAY), 1) if km is not None else None)

        for ci, val in enumerate(row_vals, 1):
            c = ws.cell(row=r_idx + 3, column=ci, value=val)
            c.border = brd()
            c.font   = Font(size=9, name="Arial")

            if ci <= 1:
                c.alignment = Alignment(horizontal="center", vertical="center")
                if is_alt: c.fill = hfill(ALT_LIGHT)
            elif ci <= 3:
                c.alignment = Alignment(horizontal="left", vertical="center")
                if is_alt: c.fill = hfill(ALT_LIGHT)
            elif ci <= 5:
                c.alignment     = Alignment(horizontal="center", vertical="center")
                c.number_format = "0.0000"
                if is_alt: c.fill = hfill(ALT_LIGHT)
            else:
                c.alignment = Alignment(horizontal="center", vertical="center")
                grp = (ci - 6) // 2
                if is_alt:
                    c.fill = hfill(GRP_COLORS[grp % len(GRP_COLORS)])
                c.number_format = "#,##0.0" if (ci - 6) % 2 == 0 else "0"

        if (r_idx + 1) % 1000 == 0:
            print(f"   {r_idx + 1:,}/{n:,} linhas escritas...")

    col_widths = [10, 28, 6, 10, 10] + [13, 11] * len(ORIGINS)
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ── Aba Resumo ─────────────────────────────────────────────────────────────
    ws2 = wb.create_sheet("Resumo por Origem")
    ws2.merge_cells("A1:F1")
    ws2["A1"] = "RESUMO — Estatísticas por Origem (Distâncias Rodoviárias Reais)"
    ws2["A1"].font      = Font(bold=True, size=12, color="FFFFFF", name="Arial")
    ws2["A1"].fill      = hfill(HDR_BG)
    ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 28

    for ci, h in enumerate(
        ["Origem","Municípios c/ Rota","Dist Mín (km)","Dist Máx (km)","Dist Média (km)","Leadtime Médio (dias)"], 1
    ):
        c = ws2.cell(row=2, column=ci, value=h)
        c.font      = Font(bold=True, size=10, color="FFFFFF", name="Arial")
        c.fill      = hfill(HDR_BG)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = brd()
    ws2.row_dimensions[2].height = 32

    for ri, (orig, oi) in enumerate(zip(ORIGINS, range(len(ORIGINS))), 3):
        kms   = [prog[oi][i] for i in range(n) if prog[oi][i] is not None]
        leads = [max(math.ceil(k / SPEED_KM_DAY), 1) for k in kms]
        vals  = [
            orig["label"], len(kms),
            round(min(kms), 1)              if kms else "-",
            round(max(kms), 1)              if kms else "-",
            round(sum(kms) / len(kms), 1)   if kms else "-",
            round(sum(leads)/len(leads), 1) if leads else "-",
        ]
        for ci, v in enumerate(vals, 1):
            c = ws2.cell(row=ri, column=ci, value=v)
            c.fill      = hfill(GRP_COLORS[(ri - 3) % len(GRP_COLORS)])
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border    = brd()
            c.font      = Font(size=10, name="Arial")
            if ci in [3, 4, 5] and isinstance(v, float):
                c.number_format = "#,##0.0"

    for i, w in enumerate([32, 18, 15, 15, 17, 20], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    # ── Aba Configurações ──────────────────────────────────────────────────────
    ws3 = wb.create_sheet("Configurações")
    ws3.merge_cells("A1:C1")
    ws3["A1"] = "Parâmetros utilizados"
    ws3["A1"].font      = Font(bold=True, size=11, color="FFFFFF", name="Arial")
    ws3["A1"].fill      = hfill(HDR_BG)
    ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")

    params = [
        ("Fonte das distâncias",     "OSRM (router.project-osrm.org)",           "Gratuito, sem chave de API"),
        ("Base de dados",            "OpenStreetMap",                             "Mapa colaborativo mundial"),
        ("Fonte dos municípios",     "github.com/kelvins/municipios-brasileiros", "MIT License — 5.570 registros"),
        ("Modo de transporte",       "Driving (carro/caminhão)",                  ""),
        ("Velocidade de referência", f"{SPEED_KM_DAY} km/dia",                   "Base para cálculo de leadtime"),
        ("Leadtime mínimo",          "1 dia",                                     ""),
        ("Fórmula leadtime",         "=ARREDONDAR.PARA.CIMA(Dist/500;0)",         "Dias inteiros, arredondados acima"),
        ("Total municípios",         str(n),                                      ""),
        ("Versão",                   "Otimizada — OSRM /table + paralelo",        ""),
        ("Data de geração",          datetime.now().strftime("%d/%m/%Y %H:%M"),   ""),
    ]
    for ri, (k, v, obs) in enumerate(params, 2):
        ws3.cell(row=ri, column=1, value=k).font  = Font(bold=True, size=10, name="Arial")
        ws3.cell(row=ri, column=2, value=v).font  = Font(size=10, name="Arial")
        ws3.cell(row=ri, column=3, value=obs).font = Font(size=9, color="555555", name="Arial")

    ri = len(params) + 3
    ws3.cell(row=ri, column=1, value="Origens:").font = Font(bold=True, size=10, name="Arial")
    for orig in ORIGINS:
        ri += 1
        ws3.cell(row=ri, column=1, value=f"  • {orig['label']}").font = Font(size=10, name="Arial")
        ws3.cell(row=ri, column=2, value=f"Lat {orig['lat']}, Lon {orig['lon']}").font = Font(size=10, name="Arial")

    for i, w in enumerate([32, 45, 50], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    print("   Salvando arquivo (pode demorar alguns segundos)...")
    wb.save(OUTPUT_FILE)
    print(f"✅ Excel salvo: {OUTPUT_FILE}")


# ──────────────────────────────────────────────────────────────────────────────
# MAIN
# ──────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    print("=" * 68)
    print("  DISTÂNCIAS RODOVIÁRIAS REAIS — OSRM / OpenStreetMap  [OTIMIZADO]")
    print(f"  ✅ Gratuito — sem chave de API, sem billing")
    print(f"  {len(ORIGINS)} origens  |  ~5.570 municípios  |  {SPEED_KM_DAY} km/dia")
    print(f"  🚀 Modo: lotes de {BATCH_SIZE} destinos/req + {MAX_WORKERS} origens em paralelo")
    print("=" * 68)

    municipios = carregar_municipios()
    n = len(municipios)

    total_rotas  = n * len(ORIGINS)
    total_lotes  = math.ceil(n / BATCH_SIZE) * len(ORIGINS)
    # Com paralelismo: lotes divididos pelas 4 origens simultâneas
    lotes_efetivos = math.ceil(total_lotes / MAX_WORKERS)
    tempo_est    = timedelta(seconds=int(lotes_efetivos * PAUSE_BETWEEN))

    print(f"\n📋 {total_rotas:,} rotas → ~{total_lotes} lotes de até {BATCH_SIZE} destinos")
    print(f"⏱  Tempo estimado (paralelo): {tempo_est}  (vs horas na versão original)")
    print(f"💾 Progresso salvo automaticamente — pode interromper e retomar\n")

    resposta = input("Continuar? (s/n): ").strip().lower()
    if resposta != "s":
        print("Abortado.")
        sys.exit(0)

    prog = calcular_distancias(municipios)
    gerar_excel(municipios, prog)

    if os.path.exists(PROGRESSO_FILE):
        os.remove(PROGRESSO_FILE)

    sem_rota = sum(
        1 for oi in range(len(ORIGINS)) for i in range(n) if prog[oi][i] is None
    )
    print(f"\n📋 {total_rotas:,} rotas calculadas  |  {sem_rota} sem rota disponível")
    print("✔ Concluído!\n")