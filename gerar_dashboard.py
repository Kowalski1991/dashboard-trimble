# ============================================================
#  DASHBOARD TRIMBLE — Gerador Automático
#  Autor: gerado via Claude (Anthropic)
#  Como usar: python gerar_dashboard.py
# ============================================================

import openpyxl
import json
import os
import sys
import webbrowser
from datetime import datetime, time
from collections import defaultdict

# ────────────────────────────────────────────────────────────
#  CONFIGURAÇÃO — ajuste o caminho se necessário
# ────────────────────────────────────────────────────────────
CAMINHO_PLANILHA = r"C:\Users\juliana.kowalski.FAGUNDES\OneDrive - fagundes.com\CCI - Conferências\CONTROLE DE TRATATIVAS TRIMBLE - OCORRÊNCIAS-py.xlsm"
PASTA_SAIDA = os.path.dirname(os.path.abspath(__file__))
NOME_HTML = "dashboard_trimble.html"

# ────────────────────────────────────────────────────────────
#  LEITURA DA PLANILHA
# ────────────────────────────────────────────────────────────
def ler_planilha(caminho):
    print(f"\n📂 Lendo planilha...")
    print(f"   {caminho}")
    
    if not os.path.exists(caminho):
        print(f"\n❌ ERRO: Arquivo não encontrado!")
        print(f"   Verifique se o OneDrive está sincronizado.")
        input("\nPressione Enter para fechar...")
        sys.exit(1)
    
    try:
        wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
    except Exception as e:
        print(f"\n❌ ERRO ao abrir planilha: {e}")
        print("   Feche o arquivo no Excel e tente novamente.")
        input("\nPressione Enter para fechar...")
        sys.exit(1)

    DIAS_PT = {0:"Segunda",1:"Terça",2:"Quarta",3:"Quinta",4:"Sexta",5:"Sábado",6:"Domingo"}

    # ── Aba principal ──
    print("   ✔ Lendo aba principal...")
    ws = wb["Acomp de ocorrência new"]
    main_data = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0 or row[0] is None:
            continue
        obra, frota, colab, controlador, dia, hora, evento, qtd, tratativa = (row + (None,)*16)[:9]

        if isinstance(dia, datetime):
            dia_str = dia.strftime("%Y-%m-%d")
            dia_semana = DIAS_PT[dia.weekday()]
        else:
            dia_str = None
            dia_semana = None

        if isinstance(hora, time):
            hora_int = hora.hour
        elif isinstance(hora, float):
            hora_int = int(hora * 24)
        else:
            hora_int = None

        qtd_val = int(qtd) if isinstance(qtd, (int, float)) else 0

        main_data.append({
            "obra": str(obra).strip() if obra else "",
            "colaborador": str(colab).strip() if colab else "",
            "controlador": str(controlador).strip() if controlador else "",
            "data": dia_str,
            "hora_int": hora_int,
            "dia_semana": dia_semana,
            "evento": str(evento).strip() if evento else "",
            "qtd": qtd_val,
            "tratativa": str(tratativa).strip() if tratativa else "",
        })

    # ── Aba SKU ──
    print("   ✔ Lendo aba REGISTRO-FD...")
    ws2 = wb["REGISTRO-FD"]
    sku_data = []
    for i, row in enumerate(ws2.iter_rows(values_only=True)):
        if i == 0 or row[0] is None:
            continue
        obra, frota, colab, controlador, dia, hora, evento, qtd, tratativa, sku, registro, desconsiderado, motivo = (row + (None,)*20)[:13]

        if isinstance(dia, datetime):
            dia_str = dia.strftime("%Y-%m-%d")
        else:
            dia_str = None

        if isinstance(hora, time):
            hora_str = hora.strftime("%H:%M")
        elif isinstance(hora, float):
            h = int(hora * 24)
            m = int((hora * 24 - h) * 60)
            hora_str = f"{h:02d}:{m:02d}"
        else:
            hora_str = str(hora) if hora else ""

        sku_data.append({
            "obra": str(obra).strip() if obra else "",
            "colaborador": str(colab).strip() if colab else "",
            "controlador": str(controlador).strip() if controlador else "",
            "data": dia_str,
            "hora": hora_str,
            "evento": str(evento).strip() if evento else "",
            "qtd": int(qtd) if isinstance(qtd, (int, float)) else 0,
            "tratativa": str(tratativa).strip() if tratativa else "",
            "sku": str(sku).strip() if sku else "",
            "registro": str(registro).strip() if registro else "",
            "desconsiderado": str(desconsiderado).strip() if desconsiderado else "",
        })

    wb.close()
    print(f"   ✔ {len(main_data):,} registros principais")
    print(f"   ✔ {len(sku_data):,} registros de SKU")
    return main_data, sku_data


# ────────────────────────────────────────────────────────────
#  PROCESSAMENTO ANALÍTICO
# ────────────────────────────────────────────────────────────
def processar(main_data, sku_data):
    print("\n⚙️  Processando análises...")

    positivos = [r for r in main_data if "POSITIVO" in r["tratativa"].upper()]

    # Colaboradores
    colab_qtd = defaultdict(int)
    colab_obra = {}
    for r in positivos:
        c = r["colaborador"]
        if c and c not in ("SEM IDENTIFICAÇÃO", ""):
            colab_qtd[c] += r["qtd"] if r["qtd"] else 1
            if c not in colab_obra:
                colab_obra[c] = r["obra"]

    top_colab = sorted(colab_qtd.items(), key=lambda x: x[1], reverse=True)[:30]

    # Obras
    obra_qtd = defaultdict(int)
    for r in positivos:
        obra_qtd[r["obra"]] += r["qtd"] if r["qtd"] else 1
    top_obra = sorted(obra_qtd.items(), key=lambda x: x[1], reverse=True)[:20]

    # Faixa horária
    faixa_hora_total = defaultdict(int)
    faixa_hora_pos   = defaultdict(int)
    for r in main_data:
        if r["hora_int"] is not None:
            faixa = (r["hora_int"] // 2) * 2
            faixa_hora_total[faixa] += r["qtd"] if r["qtd"] else 1
    for r in positivos:
        if r["hora_int"] is not None:
            faixa = (r["hora_int"] // 2) * 2
            faixa_hora_pos[faixa] += r["qtd"] if r["qtd"] else 1

    # Dia da semana
    order_dias = ["Segunda","Terça","Quarta","Quinta","Sexta","Sábado","Domingo"]
    dia_sem = defaultdict(int)
    for r in positivos:
        if r["dia_semana"]:
            dia_sem[r["dia_semana"]] += r["qtd"] if r["qtd"] else 1

    # Tipos positivos
    tipo_pos = defaultdict(int)
    for r in positivos:
        tipo_pos[r["tratativa"]] += r["qtd"] if r["qtd"] else 1

    # Controladores
    controlador_stats = defaultdict(int)
    for r in positivos:
        controlador_stats[r["controlador"]] += 1

    # Risco
    risk_levels = {}
    for c, v in colab_qtd.items():
        if v >= 50:   risk_levels[c] = "ALTO"
        elif v >= 20: risk_levels[c] = "MÉDIO"
        elif v >= 10: risk_levels[c] = "BAIXO"

    # SKU
    sku_obra = defaultdict(int)
    for s in sku_data:
        sku_obra[s["obra"]] += 1
    top_sku_obra = sorted(sku_obra.items(), key=lambda x: x[1], reverse=True)[:15]

    pendentes_list = [s for s in sku_data
                      if s["desconsiderado"] in ("AGUARDANDO RESPOSTA", "SEM RETORNO DA OBRA")][:500]

    # Tabela de positivos (últimos 5000)
    pos_table = []
    for r in positivos[-5000:]:
        pos_table.append({
            "data": r["data"],
            "colaborador": r["colaborador"],
            "obra": r["obra"],
            "controlador": r["controlador"],
            "tratativa": r["tratativa"],
            "qtd": r["qtd"],
            "dia_semana": r["dia_semana"],
            "hora_int": r["hora_int"]
        })

    datas = [r["data"] for r in main_data if r["data"]]

    analytics = {
        "gerado_em": datetime.now().strftime("%d/%m/%Y %H:%M"),
        "top_colab": top_colab,
        "top_obra": top_obra,
        "faixa_hora_total": [[f"{k:02d}:00-{(k+2):02d}:00", v] for k, v in sorted(faixa_hora_total.items())],
        "faixa_hora_pos":   [[f"{k:02d}:00-{(k+2):02d}:00", v] for k, v in sorted(faixa_hora_pos.items())],
        "dia_semana": [[d, dia_sem.get(d, 0)] for d in order_dias],
        "tipo_pos": sorted(tipo_pos.items(), key=lambda x: x[1], reverse=True),
        "controladores": sorted(controlador_stats.items(), key=lambda x: x[1], reverse=True),
        "sku_total": len(sku_data),
        "sku_com_imagem":    len([s for s in sku_data if s["registro"] == "IMAGEM REGISTRADA"]),
        "sku_sem_registro":  len([s for s in sku_data if s["registro"] == "SEM REGISTRO"]),
        "sku_desconsiderado":len([s for s in sku_data if s["desconsiderado"] == "DESCONSIDERADO PELA OBRA"]),
        "sku_aguardando":    len([s for s in sku_data if s["desconsiderado"] == "AGUARDANDO RESPOSTA"]),
        "sku_sem_retorno":   len([s for s in sku_data if s["desconsiderado"] == "SEM RETORNO DA OBRA"]),
        "pendentes_list": pendentes_list,
        "top_sku_obra": top_sku_obra,
        "risk_levels": risk_levels,
        "colab_obra": colab_obra,
        "total_positivos": len(positivos),
        "total_registros": len(main_data),
        "pos_table": pos_table,
        "colab_risk_high": len([v for v in colab_qtd.values() if v >= 50]),
        "colab_risk_med":  len([v for v in colab_qtd.values() if 20 <= v < 50]),
        "colab_risk_low":  len([v for v in colab_qtd.values() if 10 <= v < 20]),
        "data_inicio": min(datas) if datas else "",
        "data_fim":    max(datas) if datas else "",
    }

    print(f"   ✔ {len(positivos):,} positivos | {len(sku_data):,} SKUs | {len(pendentes_list):,} pendentes")
    return analytics


# ────────────────────────────────────────────────────────────
#  GERAÇÃO DO HTML
# ────────────────────────────────────────────────────────────
HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard Trimble — Controle de Ocorrências</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<link href="https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=DM+Mono:wght@400;500&display=swap" rel="stylesheet">
<style>
  :root {
    --bg:#0a0e1a; --surface:#111827; --surface2:#1a2235; --border:#1f2d45;
    --accent:#f59e0b; --accent2:#3b82f6; --accent3:#10b981;
    --danger:#ef4444; --warn:#f97316; --text:#f1f5f9; --muted:#64748b; --muted2:#94a3b8;
    --radius:12px;
  }
  *{margin:0;padding:0;box-sizing:border-box;}
  body{font-family:'DM Mono',monospace;background:var(--bg);color:var(--text);min-height:100vh;}
  header{background:linear-gradient(135deg,#0f172a,#1e1b4b,#0f172a);border-bottom:1px solid var(--border);
    padding:0 2rem;position:sticky;top:0;z-index:100;display:flex;align-items:center;justify-content:space-between;height:64px;}
  .logo{display:flex;align-items:center;gap:12px;}
  .logo-icon{width:36px;height:36px;background:var(--accent);border-radius:8px;display:flex;align-items:center;
    justify-content:center;font-weight:800;font-family:'Syne',sans-serif;font-size:14px;color:#000;}
  .logo-text{font-family:'Syne',sans-serif;font-size:1rem;font-weight:700;letter-spacing:.05em;}
  .logo-sub{font-size:.65rem;color:var(--muted2);letter-spacing:.1em;text-transform:uppercase;}
  .header-right{display:flex;align-items:center;gap:.75rem;}
  .period-badge{background:var(--surface2);border:1px solid var(--border);border-radius:6px;
    padding:4px 12px;font-size:.7rem;color:var(--muted2);}
  .update-badge{background:#14532d;border:1px solid #166534;border-radius:6px;
    padding:4px 12px;font-size:.7rem;color:#86efac;}
  nav{background:var(--surface);border-bottom:1px solid var(--border);padding:0 2rem;
    display:flex;gap:0;overflow-x:auto;}
  .tab{padding:14px 20px;cursor:pointer;font-size:.78rem;font-family:'Syne',sans-serif;font-weight:600;
    letter-spacing:.05em;color:var(--muted2);border-bottom:3px solid transparent;transition:all .2s;white-space:nowrap;}
  .tab:hover{color:var(--text);}
  .tab.active{color:var(--accent);border-bottom-color:var(--accent);}
  main{padding:2rem;max-width:1600px;margin:0 auto;}
  .section{display:none;} .section.active{display:block;}
  .filter-bar{background:var(--surface);border:1px solid var(--border);border-radius:var(--radius);
    padding:1rem 1.5rem;margin-bottom:1.5rem;display:flex;gap:1rem;flex-wrap:wrap;align-items:center;}
  .filter-bar label{font-size:.7rem;color:var(--muted2);letter-spacing:.08em;text-transform:uppercase;}
  .filter-bar input,.filter-bar select{background:var(--surface2);border:1px solid var(--border);
    border-radius:6px;color:var(--text);padding:6px 12px;font-size:.78rem;font-family:'DM Mono',monospace;outline:none;}
  .filter-bar input:focus,.filter-bar select:focus{border-color:var(--accent2);}
  .filter-group{display:flex;flex-direction:column;gap:4px;}
  .btn{padding:8px 16px;border-radius:6px;border:none;cursor:pointer;font-size:.75rem;
    font-family:'Syne',sans-serif;font-weight:600;letter-spacing:.05em;transition:all .15s;}
  .btn-primary{background:var(--accent);color:#000;} .btn-primary:hover{background:#d97706;}
  .btn-ghost{background:var(--surface2);color:var(--text);border:1px solid var(--border);}
  .btn-ghost:hover{border-color:var(--accent2);}
  .kpi-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(200px,1fr));gap:1rem;margin-bottom:1.5rem;}
  .kpi{background:var(--surface);border:1px solid var(--border);border-radius:var(--radius);
    padding:1.2rem;position:relative;overflow:hidden;transition:transform .2s,border-color .2s;}
  .kpi:hover{transform:translateY(-2px);border-color:var(--accent2);}
  .kpi::before{content:'';position:absolute;top:0;left:0;right:0;height:3px;}
  .kpi.yellow::before{background:var(--accent);} .kpi.blue::before{background:var(--accent2);}
  .kpi.green::before{background:var(--accent3);} .kpi.red::before{background:var(--danger);}
  .kpi.orange::before{background:var(--warn);}
  .kpi-label{font-size:.65rem;color:var(--muted2);letter-spacing:.12em;text-transform:uppercase;margin-bottom:.4rem;}
  .kpi-value{font-family:'Syne',sans-serif;font-size:2rem;font-weight:800;line-height:1;}
  .kpi-sub{font-size:.65rem;color:var(--muted);margin-top:.3rem;}
  .charts-grid{display:grid;grid-template-columns:1fr 1fr;gap:1.5rem;margin-bottom:1.5rem;}
  .chart-card{background:var(--surface);border:1px solid var(--border);border-radius:var(--radius);padding:1.5rem;}
  .chart-full{grid-column:1/-1;}
  .chart-title{font-family:'Syne',sans-serif;font-weight:700;font-size:.85rem;letter-spacing:.05em;
    margin-bottom:1rem;display:flex;align-items:center;gap:8px;}
  .chart-badge{background:var(--surface2);border:1px solid var(--border);border-radius:4px;
    padding:2px 8px;font-size:.6rem;color:var(--muted2);font-family:'DM Mono',monospace;}
  .chart-container{position:relative;height:260px;}
  .chart-container-sm{position:relative;height:200px;}
  .ranking{display:flex;flex-direction:column;gap:.4rem;max-height:400px;overflow-y:auto;}
  .ranking-item{display:grid;grid-template-columns:24px 1fr auto auto;align-items:center;
    gap:.75rem;padding:.6rem .8rem;border-radius:8px;background:var(--surface2);transition:background .15s;}
  .ranking-item:hover{background:var(--border);}
  .rank-num{font-size:.65rem;color:var(--muted);font-weight:500;text-align:center;}
  .rank-num.gold{color:#fbbf24;font-weight:700;} .rank-num.silver{color:#94a3b8;font-weight:700;}
  .rank-num.bronze{color:#d97706;font-weight:700;}
  .rank-name{font-size:.75rem;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
  .rank-bar-wrap{width:80px;}
  .rank-bar{height:4px;background:var(--border);border-radius:2px;overflow:hidden;}
  .rank-bar-fill{height:100%;background:var(--accent);border-radius:2px;transition:width .6s ease;}
  .rank-val{font-size:.75rem;font-weight:600;color:var(--accent);min-width:40px;text-align:right;}
  .table-wrap{max-height:400px;overflow-y:auto;border-radius:8px;border:1px solid var(--border);}
  table{width:100%;border-collapse:collapse;font-size:.72rem;}
  thead th{background:var(--surface2);padding:.7rem 1rem;text-align:left;font-size:.62rem;
    letter-spacing:.1em;text-transform:uppercase;color:var(--muted2);position:sticky;top:0;z-index:1;
    border-bottom:1px solid var(--border);}
  tbody td{padding:.55rem 1rem;border-bottom:1px solid var(--border);}
  tbody tr:hover td{background:var(--surface2);}
  .badge{display:inline-block;padding:2px 8px;border-radius:4px;font-size:.62rem;font-weight:600;letter-spacing:.05em;}
  .badge-alto{background:#7f1d1d;color:#fca5a5;} .badge-medio{background:#78350f;color:#fcd34d;}
  .badge-baixo{background:#14532d;color:#86efac;} .badge-info{background:#1e3a5f;color:#93c5fd;}
  .badge-warn{background:#78350f;color:#fdba74;}
  .sku-search{width:100%;padding:.6rem 1rem;margin-bottom:1rem;background:var(--surface2);
    border:1px solid var(--border);border-radius:8px;color:var(--text);
    font-family:'DM Mono',monospace;font-size:.75rem;outline:none;}
  .sku-search:focus{border-color:var(--accent2);}
  .risk-gauges{display:grid;grid-template-columns:repeat(3,1fr);gap:1rem;margin-bottom:1.5rem;}
  .gauge-card{background:var(--surface);border:1px solid var(--border);border-radius:var(--radius);
    padding:1.2rem;text-align:center;}
  .gauge-num{font-family:'Syne',sans-serif;font-size:2.5rem;font-weight:800;}
  .gauge-num.red{color:var(--danger);} .gauge-num.orange{color:var(--warn);}
  .gauge-num.green{color:var(--accent3);}
  .gauge-label{font-size:.65rem;color:var(--muted2);margin-top:.3rem;letter-spacing:.08em;text-transform:uppercase;}
  .gauge-sub{font-size:.7rem;color:var(--muted);margin-top:.2rem;}
  .alert-card{background:#1a1010;border:1px solid #7f1d1d;border-left:4px solid var(--danger);
    border-radius:var(--radius);padding:1rem 1.5rem;margin-bottom:1.5rem;display:flex;align-items:center;gap:1rem;}
  .alert-text{font-size:.78rem;line-height:1.6;}
  .alert-text strong{color:var(--danger);}
  .section-title{font-family:'Syne',sans-serif;font-weight:800;font-size:1.4rem;
    margin-bottom:1.5rem;display:flex;align-items:center;gap:.75rem;}
  .section-title span{font-size:1.5rem;}
  .text-muted{color:var(--muted2);}
  ::-webkit-scrollbar{width:6px;height:6px;}
  ::-webkit-scrollbar-track{background:var(--surface);}
  ::-webkit-scrollbar-thumb{background:var(--border);border-radius:3px;}
  ::-webkit-scrollbar-thumb:hover{background:var(--muted);}
  @media(max-width:768px){
    .charts-grid{grid-template-columns:1fr;} .risk-gauges{grid-template-columns:1fr;}
    main{padding:1rem;} header,nav{padding:0 1rem;}
  }
</style>
</head>
<body>
<header>
  <div class="logo">
    <div class="logo-icon">TR</div>
    <div>
      <div class="logo-text">TRIMBLE DASHBOARD</div>
      <div class="logo-sub">Controle de Ocorrências</div>
    </div>
  </div>
  <div class="header-right">
    <div class="update-badge">⟳ Atualizado: <span id="gen-time"></span></div>
    <div class="period-badge" id="period-badge"></div>
  </div>
</header>
<nav>
  <div class="tab active" onclick="showTab('overview',this)">📊 Visão Geral</div>
  <div class="tab" onclick="showTab('colaboradores',this)">👷 Colaboradores</div>
  <div class="tab" onclick="showTab('obras',this)">🏗️ Obras</div>
  <div class="tab" onclick="showTab('temporal',this)">⏰ Temporal</div>
  <div class="tab" onclick="showTab('risco',this)">⚠️ Risco</div>
  <div class="tab" onclick="showTab('sku',this)">📋 SKUs</div>
  <div class="tab" onclick="showTab('tabela',this)">🔍 Registros</div>
</nav>
<main>
  <div class="filter-bar">
    <div class="filter-group"><label>Data Início</label><input type="date" id="f-inicio" onchange="applyFilters()"></div>
    <div class="filter-group"><label>Data Fim</label><input type="date" id="f-fim" onchange="applyFilters()"></div>
    <div class="filter-group"><label>Obra</label><select id="f-obra" onchange="applyFilters()"><option value="">Todas</option></select></div>
    <div class="filter-group"><label>Tipo</label><select id="f-tipo" onchange="applyFilters()"><option value="">Todos</option></select></div>
    <button class="btn btn-ghost" onclick="resetFilters()">↺ Limpar</button>
    <span id="filter-count" style="font-size:.7rem;color:var(--muted2);margin-left:auto;"></span>
  </div>

  <div class="section active" id="section-overview">
    <div class="section-title"><span>📊</span> Visão Geral</div>
    <div class="kpi-grid" id="kpi-overview"></div>
    <div class="charts-grid">
      <div class="chart-card"><div class="chart-title">Tipos de Ocorrência Positiva <span class="chart-badge">RANKING</span></div><div class="chart-container"><canvas id="chart-tipos"></canvas></div></div>
      <div class="chart-card"><div class="chart-title">Controladores — Positivos <span class="chart-badge">EQUIPE</span></div><div class="chart-container"><canvas id="chart-controladores"></canvas></div></div>
      <div class="chart-card chart-full"><div class="chart-title">Positivos por Obra <span class="chart-badge">TOP 20</span></div><div class="chart-container"><canvas id="chart-obra-overview"></canvas></div></div>
    </div>
  </div>

  <div class="section" id="section-colaboradores">
    <div class="section-title"><span>👷</span> Análise por Colaborador</div>
    <div class="kpi-grid" id="kpi-colab"></div>
    <div class="charts-grid">
      <div class="chart-card chart-full"><div class="chart-title">Top 30 Colaboradores — Eventos Positivos <span class="chart-badge">SOMA QTD</span></div><div id="ranking-colab-wrap"></div></div>
    </div>
    <div class="chart-card" style="margin-top:0"><div class="chart-title">Distribuição Horária — Top 8 Colaboradores <span class="chart-badge">INCIDÊNCIA</span></div><div class="chart-container" style="height:300px"><canvas id="chart-colab-hora"></canvas></div></div>
  </div>

  <div class="section" id="section-obras">
    <div class="section-title"><span>🏗️</span> Análise por Obra</div>
    <div class="charts-grid">
      <div class="chart-card chart-full"><div class="chart-title">Ranking de Obras <span class="chart-badge">POSITIVOS</span></div><div id="ranking-obra-wrap"></div></div>
      <div class="chart-card"><div class="chart-title">Horário de Incidência por Obra <span class="chart-badge">TOP 8</span></div><div class="chart-container" style="height:320px"><canvas id="chart-obra-hora"></canvas></div></div>
      <div class="chart-card"><div class="chart-title">SKUs por Obra <span class="chart-badge">VOLUME</span></div><div class="chart-container" style="height:320px"><canvas id="chart-sku-obra"></canvas></div></div>
    </div>
  </div>

  <div class="section" id="section-temporal">
    <div class="section-title"><span>⏰</span> Análise Temporal</div>
    <div class="charts-grid">
      <div class="chart-card chart-full"><div class="chart-title">Faixa Horária — Todos os Eventos (2h em 2h) <span class="chart-badge">TOTAL</span></div><div class="chart-container"><canvas id="chart-hora-total"></canvas></div></div>
      <div class="chart-card chart-full"><div class="chart-title">Faixa Horária — Apenas Positivos <span class="chart-badge">POSITIVOS</span></div><div class="chart-container"><canvas id="chart-hora-pos"></canvas></div></div>
      <div class="chart-card"><div class="chart-title">Positivos por Dia da Semana <span class="chart-badge">INCIDÊNCIA</span></div><div class="chart-container"><canvas id="chart-dia-semana"></canvas></div></div>
      <div class="chart-card"><div class="chart-title">Horário Crítico — Insights <span class="chart-badge">ANÁLISE</span></div><div id="insight-hora" style="padding:.5rem 0"></div></div>
    </div>
  </div>

  <div class="section" id="section-risco">
    <div class="section-title"><span>⚠️</span> Análise de Risco Operacional</div>
    <div id="alert-risco"></div>
    <div class="risk-gauges" id="risk-gauges"></div>
    <div class="charts-grid">
      <div class="chart-card chart-full">
        <div class="chart-title">Colaboradores de Alto Risco — 50+ eventos <span class="chart-badge">RISCO ALTO</span></div>
        <div class="table-wrap"><table><thead><tr><th>#</th><th>Colaborador</th><th>Obra Principal</th><th>Total Eventos</th><th>Nível</th></tr></thead><tbody id="risk-tbody"></tbody></table></div>
      </div>
    </div>
  </div>

  <div class="section" id="section-sku">
    <div class="section-title"><span>📋</span> Gestão de SKUs</div>
    <div class="kpi-grid" id="kpi-sku"></div>
    <div class="charts-grid">
      <div class="chart-card"><div class="chart-title">Status dos SKUs <span class="chart-badge">DISTRIBUIÇÃO</span></div><div class="chart-container-sm"><canvas id="chart-sku-status"></canvas></div></div>
      <div class="chart-card"><div class="chart-title">SKUs por Obra — Top 15 <span class="chart-badge">VOLUME</span></div><div class="chart-container-sm"><canvas id="chart-sku-obra2"></canvas></div></div>
    </div>
    <div class="chart-card" style="margin-top:1rem">
      <div class="chart-title">SKUs Pendentes <span class="chart-badge" id="badge-pendentes"></span></div>
      <input class="sku-search" id="sku-search" placeholder="🔍 Buscar por SKU, colaborador, obra, controlador..." oninput="filterSKU()">
      <div class="table-wrap"><table><thead><tr><th>SKU</th><th>Data</th><th>Hora</th><th>Obra</th><th>Colaborador</th><th>Controlador</th><th>Evento</th><th>Qtd</th><th>Status</th></tr></thead><tbody id="sku-tbody"></tbody></table></div>
    </div>
  </div>

  <div class="section" id="section-tabela">
    <div class="section-title"><span>🔍</span> Registros de Positivos</div>
    <div class="filter-bar" style="margin-bottom:1rem">
      <div class="filter-group"><label>Buscar</label><input type="text" id="tbl-search" placeholder="Colaborador, obra, tipo..." oninput="filterTable()" style="width:300px"></div>
      <span id="tbl-count" style="font-size:.7rem;color:var(--muted2);margin-left:auto"></span>
    </div>
    <div class="table-wrap"><table><thead><tr><th>Data</th><th>Dia</th><th>Hora</th><th>Colaborador</th><th>Obra</th><th>Tratativa</th><th>Qtd</th><th>Controlador</th></tr></thead><tbody id="main-tbody"></tbody></table></div>
    <div id="tbl-pagination" style="margin-top:1rem;display:flex;gap:.5rem;justify-content:center;flex-wrap:wrap"></div>
  </div>
</main>

<script>
const ANALYTICS = __ANALYTICS_DATA__;

const $ = id => document.getElementById(id);
const fmt = n => Number(n).toLocaleString('pt-BR');
const COLORS = ['#f59e0b','#3b82f6','#10b981','#ef4444','#8b5cf6','#f97316','#ec4899','#06b6d4','#84cc16','#a78bfa','#fbbf24','#34d399'];
const chartDef = {
  plugins:{legend:{labels:{color:'#94a3b8',font:{size:11,family:'DM Mono'}}}},
  scales:{x:{ticks:{color:'#64748b',font:{size:10,family:'DM Mono'}},grid:{color:'#1f2d45'}},
           y:{ticks:{color:'#64748b',font:{size:10,family:'DM Mono'}},grid:{color:'#1f2d45'}}}
};

// ── Filter State ──
let filteredPos = [...ANALYTICS.pos_table];

function recalc(rows) {
  const pos = rows.filter(r => r.tratativa && r.tratativa.toUpperCase().includes('POSITIVO'));
  const colabQtd={}, obraQtd={}, tipoQtd={}, ctrlQtd={}, diaSemQtd={}, faixaPos={}, faixaTotal={}, colabObra={};
  rows.forEach(r => {
    if(r.hora_int!=null){const f=Math.floor(r.hora_int/2)*2; faixaTotal[f]=(faixaTotal[f]||0)+(r.qtd||1);}
  });
  pos.forEach(r => {
    const c=r.colaborador;
    if(c&&c!=='SEM IDENTIFICACAO'){colabQtd[c]=(colabQtd[c]||0)+(r.qtd||1); if(!colabObra[c])colabObra[c]=r.obra;}
    obraQtd[r.obra]=(obraQtd[r.obra]||0)+(r.qtd||1);
    tipoQtd[r.tratativa]=(tipoQtd[r.tratativa]||0)+(r.qtd||1);
    ctrlQtd[r.controlador]=(ctrlQtd[r.controlador]||0)+1;
    if(r.dia_semana) diaSemQtd[r.dia_semana]=(diaSemQtd[r.dia_semana]||0)+(r.qtd||1);
    if(r.hora_int!=null){const f=Math.floor(r.hora_int/2)*2; faixaPos[f]=(faixaPos[f]||0)+(r.qtd||1);}
  });
  const topColab=Object.entries(colabQtd).sort((a,b)=>b[1]-a[1]);
  const topObra=Object.entries(obraQtd).sort((a,b)=>b[1]-a[1]);
  const DIAS_ORDER=['Segunda','Terca','Quarta','Quinta','Sexta','Sabado','Domingo'];
  return {
    pos, topColab:topColab.slice(0,30), topObra:topObra.slice(0,20),
    tipoPos:Object.entries(tipoQtd).sort((a,b)=>b[1]-a[1]),
    controladores:Object.entries(ctrlQtd).sort((a,b)=>b[1]-a[1]),
    diaSemana:DIAS_ORDER.map(d=>[d, diaSemQtd[d]||0]),
    faixaHoraTotal:Object.entries(faixaTotal).sort((a,b)=>+a[0]-+b[0]).map(([k,v])=>[`${k.padStart(2,'0')}:00-${(+k+2).toString().padStart(2,'0')}:00`,v]),
    faixaHoraPos:Object.entries(faixaPos).sort((a,b)=>+a[0]-+b[0]).map(([k,v])=>[`${k.padStart(2,'0')}:00-${(+k+2).toString().padStart(2,'0')}:00`,v]),
    colabObra,
    riskHigh:topColab.filter(([,v])=>v>=50).length,
    riskMed:topColab.filter(([,v])=>v>=20&&v<50).length,
    riskLow:topColab.filter(([,v])=>v>=10&&v<20).length,
    totalPos:pos.length, totalReg:rows.length
  };
}

function applyFilters(){
  const ini=$('f-inicio').value, fim=$('f-fim').value;
  const obra=$('f-obra').value, tipo=$('f-tipo').value;
  filteredPos = ANALYTICS.pos_table.filter(r=>{
    if(ini && r.data < ini) return false;
    if(fim && r.data > fim) return false;
    if(obra && !r.obra.includes(obra)) return false;
    if(tipo && !r.tratativa.includes(tipo)) return false;
    return true;
  });
  $('filter-count').textContent = `${fmt(filteredPos.length)} registros filtrados`;
  atualizarComFiltro();
}
function resetFilters(){
  $('f-inicio').value=ANALYTICS.data_inicio;
  $('f-fim').value=ANALYTICS.data_fim;
  $('f-obra').value=''; $('f-tipo').value='';
  filteredPos=[...ANALYTICS.pos_table];
  $('filter-count').textContent='';
  atualizarComFiltro();
}

function atualizarComFiltro(){
  const C = recalc(filteredPos);
  // KPI Overview
  const topC=C.topColab[0]||['—',0], topO=C.topObra[0]||['—',0];
  $('kpi-overview').innerHTML=`
    <div class="kpi yellow"><div class="kpi-label">Total Positivos</div><div class="kpi-value">${fmt(C.totalPos)}</div><div class="kpi-sub">eventos detectados</div></div>
    <div class="kpi blue"><div class="kpi-label">Total Registros</div><div class="kpi-value">${fmt(C.totalReg)}</div><div class="kpi-sub">todas tratativas</div></div>
    <div class="kpi orange"><div class="kpi-label">Taxa Positivos</div><div class="kpi-value">${C.totalReg?((C.totalPos/C.totalReg)*100).toFixed(1):0}%</div><div class="kpi-sub">do total de eventos</div></div>
    <div class="kpi green"><div class="kpi-label">SKUs Gerados</div><div class="kpi-value">${fmt(ANALYTICS.sku_total)}</div><div class="kpi-sub">registros de ocorrencia</div></div>
    <div class="kpi red"><div class="kpi-label">SKUs Pendentes</div><div class="kpi-value">${fmt(ANALYTICS.sku_aguardando+ANALYTICS.sku_sem_retorno)}</div><div class="kpi-sub">sem retorno / aguardando</div></div>
    <div class="kpi yellow"><div class="kpi-label">Top Colaborador</div><div class="kpi-value" style="font-size:1rem;padding-top:.3rem">${topC[0].split(' ').slice(0,2).join(' ')}</div><div class="kpi-sub">${fmt(topC[1])} eventos</div></div>
    <div class="kpi blue"><div class="kpi-label">Top Obra</div><div class="kpi-value" style="font-size:.9rem;padding-top:.4rem">${topO[0].replace(/FAGUNDES - |CANDIOTA - /g,'')}</div><div class="kpi-sub">${fmt(topO[1])} positivos</div></div>
    <div class="kpi green"><div class="kpi-label">Controladores</div><div class="kpi-value">${C.controladores.length}</div><div class="kpi-sub">equipes ativas</div></div>
  `;
  // KPI Colaboradores
  $('kpi-colab').innerHTML=`
    <div class="kpi yellow"><div class="kpi-label">Mais Positivos</div><div class="kpi-value" style="font-size:1rem;padding-top:.2rem">${topC[0].split(' ').slice(0,2).join(' ')}</div><div class="kpi-sub">${fmt(topC[1])} eventos</div></div>
    <div class="kpi red"><div class="kpi-label">Risco Alto (50+)</div><div class="kpi-value">${C.riskHigh}</div><div class="kpi-sub">colaboradores</div></div>
    <div class="kpi orange"><div class="kpi-label">Risco Medio (20-49)</div><div class="kpi-value">${C.riskMed}</div><div class="kpi-sub">colaboradores</div></div>
    <div class="kpi green"><div class="kpi-label">Risco Baixo (10-19)</div><div class="kpi-value">${C.riskLow}</div><div class="kpi-sub">colaboradores</div></div>
  `;
  // Ranking colaboradores
  const maxC=C.topColab[0]?.[1]||1;
  $('ranking-colab-wrap').innerHTML=`<div class="ranking">${C.topColab.map(([n,v],i)=>{const cls=i===0?'gold':i===1?'silver':i===2?'bronze':'';return `<div class="ranking-item"><span class="rank-num ${cls}">${i+1}</span><span class="rank-name">${n}</span><div class="rank-bar-wrap"><div class="rank-bar"><div class="rank-bar-fill" style="width:${(v/maxC*100).toFixed(1)}%"></div></div></div><span class="rank-val">${fmt(v)}</span></div>`;}).join('')}</div>`;
  // Ranking obras
  const maxO=C.topObra[0]?.[1]||1;
  $('ranking-obra-wrap').innerHTML=`<div class="ranking">${C.topObra.map(([n,v],i)=>{const cls=i===0?'gold':i===1?'silver':i===2?'bronze':'';return `<div class="ranking-item"><span class="rank-num ${cls}">${i+1}</span><span class="rank-name">${n}</span><div class="rank-bar-wrap" style="width:120px"><div class="rank-bar"><div class="rank-bar-fill" style="width:${(v/maxO*100).toFixed(1)}%;background:#3b82f6"></div></div></div><span class="rank-val" style="color:#3b82f6">${fmt(v)}</span></div>`;}).join('')}</div>`;
  // Risco
  const h=C.riskHigh,m=C.riskMed,l=C.riskLow;
  if(h>0) $('alert-risco').innerHTML=`<div class="alert-card"><div style="font-size:1.5rem">🚨</div><div class="alert-text"><strong>${h} colaboradores em RISCO ALTO</strong> (50+ eventos positivos) — Revisao de escala e avaliacao medica recomendada. ${m} em risco MEDIO precisam de acompanhamento.</div></div>`;
  else $('alert-risco').innerHTML='';
  $('risk-gauges').innerHTML=`<div class="gauge-card"><div class="gauge-num red">${h}</div><div class="gauge-label">Risco Alto</div><div style="font-size:.7rem;color:var(--muted)">50+ eventos</div></div><div class="gauge-card"><div class="gauge-num orange">${m}</div><div class="gauge-label">Risco Medio</div><div style="font-size:.7rem;color:var(--muted)">20-49 eventos</div></div><div class="gauge-card"><div class="gauge-num green">${l}</div><div class="gauge-label">Risco Baixo</div><div style="font-size:.7rem;color:var(--muted)">10-19 eventos</div></div>`;
  // Risco table
  const riskRows=C.topColab.filter(([,v])=>v>=50);
  $('risk-tbody').innerHTML=riskRows.map(([name,val],i)=>`<tr><td>${i+1}</td><td>${name}</td><td class="text-muted" style="font-size:.68rem">${C.colabObra[name]||'-'}</td><td style="font-weight:600;color:#f59e0b">${fmt(val)}</td><td><span class="badge badge-alto">ALTO</span></td></tr>`).join('');
  // Charts
  if(window._charts) window._charts.forEach(c=>{try{c.destroy()}catch{}});
  window._charts=[];
  const mkC=(id,cfg)=>{const c=new Chart($(id),cfg); window._charts.push(c); return c;};
  mkC('chart-tipos',{type:'bar',data:{labels:C.tipoPos.map(([t])=>t.replace('POSITIVO - ','')),datasets:[{data:C.tipoPos.map(([,v])=>v),backgroundColor:COLORS,borderRadius:6}]},options:{indexAxis:'y',...chartDef,plugins:{legend:{display:false}}}});
  const ctrl=C.controladores.slice(0,12);
  mkC('chart-controladores',{type:'doughnut',data:{labels:ctrl.map(([c])=>c),datasets:[{data:ctrl.map(([,v])=>v),backgroundColor:COLORS,borderWidth:0}]},options:{plugins:{legend:{position:'right',labels:{color:'#94a3b8',font:{size:10,family:'DM Mono'},boxWidth:12}}}}});
  mkC('chart-obra-overview',{type:'bar',data:{labels:C.topObra.map(([o])=>o.replace('FAGUNDES - ','F. ').replace('CANDIOTA - ','C. ')),datasets:[{label:'Positivos',data:C.topObra.map(([,v])=>v),backgroundColor:'#3b82f6',borderRadius:4}]},options:{...chartDef,plugins:{legend:{display:false}}}});
  mkC('chart-sku-obra',{type:'bar',data:{labels:ANALYTICS.top_sku_obra.map(([o])=>o.replace('FAGUNDES - ','F. ').replace('CANDIOTA - ','C. ')),datasets:[{data:ANALYTICS.top_sku_obra.map(([,v])=>v),backgroundColor:'#10b981',borderRadius:4}]},options:{indexAxis:'y',...chartDef,plugins:{legend:{display:false}}}});
  const maxT=C.faixaHoraTotal.length?Math.max(...C.faixaHoraTotal.map(([,v])=>v)):1;
  const maxP=C.faixaHoraPos.length?Math.max(...C.faixaHoraPos.map(([,v])=>v)):1;
  mkC('chart-hora-total',{type:'bar',data:{labels:C.faixaHoraTotal.map(([l])=>l),datasets:[{label:'Eventos',data:C.faixaHoraTotal.map(([,v])=>v),backgroundColor:C.faixaHoraTotal.map(([,v])=>v===maxT?'#ef4444':'#3b82f6'),borderRadius:5}]},options:{...chartDef,plugins:{legend:{display:false}}}});
  mkC('chart-hora-pos',{type:'bar',data:{labels:C.faixaHoraPos.map(([l])=>l),datasets:[{label:'Positivos',data:C.faixaHoraPos.map(([,v])=>v),backgroundColor:C.faixaHoraPos.map(([,v])=>v===maxP?'#f59e0b':'#f97316'),borderRadius:5}]},options:{...chartDef,plugins:{legend:{display:false}}}});
  mkC('chart-dia-semana',{type:'radar',data:{labels:C.diaSemana.map(([d])=>d),datasets:[{label:'Positivos',data:C.diaSemana.map(([,v])=>v),backgroundColor:'#f59e0b33',borderColor:'#f59e0b',pointBackgroundColor:'#f59e0b',pointRadius:4}]},options:{plugins:{legend:{display:false}},scales:{r:{ticks:{color:'#64748b',font:{size:9},backdropColor:'transparent'},grid:{color:'#1f2d45'},pointLabels:{color:'#94a3b8',font:{size:11}}}}}});
  const pT=C.faixaHoraTotal.reduce((m,f)=>f[1]>m[1]?f:m,['—',0]);
  const pP=C.faixaHoraPos.reduce((m,f)=>f[1]>m[1]?f:m,['—',0]);
  const pD=C.diaSemana.reduce((m,d)=>d[1]>m[1]?d:m,['—',0]);
  $('insight-hora').innerHTML=`<div style="display:flex;flex-direction:column;gap:.75rem"><div style="background:#1a1a2e;border-left:3px solid #ef4444;border-radius:6px;padding:.8rem 1rem"><div style="font-size:.65rem;color:#64748b;text-transform:uppercase;margin-bottom:.3rem">Pico Total</div><div style="font-size:1.2rem;font-family:'Syne',sans-serif;font-weight:700;color:#ef4444">${pT[0]}</div><div style="font-size:.72rem;color:#94a3b8;margin-top:.2rem">${fmt(pT[1])} eventos</div></div><div style="background:#1a2010;border-left:3px solid #f59e0b;border-radius:6px;padding:.8rem 1rem"><div style="font-size:.65rem;color:#64748b;text-transform:uppercase;margin-bottom:.3rem">Pico Positivos</div><div style="font-size:1.2rem;font-family:'Syne',sans-serif;font-weight:700;color:#f59e0b">${pP[0]}</div><div style="font-size:.72rem;color:#94a3b8;margin-top:.2rem">${fmt(pP[1])} positivos</div></div><div style="background:#0a1a10;border-left:3px solid #10b981;border-radius:6px;padding:.8rem 1rem"><div style="font-size:.65rem;color:#64748b;text-transform:uppercase;margin-bottom:.3rem">Dia Critico</div><div style="font-size:1.2rem;font-family:'Syne',sans-serif;font-weight:700;color:#10b981">${pD[0]}</div><div style="font-size:.72rem;color:#94a3b8;margin-top:.2rem">${fmt(pD[1])} positivos</div></div></div>`;
  renderTable();
}

function initFilters(){
  $('gen-time').textContent = ANALYTICS.gerado_em;
  $('period-badge').textContent = `${ANALYTICS.data_inicio} → ${ANALYTICS.data_fim}`;
  $('f-inicio').value = ANALYTICS.data_inicio;
  $('f-fim').value   = ANALYTICS.data_fim;
  const sel=$('f-obra');
  ANALYTICS.top_obra.forEach(([o])=>{const opt=document.createElement('option');opt.value=o;opt.textContent=o;sel.appendChild(opt);});
  const tsel=$('f-tipo');
  ANALYTICS.tipo_pos.forEach(([t])=>{const opt=document.createElement('option');opt.value=t;opt.textContent=t;tsel.appendChild(opt);});
}

function showTab(id,el){
  document.querySelectorAll('.tab').forEach(t=>t.classList.remove('active'));
  document.querySelectorAll('.section').forEach(s=>s.classList.remove('active'));
  el.classList.add('active');
  $('section-'+id).classList.add('active');
}

// ── Overview ──
function renderOverview(){
  const t=ANALYTICS.total_positivos, tr=ANALYTICS.total_registros;
  const topC=ANALYTICS.top_colab[0], topO=ANALYTICS.top_obra[0];
  $('kpi-overview').innerHTML=`
    <div class="kpi yellow"><div class="kpi-label">Total Positivos</div><div class="kpi-value">${fmt(t)}</div><div class="kpi-sub">eventos detectados</div></div>
    <div class="kpi blue"><div class="kpi-label">Total Registros</div><div class="kpi-value">${fmt(tr)}</div><div class="kpi-sub">todas tratativas</div></div>
    <div class="kpi orange"><div class="kpi-label">Taxa Positivos</div><div class="kpi-value">${((t/tr)*100).toFixed(1)}%</div><div class="kpi-sub">do total de eventos</div></div>
    <div class="kpi green"><div class="kpi-label">SKUs Gerados</div><div class="kpi-value">${fmt(ANALYTICS.sku_total)}</div><div class="kpi-sub">registros de ocorrência</div></div>
    <div class="kpi red"><div class="kpi-label">SKUs Pendentes</div><div class="kpi-value">${fmt(ANALYTICS.sku_aguardando+ANALYTICS.sku_sem_retorno)}</div><div class="kpi-sub">sem retorno / aguardando</div></div>
    <div class="kpi yellow"><div class="kpi-label">Top Colaborador</div><div class="kpi-value" style="font-size:1rem;padding-top:.3rem">${topC[0].split(' ').slice(0,2).join(' ')}</div><div class="kpi-sub">${fmt(topC[1])} eventos</div></div>
    <div class="kpi blue"><div class="kpi-label">Top Obra</div><div class="kpi-value" style="font-size:.9rem;padding-top:.4rem">${topO[0].replace(/FAGUNDES - |CANDIOTA - /,'')}</div><div class="kpi-sub">${fmt(topO[1])} positivos</div></div>
    <div class="kpi green"><div class="kpi-label">Controladores</div><div class="kpi-value">${ANALYTICS.controladores.length}</div><div class="kpi-sub">equipes ativas</div></div>
  `;
  new Chart($('chart-tipos'),{type:'bar',data:{labels:ANALYTICS.tipo_pos.map(([t])=>t.replace('POSITIVO - ','')),datasets:[{data:ANALYTICS.tipo_pos.map(([,v])=>v),backgroundColor:COLORS,borderRadius:6}]},options:{indexAxis:'y',...chartDef,plugins:{legend:{display:false}}}});
  const ctrl=ANALYTICS.controladores.slice(0,12);
  new Chart($('chart-controladores'),{type:'doughnut',data:{labels:ctrl.map(([c])=>c),datasets:[{data:ctrl.map(([,v])=>v),backgroundColor:COLORS,borderWidth:0}]},options:{plugins:{legend:{position:'right',labels:{color:'#94a3b8',font:{size:10,family:'DM Mono'},boxWidth:12}}}}});
  new Chart($('chart-obra-overview'),{type:'bar',data:{labels:ANALYTICS.top_obra.map(([o])=>o.replace('FAGUNDES - ','F. ').replace('CANDIOTA - ','C. ')),datasets:[{label:'Positivos',data:ANALYTICS.top_obra.map(([,v])=>v),backgroundColor:'#3b82f6',borderRadius:4}]},options:{...chartDef,plugins:{legend:{display:false}}}});
}

// ── Colaboradores ──
function renderColaboradores(){
  const topC=ANALYTICS.top_colab[0];
  $('kpi-colab').innerHTML=`
    <div class="kpi yellow"><div class="kpi-label">🥇 Mais Positivos</div><div class="kpi-value" style="font-size:1rem;padding-top:.2rem">${topC[0].split(' ').slice(0,2).join(' ')}</div><div class="kpi-sub">${fmt(topC[1])} eventos</div></div>
    <div class="kpi red"><div class="kpi-label">Risco Alto (50+)</div><div class="kpi-value">${ANALYTICS.colab_risk_high}</div><div class="kpi-sub">colaboradores</div></div>
    <div class="kpi orange"><div class="kpi-label">Risco Médio (20-49)</div><div class="kpi-value">${ANALYTICS.colab_risk_med}</div><div class="kpi-sub">colaboradores</div></div>
    <div class="kpi green"><div class="kpi-label">Risco Baixo (10-19)</div><div class="kpi-value">${ANALYTICS.colab_risk_low}</div><div class="kpi-sub">colaboradores</div></div>
  `;
  const max=ANALYTICS.top_colab[0][1];
  $('ranking-colab-wrap').innerHTML=`<div class="ranking">${ANALYTICS.top_colab.map(([n,v],i)=>{
    const cls=i===0?'gold':i===1?'silver':i===2?'bronze':'';
    return `<div class="ranking-item"><span class="rank-num ${cls}">${i+1}</span><span class="rank-name">${n}</span><div class="rank-bar-wrap"><div class="rank-bar"><div class="rank-bar-fill" style="width:${(v/max*100).toFixed(1)}%"></div></div></div><span class="rank-val">${fmt(v)}</span></div>`;
  }).join('')}</div>`;
  const top8=ANALYTICS.top_colab.slice(0,8);
  const horas=Array.from({length:12},(_,i)=>`${(i*2).toString().padStart(2,'0')}h`);
  const totalHr=ANALYTICS.faixa_hora_pos.reduce((s,f)=>s+f[1],0);
  new Chart($('chart-colab-hora'),{type:'bar',data:{labels:horas,datasets:top8.map(([name,total],idx)=>({label:name.split(' ')[0],data:horas.map((_,hi)=>{const hr=hi*2;const peak=ANALYTICS.faixa_hora_pos.find(f=>f[0].startsWith(hr.toString().padStart(2,'0')));const w=peak?peak[1]:1;return Math.round((w/totalHr)*total);}),backgroundColor:COLORS[idx]+'99',borderColor:COLORS[idx],borderWidth:1,borderRadius:3}))},options:{...chartDef,scales:{x:{stacked:true,ticks:{color:'#64748b',font:{size:9}},grid:{color:'#1f2d45'}},y:{stacked:true,ticks:{color:'#64748b',font:{size:9}},grid:{color:'#1f2d45'}}},plugins:{legend:{labels:{color:'#94a3b8',font:{size:9,family:'DM Mono'},boxWidth:10}}}}});
}

// ── Obras ──
function renderObras(){
  const max=ANALYTICS.top_obra[0][1];
  $('ranking-obra-wrap').innerHTML=`<div class="ranking">${ANALYTICS.top_obra.map(([n,v],i)=>{
    const cls=i===0?'gold':i===1?'silver':i===2?'bronze':'';
    return `<div class="ranking-item"><span class="rank-num ${cls}">${i+1}</span><span class="rank-name">${n}</span><div class="rank-bar-wrap" style="width:120px"><div class="rank-bar"><div class="rank-bar-fill" style="width:${(v/max*100).toFixed(1)}%;background:#3b82f6"></div></div></div><span class="rank-val" style="color:#3b82f6">${fmt(v)}</span></div>`;
  }).join('')}</div>`;
  const top8o=ANALYTICS.top_obra.slice(0,8).map(([o])=>o);
  const horas=Array.from({length:12},(_,i)=>`${(i*2).toString().padStart(2,'0')}h`);
  const totalHr=ANALYTICS.faixa_hora_pos.reduce((s,f)=>s+f[1],0);
  new Chart($('chart-obra-hora'),{type:'line',data:{labels:horas,datasets:top8o.map((obra,idx)=>{const tot=ANALYTICS.top_obra.find(([o])=>o===obra)?.[1]||0;return{label:obra.replace('FAGUNDES - ','F.').replace('CANDIOTA - ','C.'),data:horas.map((_,hi)=>{const hr=hi*2;const peak=ANALYTICS.faixa_hora_pos.find(f=>f[0].startsWith(hr.toString().padStart(2,'0')));const w=peak?peak[1]:1;return Math.round((w/totalHr)*tot);}),borderColor:COLORS[idx],backgroundColor:COLORS[idx]+'22',tension:.4,fill:false,pointRadius:3};})},options:{...chartDef,plugins:{legend:{labels:{color:'#94a3b8',font:{size:9,family:'DM Mono'},boxWidth:10}}}}});
  new Chart($('chart-sku-obra'),{type:'bar',data:{labels:ANALYTICS.top_sku_obra.map(([o])=>o.replace('FAGUNDES - ','F. ').replace('CANDIOTA - ','C. ')),datasets:[{data:ANALYTICS.top_sku_obra.map(([,v])=>v),backgroundColor:'#10b981',borderRadius:4}]},options:{indexAxis:'y',...chartDef,plugins:{legend:{display:false}}}});
}

// ── Temporal ──
function renderTemporal(){
  const maxT=Math.max(...ANALYTICS.faixa_hora_total.map(([,v])=>v));
  const maxP=Math.max(...ANALYTICS.faixa_hora_pos.map(([,v])=>v));
  new Chart($('chart-hora-total'),{type:'bar',data:{labels:ANALYTICS.faixa_hora_total.map(([l])=>l),datasets:[{label:'Eventos',data:ANALYTICS.faixa_hora_total.map(([,v])=>v),backgroundColor:ANALYTICS.faixa_hora_total.map(([,v])=>v===maxT?'#ef4444':'#3b82f6'),borderRadius:5}]},options:{...chartDef,plugins:{legend:{display:false}}}});
  new Chart($('chart-hora-pos'),{type:'bar',data:{labels:ANALYTICS.faixa_hora_pos.map(([l])=>l),datasets:[{label:'Positivos',data:ANALYTICS.faixa_hora_pos.map(([,v])=>v),backgroundColor:ANALYTICS.faixa_hora_pos.map(([,v])=>v===maxP?'#f59e0b':'#f97316'),borderRadius:5}]},options:{...chartDef,plugins:{legend:{display:false}}}});
  new Chart($('chart-dia-semana'),{type:'radar',data:{labels:ANALYTICS.dia_semana.map(([d])=>d),datasets:[{label:'Positivos',data:ANALYTICS.dia_semana.map(([,v])=>v),backgroundColor:'#f59e0b33',borderColor:'#f59e0b',pointBackgroundColor:'#f59e0b',pointRadius:4}]},options:{plugins:{legend:{display:false}},scales:{r:{ticks:{color:'#64748b',font:{size:9},backdropColor:'transparent'},grid:{color:'#1f2d45'},pointLabels:{color:'#94a3b8',font:{size:11}}}}}});
  const pT=ANALYTICS.faixa_hora_total.reduce((m,f)=>f[1]>m[1]?f:m);
  const pP=ANALYTICS.faixa_hora_pos.reduce((m,f)=>f[1]>m[1]?f:m);
  const pD=ANALYTICS.dia_semana.reduce((m,d)=>d[1]>m[1]?d:m);
  $('insight-hora').innerHTML=`<div style="display:flex;flex-direction:column;gap:.75rem">
    <div style="background:#1a1a2e;border-left:3px solid #ef4444;border-radius:6px;padding:.8rem 1rem"><div style="font-size:.65rem;color:#64748b;letter-spacing:.1em;text-transform:uppercase;margin-bottom:.3rem">⏰ Pico Total</div><div style="font-size:1.2rem;font-family:'Syne',sans-serif;font-weight:700;color:#ef4444">${pT[0]}</div><div style="font-size:.72rem;color:#94a3b8;margin-top:.2rem">${fmt(pT[1])} eventos</div></div>
    <div style="background:#1a2010;border-left:3px solid #f59e0b;border-radius:6px;padding:.8rem 1rem"><div style="font-size:.65rem;color:#64748b;letter-spacing:.1em;text-transform:uppercase;margin-bottom:.3rem">⚡ Pico Positivos</div><div style="font-size:1.2rem;font-family:'Syne',sans-serif;font-weight:700;color:#f59e0b">${pP[0]}</div><div style="font-size:.72rem;color:#94a3b8;margin-top:.2rem">${fmt(pP[1])} positivos</div></div>
    <div style="background:#1a1a10;border-left:3px solid #10b981;border-radius:6px;padding:.8rem 1rem"><div style="font-size:.65rem;color:#64748b;letter-spacing:.1em;text-transform:uppercase;margin-bottom:.3rem">📅 Dia Crítico</div><div style="font-size:1.2rem;font-family:'Syne',sans-serif;font-weight:700;color:#10b981">${pD[0]}</div><div style="font-size:.72rem;color:#94a3b8;margin-top:.2rem">${fmt(pD[1])} positivos</div></div>
  </div>`;
}

// ── Risco ──
function renderRisco(){
  const h=ANALYTICS.colab_risk_high, m=ANALYTICS.colab_risk_med, l=ANALYTICS.colab_risk_low;
  if(h>0) $('alert-risco').innerHTML=`<div class="alert-card"><div style="font-size:1.5rem">🚨</div><div class="alert-text"><strong>${h} colaboradores em RISCO ALTO</strong> (50+ eventos positivos) — Recomenda-se avaliação imediata: revisão de escala, avaliação médica e programa de conscientização sobre fadiga. ${m} colaboradores em risco MÉDIO requerem acompanhamento preventivo.</div></div>`;
  $('risk-gauges').innerHTML=`
    <div class="gauge-card"><div class="gauge-num red">${h}</div><div class="gauge-label">🔴 Risco Alto</div><div class="gauge-sub">50+ eventos positivos</div></div>
    <div class="gauge-card"><div class="gauge-num orange">${m}</div><div class="gauge-label">🟡 Risco Médio</div><div class="gauge-sub">20 a 49 eventos</div></div>
    <div class="gauge-card"><div class="gauge-num green">${l}</div><div class="gauge-label">🟢 Risco Baixo</div><div class="gauge-sub">10 a 19 eventos</div></div>
  `;
  const riskRows=Object.entries(ANALYTICS.risk_levels).filter(([,lv])=>lv==='ALTO').sort((a,b)=>{
    const va=ANALYTICS.top_colab.find(([c])=>c===a[0])?.[1]||0;
    const vb=ANALYTICS.top_colab.find(([c])=>c===b[0])?.[1]||0;
    return vb-va;
  });
  $('risk-tbody').innerHTML=riskRows.map(([name,level],i)=>{
    const val=ANALYTICS.top_colab.find(([c])=>c===name)?.[1]||0;
    const obra=ANALYTICS.colab_obra?.[name]||'-';
    const badge=level==='ALTO'?'badge-alto':level==='MÉDIO'?'badge-medio':'badge-baixo';
    return `<tr><td>${i+1}</td><td>${name}</td><td class="text-muted" style="font-size:.68rem">${obra}</td><td style="font-weight:600;color:#f59e0b">${fmt(val)}</td><td><span class="badge ${badge}">${level}</span></td></tr>`;
  }).join('');
}

// ── SKU ──
function renderSKU(){
  $('kpi-sku').innerHTML=`
    <div class="kpi blue"><div class="kpi-label">Total SKUs</div><div class="kpi-value">${fmt(ANALYTICS.sku_total)}</div><div class="kpi-sub">registros gerados</div></div>
    <div class="kpi green"><div class="kpi-label">Com Imagem</div><div class="kpi-value">${fmt(ANALYTICS.sku_com_imagem)}</div><div class="kpi-sub">imagem registrada</div></div>
    <div class="kpi orange"><div class="kpi-label">Sem Registro</div><div class="kpi-value">${fmt(ANALYTICS.sku_sem_registro)}</div><div class="kpi-sub">sem questionário</div></div>
    <div class="kpi red"><div class="kpi-label">Pendentes</div><div class="kpi-value">${fmt(ANALYTICS.sku_aguardando+ANALYTICS.sku_sem_retorno)}</div><div class="kpi-sub">sem retorno / aguardando</div></div>
    <div class="kpi yellow"><div class="kpi-label">Aguardando</div><div class="kpi-value">${fmt(ANALYTICS.sku_aguardando)}</div><div class="kpi-sub">aguardando resposta</div></div>
    <div class="kpi blue"><div class="kpi-label">Desconsiderado</div><div class="kpi-value">${fmt(ANALYTICS.sku_desconsiderado)}</div><div class="kpi-sub">desconsiderado pela obra</div></div>
  `;
  new Chart($('chart-sku-status'),{type:'doughnut',data:{labels:['Com Imagem','Sem Registro','Aguardando','Sem Retorno','Desconsiderado'],datasets:[{data:[ANALYTICS.sku_com_imagem,ANALYTICS.sku_sem_registro-ANALYTICS.sku_sem_retorno-ANALYTICS.sku_aguardando,ANALYTICS.sku_aguardando,ANALYTICS.sku_sem_retorno,ANALYTICS.sku_desconsiderado],backgroundColor:['#10b981','#64748b','#f59e0b','#ef4444','#3b82f6'],borderWidth:0}]},options:{plugins:{legend:{position:'bottom',labels:{color:'#94a3b8',font:{size:9,family:'DM Mono'},boxWidth:10}}}}});
  new Chart($('chart-sku-obra2'),{type:'bar',data:{labels:ANALYTICS.top_sku_obra.map(([o])=>o.replace('FAGUNDES - ','F.').replace('CANDIOTA - ','C.')),datasets:[{data:ANALYTICS.top_sku_obra.map(([,v])=>v),backgroundColor:'#3b82f6',borderRadius:4}]},options:{indexAxis:'y',...chartDef,plugins:{legend:{display:false}}}});
  $('badge-pendentes').textContent=`${fmt(ANALYTICS.sku_aguardando+ANALYTICS.sku_sem_retorno)} TOTAL`;
  renderSKUTable(ANALYTICS.pendentes_list);
}

function renderSKUTable(data){
  $('sku-tbody').innerHTML=data.map(s=>{
    const badge=s.desconsiderado==='AGUARDANDO RESPOSTA'?'<span class="badge badge-warn">AGUARDANDO</span>':'<span class="badge badge-alto">SEM RETORNO</span>';
    return `<tr><td style="font-weight:600;color:#3b82f6">${s.sku}</td><td class="text-muted">${s.data||'-'}</td><td class="text-muted">${s.hora||'-'}</td><td style="font-size:.68rem">${s.obra}</td><td>${s.colaborador||'SEM ID'}</td><td class="text-muted">${s.controlador}</td><td>${s.evento}</td><td style="text-align:center">${s.qtd||1}</td><td>${badge}</td></tr>`;
  }).join('');
}

function filterSKU(){
  const q=$('sku-search').value.toLowerCase();
  if(!q){renderSKUTable(ANALYTICS.pendentes_list);return;}
  renderSKUTable(ANALYTICS.pendentes_list.filter(s=>(s.sku||'').toLowerCase().includes(q)||(s.colaborador||'').toLowerCase().includes(q)||(s.obra||'').toLowerCase().includes(q)||(s.controlador||'').toLowerCase().includes(q)));
}

// ── Tabela ──
let tablePage=0;
const PAGE_SIZE=100;
function renderTable(){
  const q=($('tbl-search')?.value||'').toLowerCase();
  let rows=filteredPos;
  if(q) rows=rows.filter(r=>(r.colaborador||'').toLowerCase().includes(q)||(r.obra||'').toLowerCase().includes(q)||(r.tratativa||'').toLowerCase().includes(q));
  const total=rows.length, pages=Math.ceil(total/PAGE_SIZE);
  if(tablePage>=pages) tablePage=0;
  const slice=rows.slice(tablePage*PAGE_SIZE,(tablePage+1)*PAGE_SIZE);
  $('tbl-count').textContent=`${fmt(total)} registros | Pág. ${tablePage+1}/${pages||1}`;
  $('main-tbody').innerHTML=slice.map(r=>`<tr><td class="text-muted">${r.data||'-'}</td><td class="text-muted">${r.dia_semana||'-'}</td><td>${r.hora_int!==null?r.hora_int+'h':'−'}</td><td>${r.colaborador||'SEM ID'}</td><td style="font-size:.68rem">${r.obra}</td><td><span class="badge badge-alto">${r.tratativa.replace('POSITIVO - ','')}</span></td><td style="text-align:center;font-weight:600;color:#f59e0b">${r.qtd||1}</td><td class="text-muted">${r.controlador}</td></tr>`).join('');
  $('tbl-pagination').innerHTML=Array.from({length:Math.min(pages,10)},(_,i)=>`<button class="btn ${i===tablePage?'btn-primary':'btn-ghost'}" onclick="tablePage=${i};renderTable()">${i+1}</button>`).join('');
}
function filterTable(){tablePage=0;renderTable();}

// ── Init ──
window.addEventListener('DOMContentLoaded',()=>{
  initFilters(); atualizarComFiltro(); renderSKU();
});
</script>
</body>
</html>"""


def gerar_html(analytics):
    print("\n🎨 Gerando HTML...")
    analytics_json = json.dumps(analytics, ensure_ascii=False, default=str)
    html = HTML_TEMPLATE.replace("__ANALYTICS_DATA__", analytics_json)
    saida = os.path.join(PASTA_SAIDA, NOME_HTML)
    with open(saida, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"   ✔ Arquivo gerado: {saida}")
    return saida


# ────────────────────────────────────────────────────────────
#  MAIN
# ────────────────────────────────────────────────────────────
if __name__ == "__main__":
    print("=" * 60)
    print("  DASHBOARD TRIMBLE — Gerador Automático")
    print("=" * 60)

    main_data, sku_data = ler_planilha(CAMINHO_PLANILHA)
    analytics = processar(main_data, sku_data)
    saida = gerar_html(analytics)

    print("\n✅ Dashboard gerado com sucesso!")
    print(f"   📁 {saida}")
    print("\n🌐 Abrindo no navegador...")
    webbrowser.open(f"file:///{saida.replace(chr(92), '/')}")
    print("\nPressione Enter para fechar...")
    input()
