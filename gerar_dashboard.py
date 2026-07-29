import openpyxl
import pandas as pd
import unicodedata, re, json, sys

XLSX_PATH = sys.argv[1] if len(sys.argv) > 1 else "Relatorio_de_obito_2025.xlsx"
OUT_PATH = sys.argv[2] if len(sys.argv) > 2 else "dashboard_obitos_2025.html"

wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)

meses_ordem = ["Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"]
meses_nomes = {"Jan":"Janeiro","Fev":"Fevereiro","Mar":"Março","Abr":"Abril","Mai":"Maio","Jun":"Junho",
               "Jul":"Julho","Ago":"Agosto","Set":"Setembro","Out":"Outubro","Nov":"Novembro","Dez":"Dezembro"}

cols = ["Data Óbito","Nome","Nº Declaração de Óbito","Data de Nascimento","Diagnóstico",
        "Nome do Médico","Idade","Contra-indicação","Abordado","Doador","Motivo Recusa","Notificação ME"]

frames = []
for m in meses_ordem:
    if m not in wb.sheetnames:
        continue
    ws = wb[m]
    data = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        row11 = row[:12]
        if row11[1] is None and row11[2] is None:
            continue
        data.append(row11)
    df = pd.DataFrame(data, columns=cols)
    df["Mes"] = meses_nomes[m]
    frames.append(df)

full = pd.concat(frames, ignore_index=True)

full["Idade_num"] = pd.to_numeric(full["Idade"], errors="coerce")

def norm_key(x):
    if not isinstance(x, str) or x.strip() == "":
        return None
    s = re.sub(r"\s+", " ", x.strip())
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii").upper()

full["Medico_key"] = full["Nome do Médico"].apply(norm_key)
disp = (full.dropna(subset=["Medico_key"])
        .groupby(["Medico_key", "Nome do Médico"]).size().reset_index(name="n")
        .sort_values("n", ascending=False).drop_duplicates("Medico_key"))
disp_map = dict(zip(disp["Medico_key"], disp["Nome do Médico"].str.strip()))
full["Medico_disp"] = full["Medico_key"].map(disp_map)



meses_ordem = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho',
               'Agosto','Setembro','Outubro','Novembro','Dezembro']
full['Mes'] = pd.Categorical(full['Mes'], categories=meses_ordem, ordered=True)

COLOR_PRIMARY = '#2563eb'
COLOR_SECOND = '#7c3aed'
COLOR_ACCENT = '#0ea5e9'
COLOR_RED = '#ef4444'
COLOR_GREEN = '#22c55e'
COLOR_AMBER = '#f59e0b'

# ---------- KPIs ----------
total_ndo = int(full['Nº Declaração de Óbito'].notna().sum())
media_idade = float(full['Idade_num'].mean())
n_idade_validos = int(full['Idade_num'].notna().sum())
abordado_counts = full['Abordado'].value_counts(dropna=True)
sim = int(abordado_counts.get('SIM', 0))
nao = int(abordado_counts.get('NÃO', 0))
n_medicos = int(full['Medico_key'].nunique())

contra_counts = full['Contra-indicação'].value_counts(dropna=True)
contra_total = int(contra_counts.sum())

pct_sim = sim/(sim+nao)*100 if (sim+nao) else 0
pct_nao = nao/(sim+nao)*100 if (sim+nao) else 0

# ---------- 1. NDO por mes ----------
por_mes = full.groupby('Mes', observed=True)['Nº Declaração de Óbito'].apply(lambda s: s.notna().sum())
por_mes = por_mes.reindex(meses_ordem).fillna(0).astype(int)

# ---------- 2. Media de idade por mes ----------
idade_mes = full.groupby('Mes', observed=True)['Idade_num'].mean().reindex(meses_ordem)
idade_mes_vals = [None if pd.isna(v) else round(float(v), 1) for v in idade_mes.values]

# ---------- 5. NDO por medico (top 15) ----------
por_medico = full.dropna(subset=['Medico_disp']).groupby('Medico_disp')['Nº Declaração de Óbito'].apply(lambda s: s.notna().sum())
por_medico = por_medico.sort_values(ascending=False)
top_n = 15
top_medicos = por_medico.head(top_n)

tabela_medicos = por_medico.reset_index()
tabela_medicos.columns = ['Médico', 'Qtde']
rows_html = ''.join(
    f'<tr><td>{row["Médico"]}</td><td>{int(row["Qtde"])}</td></tr>'
    for _, row in tabela_medicos.iterrows()
)

contra_rows = ''.join(
    f'<div class="legend-row"><span class="dot" style="background:{c}"></span>{k} '
    f'<b>{int(v)}</b> <span class="muted">({v/contra_total*100:.1f}%)</span></div>'
    for k, v, c in zip(contra_counts.index, contra_counts.values, [COLOR_PRIMARY, COLOR_AMBER, COLOR_RED])
)

data_js = dict(
    meses=meses_ordem,
    por_mes=por_mes.values.tolist(),
    idade_mes=idade_mes_vals,
    media_idade=round(media_idade, 1),
    contra_labels=contra_counts.index.tolist(),
    contra_values=[int(v) for v in contra_counts.values],
    top_medicos_labels=top_medicos.index.tolist()[::-1],
    top_medicos_values=[int(v) for v in top_medicos.values][::-1],
    sim=sim, nao=nao,
)

html = f"""<!DOCTYPE html>
<html lang="pt-br">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard - Declarações de Óbito 2025</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.4/dist/chart.umd.min.js"></script>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">
<style>
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    font-family: 'Inter', 'Segoe UI', Arial, sans-serif;
    background: #f3f4f6;
    color: #1f2937;
  }}
  header {{
    background: linear-gradient(120deg, #1e3a8a, #6d28d9);
    color: white;
    padding: 28px 40px;
  }}
  header h1 {{ margin: 0; font-size: 24px; font-weight: 800; }}
  header p {{ margin: 6px 0 0; opacity: 0.85; font-size: 14px; }}
  .container {{ max-width: 1280px; margin: 0 auto; padding: 24px 20px 60px; }}
  .kpis {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
    gap: 16px;
    margin: -34px auto 24px;
    max-width: 1280px;
  }}
  .kpi-card {{
    background: white;
    border-radius: 14px;
    padding: 18px 20px;
    box-shadow: 0 4px 14px rgba(0,0,0,0.08);
    border: 1px solid #eef0f3;
  }}
  .kpi-card .label {{ font-size: 12.5px; color: #6b7280; font-weight: 600; text-transform: uppercase; letter-spacing: .03em;}}
  .kpi-card .value {{ font-size: 28px; font-weight: 800; margin-top: 6px; }}
  .kpi-card .sub {{ font-size: 12px; color: #9ca3af; margin-top: 2px; }}
  .grid {{
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 18px;
    margin-top: 8px;
  }}
  .grid .full {{ grid-column: 1 / -1; }}
  .card {{
    background: white;
    border-radius: 14px;
    padding: 16px 18px 12px;
    box-shadow: 0 2px 10px rgba(0,0,0,0.06);
    border: 1px solid #eef0f3;
  }}
  .card h3 {{ margin: 0 0 12px; font-size: 15.5px; color: #1f2937; }}
  .chart-wrap {{ position: relative; }}
  .legend-row {{ font-size: 13.5px; margin: 6px 0; color: #374151; }}
  .legend-row .dot {{ display:inline-block; width:10px; height:10px; border-radius:50%; margin-right:8px; }}
  .legend-row b {{ margin-left: 4px; }}
  .legend-row .muted {{ color:#9ca3af; }}
  .side-card {{ display:flex; flex-direction:column; justify-content:center; }}
  table.medicos {{ width:100%; border-collapse: collapse; font-size: 13px; }}
  table.medicos th {{ text-align:left; padding:8px 10px; background:#f9fafb; border-bottom:2px solid #e5e7eb; position:sticky; top:0; }}
  table.medicos td {{ padding:6px 10px; border-bottom:1px solid #f1f2f4; }}
  table.medicos tr:hover td {{ background:#f8fafc; }}
  .scroll-table {{ max-height: 420px; overflow-y: auto; border-radius: 8px; }}
  footer {{ text-align:center; color:#9ca3af; font-size:12px; padding: 20px; }}
  .note {{ font-size: 12px; color:#9ca3af; margin-top: 10px; }}
</style>
</head>
<body>

<header>
  <h1>📋 Dashboard – Relatório de Óbitos 2025</h1>
  <p>Consolidado de Janeiro a Dezembro/2025 · {len(full):,} registros analisados</p>
</header>

<div class="container">
  <div class="kpis">
    <div class="kpi-card">
      <div class="label">Total de Declarações</div>
      <div class="value">{total_ndo:,}</div>
      <div class="sub">Nº Declaração de Óbito</div>
    </div>
    <div class="kpi-card">
      <div class="label">Média de Idade</div>
      <div class="value">{media_idade:.1f} anos</div>
      <div class="sub">{n_idade_validos} registros com idade válida</div>
    </div>
    <div class="kpi-card">
      <div class="label">Abordados</div>
      <div class="value">{sim} <span style="font-size:14px;color:#9ca3af;font-weight:600;">({pct_sim:.1f}%)</span></div>
      <div class="sub">Não abordados: {nao} ({pct_nao:.1f}%)</div>
    </div>
    <div class="kpi-card">
      <div class="label">Médicos Distintos</div>
      <div class="value">{n_medicos}</div>
      <div class="sub">Responsáveis pelas notificações</div>
    </div>
  </div>

  <div class="grid">
    <div class="card full">
      <h3>Nº de Declarações de Óbito por Mês</h3>
      <div class="chart-wrap" style="height:340px;"><canvas id="chartMes"></canvas></div>
    </div>

    <div class="card">
      <h3>Média de Idade por Mês</h3>
      <div class="chart-wrap" style="height:320px;"><canvas id="chartIdade"></canvas></div>
    </div>

    <div class="card" style="display:flex; gap:14px; align-items:center;">
      <div style="flex:1;">
        <h3>Distribuição da Contra-indicação</h3>
        <div class="chart-wrap" style="height:260px;"><canvas id="chartContra"></canvas></div>
      </div>
      <div class="side-card" style="min-width:190px;">
        <div style="font-weight:700; margin-bottom:6px; font-size:13px; color:#374151;">Resumo</div>
        {contra_rows}
        <div class="note">*"Contra-indicação" é um campo categórico (não numérico); a métrica exibida é a distribuição percentual, não uma média aritmética.</div>
      </div>
    </div>

    <div class="card">
      <h3>Abordados x Não Abordados</h3>
      <div class="chart-wrap" style="height:320px;"><canvas id="chartAbordado"></canvas></div>
    </div>

    <div class="card full">
      <h3>Top {top_n} Médicos por Nº de Declarações de Óbito</h3>
      <div class="chart-wrap" style="height:480px;"><canvas id="chartMedico"></canvas></div>
    </div>

    <div class="card full">
      <h3>Tabela completa – Declarações por Médico ({len(tabela_medicos)} médicos)</h3>
      <div class="scroll-table">
        <table class="medicos">
          <thead><tr><th>Médico</th><th>Qtde de Declarações</th></tr></thead>
          <tbody>{rows_html}</tbody>
        </table>
      </div>
      <div class="note">Nomes normalizados (maiúsculas/acentos/espaços) para reduzir duplicidades de digitação. Pequenas variações de grafia ainda podem existir na planilha original.</div>
    </div>
  </div>
</div>

<footer>Gerado automaticamente a partir de Relatorio_de_obito_2025.xlsx</footer>

<script>
const DATA = {json.dumps(data_js, ensure_ascii=False)};
Chart.defaults.font.family = "Inter, Segoe UI, Arial, sans-serif";
Chart.defaults.color = "#4b5563";

new Chart(document.getElementById('chartMes'), {{
  type: 'bar',
  data: {{
    labels: DATA.meses,
    datasets: [{{
      label: 'Declarações de Óbito',
      data: DATA.por_mes,
      backgroundColor: '{COLOR_PRIMARY}',
      borderRadius: 6,
      maxBarThickness: 46,
    }}]
  }},
  options: {{
    responsive: true, maintainAspectRatio: false,
    plugins: {{ legend: {{ display: false }},
      tooltip: {{ callbacks: {{ label: (c) => ` ${{c.parsed.y}} declarações` }} }} }},
    scales: {{
      x: {{ grid: {{ display: false }} }},
      y: {{ beginAtZero: true, grid: {{ color: '#eef0f3' }} }}
    }}
  }}
}});

new Chart(document.getElementById('chartIdade'), {{
  type: 'line',
  data: {{
    labels: DATA.meses,
    datasets: [
      {{
        label: 'Média de idade',
        data: DATA.idade_mes,
        borderColor: '{COLOR_SECOND}',
        backgroundColor: '{COLOR_SECOND}',
        tension: 0.3,
        pointRadius: 4,
        spanGaps: true,
      }},
      {{
        label: 'Média geral (' + DATA.media_idade + ')',
        data: DATA.meses.map(() => DATA.media_idade),
        borderColor: '{COLOR_AMBER}',
        borderDash: [6,4],
        pointRadius: 0,
        borderWidth: 1.5,
      }}
    ]
  }},
  options: {{
    responsive: true, maintainAspectRatio: false,
    plugins: {{ legend: {{ position: 'bottom' }},
      tooltip: {{ callbacks: {{ label: (c) => ` ${{c.dataset.label}}: ${{c.parsed.y}} anos` }} }} }},
    scales: {{
      x: {{ grid: {{ display: false }} }},
      y: {{ grid: {{ color: '#eef0f3' }}, title: {{ display:true, text:'Idade média (anos)' }} }}
    }}
  }}
}});

new Chart(document.getElementById('chartContra'), {{
  type: 'doughnut',
  data: {{
    labels: DATA.contra_labels,
    datasets: [{{
      data: DATA.contra_values,
      backgroundColor: ['{COLOR_PRIMARY}', '{COLOR_AMBER}', '{COLOR_RED}'],
      borderWidth: 2, borderColor: '#fff',
    }}]
  }},
  options: {{
    responsive: true, maintainAspectRatio: false,
    cutout: '58%',
    plugins: {{ legend: {{ display: false }},
      tooltip: {{ callbacks: {{ label: (c) => {{
        const total = c.dataset.data.reduce((a,b)=>a+b,0);
        const pct = (c.parsed/total*100).toFixed(1);
        return ` ${{c.label}}: ${{c.parsed}} (${{pct}}%)`;
      }} }} }} }}
  }}
}});

new Chart(document.getElementById('chartAbordado'), {{
  type: 'bar',
  data: {{
    labels: ['Não abordado', 'Abordado'],
    datasets: [{{
      data: [DATA.nao, DATA.sim],
      backgroundColor: ['{COLOR_RED}', '{COLOR_GREEN}'],
      borderRadius: 6,
      maxBarThickness: 90,
    }}]
  }},
  options: {{
    responsive: true, maintainAspectRatio: false,
    plugins: {{ legend: {{ display: false }} }},
    scales: {{
      x: {{ grid: {{ display: false }} }},
      y: {{ beginAtZero: true, grid: {{ color: '#eef0f3' }} }}
    }}
  }}
}});

new Chart(document.getElementById('chartMedico'), {{
  type: 'bar',
  data: {{
    labels: DATA.top_medicos_labels,
    datasets: [{{
      data: DATA.top_medicos_values,
      backgroundColor: '{COLOR_ACCENT}',
      borderRadius: 5,
    }}]
  }},
  options: {{
    indexAxis: 'y',
    responsive: true, maintainAspectRatio: false,
    plugins: {{ legend: {{ display: false }} }},
    scales: {{
      x: {{ beginAtZero: true, grid: {{ color: '#eef0f3' }} }},
      y: {{ grid: {{ display: false }} }}
    }}
  }}
}});
</script>

</body>
</html>
"""

with open(OUT_PATH, 'w', encoding='utf-8') as f:
    f.write(html)

print('OK - dashboard gerado')
print('Total NDO:', total_ndo)
print('Media idade:', media_idade)
print('Abordados SIM/NAO:', sim, nao)
print(contra_counts)
