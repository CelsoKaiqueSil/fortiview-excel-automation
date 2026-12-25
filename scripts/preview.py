"""Preview deterministic synthetic traffic totals, expressed in GiB."""
from pathlib import Path
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from fortiview_excel.pipeline import load_traffic

ROOT = Path(__file__).resolve().parents[1]
frame = load_traffic(ROOT / 'data/traffic_sample.csv')
data = frame.groupby(['device', 'direction'])['bytes'].sum().unstack().rename(columns={'received': 'Recebido', 'sent': 'Enviado'}) / 1024**3
fig, ax = plt.subplots(figsize=(13, 7), facecolor='#f6f8f9')
fig.subplots_adjust(top=.70, bottom=.20, left=.10, right=.95)
fig.text(.06, .93, 'FortiView Excel Automation', fontsize=24, weight='bold', color='#173631')
fig.text(.06, .85, '8 amostras | 2 equipamentos fictícios | atualização sem duplicidade', fontsize=13, color='#52636b')
data.plot.bar(ax=ax, color=['#147e57', '#008aab'], rot=0)
ax.set_facecolor('#f6f8f9')
ax.set_ylabel('GiB acumulados na amostra')
ax.set_xlabel('Equipamento')
ax.yaxis.set_major_formatter(lambda value, _: f'{value:.1f}'.replace('.', ','))
ax.spines[['top', 'right']].set_visible(False)
ax.legend(title='Direção', frameon=False)
fig.text(.06, .07, 'Imagem gerada em Python por scripts/preview.py. Dados fictícios. 1 GiB = 1024³ bytes.', fontsize=11, color='#52636b')
output = ROOT / 'docs/images/preview.png'
output.parent.mkdir(parents=True, exist_ok=True)
fig.savefig(output, dpi=140)
plt.close(fig)
