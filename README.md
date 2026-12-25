# FortiView Excel Automation

![FortiView Excel Automation: capa ilustrativa de dados e automação](docs/images/cover.png)

[![CI](https://github.com/CelsoKaiqueSil/fortiview-excel-automation/actions/workflows/ci.yml/badge.svg)](https://github.com/CelsoKaiqueSil/fortiview-excel-automation/actions/workflows/ci.yml)

**Uma rotina recorrente, uma entrega consistente.** Automação de planilhas de
tráfego com normalização, prevenção de duplicidades, backup e auditoria.

[Baixar Excel de exemplo](docs/examples/traffic_weekly.xlsx) ·
[Executar](#executar) ·
[Agendamento Windows](scripts/run_windows.ps1) ·
[Regras de atualização](#concorrência-e-dados-corrigidos)

## Resultado em uma leitura

![Totais de tráfego calculados a partir da amostra sintética](docs/images/preview.png)

<sub>Imagem gerada em Python: 8 amostras de 2 equipamentos fictícios. Conversão binária com fator 1024; o resumo usa GiB, não GB decimal.</sub>

A edição pública funciona offline e não envia arquivos para OneDrive ou SharePoint.

## Fluxo

```mermaid
flowchart LR
    A["Exportação FortiView<br>sintética"] --> B["Leitura"]
    B --> C["Normalização de unidades"]
    C --> D["Deduplicação"]
    D --> E["Backup do arquivo atual"]
    E --> F["Atualização do Excel"]
    F --> G["OneDrive / SharePoint<br>camada opcional"]
```

## Recursos

- conversão de B, KB, MB, GB e TB para bytes;
- preservação do histórico e prevenção de duplicidades;
- backup com data e hora antes de alterar um arquivo existente;
- páginas `Dados` e `Resumo`;
- cabeçalhos, filtros, congelamento de painel e larguras configuradas;
- execução pelo Windows Task Scheduler ou cron;
- configuração externa por variáveis de ambiente.

## Executar

```bash
python -m venv .venv
source .venv/bin/activate  # Linux/macOS
python -m pip install -e ".[dev]"
fortiview-excel --input data/traffic_sample.csv --output output/traffic_weekly.xlsx
pytest -q
```

No Windows PowerShell: `.\.venv\Scripts\Activate.ps1` em lugar de `source`.
Sem ativação: `.\.venv\Scripts\python.exe -m fortiview_excel.pipeline`.
Para testar, use o mesmo Python com `-m pytest`.

Resultado esperado na primeira execução: `inserted=8`. Na segunda: `inserted=0` e
um novo backup. `python scripts/validate_exports.py` confere os arquivos.
`python scripts/preview.py` regenera a imagem dos totais.

## Concorrência e dados corrigidos

Uma segunda execução falha enquanto existir a trava `.xlsx.lock`. Só apague a trava
depois de confirmar que o processo anterior terminou, porque ela não expira sozinha.
No Windows, salve e feche o Excel antes de atualizar.

Cada linha é identificada por `collected_at + device + interface + direction`. Conflitos
dentro da mesma entrada bloqueiam a atualização. Dados corrigidos em uma execução posterior
substituem o valor, e o anterior fica na auditoria e no backup. A trava vale para um
computador só: não rode duas cópias em pastas sincronizadas.

No Windows, o script [run_windows.ps1](scripts/run_windows.ps1) pode ser associado
ao Agendador de Tarefas. Em Linux, use [run_linux.sh](scripts/run_linux.sh).

## Segurança

A edição pública não realiza login em firewall, não contém IPs reais e não envia
arquivos a um tenant. A integração com Microsoft Graph é apresentada como fronteira
arquitetural e deve utilizar uma identidade de aplicativo com o menor privilégio
possível.

## Contexto profissional

O estudo representa uma automação recorrente de tráfego enviado e recebido,
mantendo o padrão visual da planilha operacional e reduzindo cópias manuais.
