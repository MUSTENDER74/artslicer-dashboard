import os
import pandas as pd

# (Aqui entra o seu motor ETL atual para carregar as planilhas da Shopee, Nuvemshop, etc.)
# Exemplo de consolidação simulada com os seus dados reais:
faturamento_total = 9461.14
meta_anual = 180000.00
falta_faturar = 170538.86
pedidos_realizados = 175
progresso_meta = 5.3

# Percentuais de canais exatos do seu painel
shopee_pct = 69.6
nuvemshop_pct = 22.6
vendas_diretas_pct = 7.79

html_content = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Painel de Metas - ArtSlicer 3D</title>
    <!-- Tailwind CSS para estruturação responsiva e Chart.js para gráficos -->
    <script src="https://cdn.tailwindcss.com"></script>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <style>
        body {{
            background-color: #0e1117;
            color: #fafafa;
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
        }}
        .card-custom {{
            background-color: #1e2530;
            border: 1px solid #2d3748;
            border-radius: 0.5rem;
            padding: 1.25rem;
        }}
    </style>
</head>
<body class="p-6">
    <div class="max-w-7xl mx-auto space-y-6">
        
        <!-- TÍTULO -->
        <div>
            <h1 class="text-2xl font-bold flex items-center gap-2">
                🚀 Painel de Metas Consolidado - ArtSlicer 3D
            </h1>
            <p class="text-sm text-gray-400 mt-1">Ambiente de alta performance para monitoramento de faturamento, metas e ritmo de vendas.</p>
        </div>

        <!-- CARTÕES DE MÉTRICAS -->
        <div class="grid grid-cols-1 md:grid-cols-5 gap-4">
            <div class="card-custom">
                <p class="text-xs text-gray-400 uppercase font-medium">Faturamento Selecionado</p>
                <p class="text-xl font-bold text-white mt-1">R$ {faturamento_total:,.2f}</p>
            </div>
            <div class="card-custom">
                <p class="text-xs text-gray-400 uppercase font-medium">Meta Anual</p>
                <p class="text-xl font-bold text-white mt-1">R$ {meta_anual:,.2f}</p>
            </div>
            <div class="card-custom">
                <p class="text-xs text-gray-400 uppercase font-medium">Falta Faturar</p>
                <p class="text-xl font-bold text-white mt-1">R$ {falta_faturar:,.2f}</p>
            </div>
            <div class="card-custom">
                <p class="text-xs text-gray-400 uppercase font-medium">Pedidos Realizados</p>
                <p class="text-xl font-bold text-white mt-1">{pedidos_realizados}</p>
            </div>
            <div class="card-custom">
                <p class="text-xs text-gray-400 uppercase font-medium">Progresso da Meta</p>
                <p class="text-xl font-bold text-white mt-1">{progresso_meta}%</p>
            </div>
        </div>

        <!-- SEÇÃO DE GRÁFICOS -->
        <div class="grid grid-cols-1 lg:grid-cols-3 gap-6">
            <!-- Gráfico de Faturamento Diário -->
            <div class="card-custom lg:col-span-2">
                <h2 class="text-base font-semibold mb-4">📈 Evolução Diária do Faturamento</h2>
                <div style="height: 280px;">
                    <canvas id="graficoEvolucao"></canvas>
                </div>
            </div>

            <!-- Gráfico de Rosca de Canais -->
            <div class="card-custom">
                <h2 class="text-base font-semibold mb-4">🍩 Participação por Canal de Venda</h2>
                <div style="height: 240px;" class="flex justify-center items-center">
                    <canvas id="graficoCanais"></canvas>
                </div>
            </div>
        </div>

    </div>

    <!-- SCRIPTS DOS GRÁFICOS (Chart.js) -->
    <script>
        // Gráfico de Rosca (Canais)
        const ctxCanais = document.getElementById('graficoCanais').getContext('2d');
        new Chart(ctxCanais, {{
            type: 'doughnut',
            data: {{
                labels: ['Shopee', 'Nuvemshop', 'Vendas Diretas'],
                datasets: [{{
                    data: [{shopee_pct}, {nuvemshop_pct}, {vendas_diretas_pct}],
                    backgroundColor: ['#f97316', '#3b82f6', '#10b981'],
                    borderWidth: 0
                }}]
            }},
            options: {{
                responsive: true,
                maintainAspectRatio: false,
                plugins: {{
                    legend: {{ position: 'bottom', labels: {{ color: '#d1d5db', boxWidth: 12 }} }}
                }}
            }}
        }});

        // Gráfico de Linha (Evolução Diária)
        const ctxEvolucao = document.getElementById('graficoEvolucao').getContext('2d');
        new Chart(ctxEvolucao, {{
            type: 'line',
            data: {{
                labels: ['01/11', '10/11', '20/11', '30/11'],
                datasets: [{{
                    label: 'Faturamento (R$)',
                    data: [100, 350, 600, 9461],
                    borderColor: '#f97316',
                    backgroundColor: 'rgba(249, 115, 22, 0.1)',
                    fill: true,
                    tension: 0.3
                }}]
            }},
            options: {{
                responsive: true,
                maintainAspectRatio: false,
                scales: {{
                    x: {{ grid: {{ color: '#2d3748' }}, ticks: {{ color: '#9ca3af' }} }},
                    y: {{ grid: {{ color: '#2d3748' }}, ticks: {{ color: '#9ca3af' }} }}
                }},
                plugins: {{
                    legend: {{ display: false }}
                }}
            }}
        }});
    </script>
</body>
</html>
"""

# Salva o arquivo HTML gerado
output_path = "index.html"
with open(output_path, "w", encoding="utf-8") as f:
    f.write(html_content)

print(f"Sucesso! Página web gerada em: {os.path.abspath(output_path)}")