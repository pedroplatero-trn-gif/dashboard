import os
import json
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
 
# =====================================================================
# CONFIGURACIÓN DE RUTAS Y NOMBRES DE ARCHIVO
# =====================================================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

FUENTES_MENSUALES = {
    "2026-11": os.path.join(BASE_DIR, "reporte_sucio.xlsx"),
    "2026-12": os.path.join(BASE_DIR, "conversiones_diciembre_2026.xlsx"),
}
EXCEL_SALIDA = os.path.join(BASE_DIR, "Reporte_Limpiado_Visual.xlsx")
PLANTILLA_HTML = os.path.join(BASE_DIR, "dashboard_template.html")
DASHBOARD_SALIDA = os.path.join(BASE_DIR, "index.html")

# Paleta de Colores Oficial HAVAS (Blanco, Negro y Rojo)
COLOR_HAVAS_BLACK = "111111"  # Negro corporativo para cabeceras
COLOR_HAVAS_RED = "E31B23"    # Rojo Havas
COLOR_LIGHT_BG = "F8FAFC"     # Gris muy claro para filas alternas
COLOR_WHITE = "FFFFFF"

# =====================================================================
# PLANTILLA HTML INTEGRADA (Identidad Corporativa HAVAS)
# =====================================================================
HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Havas - Performance Dashboard: GCLID vs LOGS<title>
    <style>
        :root {
            --primary: #111111; /* Havas Black */
            --havas-red: #e31b23; /* Havas Red */
            --secondary: #00a896; /* Naturgy Teal */
            --accent: #ff6b6b;
            --bg-main: #f4f7f6;
            --bg-card: #ffffff;
            --text-dark: #111111;
            --text-light: #718096;
            --border: #e2e8f0;
            --success: #48bb78;
            --warning: #ed8936;
            --danger: #e53e3e;
        }
        * { box-sizing: border-box; margin: 0; padding: 0; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; }
        body { background-color: var(--bg-main); color: var(--text-dark); line-height: 1.5; padding-bottom: 50px; }
        
        /* HEADER CORPORATIVO HAVAS: FONDO BLANCO, LOGO ROJO, LETRAS NEGRAS */
        header { 
            background-color: #ffffff; 
            border-bottom: 2px solid var(--border); 
            color: #000000; 
            padding: 15px 40px; 
            display: flex; 
            justify-content: space-between; 
            align-items: center; 
            box-shadow: 0 2px 8px rgba(0,0,0,0.04); 
        }
        .logo-area { display: flex; align-items: center; gap: 15px; }
        .logo-havas {
    display: block;
    width: 110px;
    height: 42px;
    object-fit: contain;
    border-right: 2px solid var(--border);
    padding-right: 15px;
} 
        .project-title { 
            font-size: 1.1rem; 
            font-weight: 700; 
            color: #000000; 
        }
        .badge-client { 
            background-color: #f7fafc; 
            color: var(--text-dark); 
            border: 1px solid var(--border);
            font-weight: bold; 
            padding: 6px 14px; 
            border-radius: 20px; 
            font-size: 0.85rem; 
        }

        .container { max-width: 1600px; margin: 24px auto; padding: 0 24px; }
        .kpi-row { display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 20px; margin-bottom: 30px; }
        .kpi-card { background-color: var(--bg-card); border-radius: 12px; padding: 24px; box-shadow: 0 4px 6px rgba(0,0,0,0.02); border: 1px solid var(--border); position: relative; overflow: hidden; transition: transform 0.2s; }
        .kpi-card:hover { transform: translateY(-2px); }
        .kpi-card::before { content: ''; position: absolute; top: 0; left: 0; width: 4px; height: 100%; background-color: var(--havas-red); }
        .kpi-card.alert::before { background-color: var(--accent); }
        .kpi-label { font-size: 0.85rem; color: var(--text-light); text-transform: uppercase; font-weight: 600; letter-spacing: 0.5px; }
        .kpi-value { font-size: 2.2rem; font-weight: 700; color: var(--primary); margin: 10px 0; }
        .kpi-desc { font-size: 0.8rem; color: var(--text-light); }
        .dashboard-grid { display: grid; grid-template-columns: 1fr; gap: 30px; }
        @media (min-width: 1024px) {
    .dashboard-grid {
        grid-template-columns: 280px minmax(0, 1fr);
        gap: 20px;
    }
}
        .sidebar-card { background-color: var(--bg-card); border-radius: 12px; padding: 24px; box-shadow: 0 4px 6px rgba(0,0,0,0.02); border: 1px solid var(--border); height: fit-content; }
        .filter-group { margin-bottom: 20px; }
        .filter-label { display: block; font-size: 0.9rem; font-weight: 600; margin-bottom: 10px; color: var(--primary); }
        .select-input { width: 100%; padding: 10px 12px; border-radius: 8px; border: 1px solid var(--border); background-color: #fff; color: var(--text-dark); font-size: 0.95rem; outline: none; cursor: pointer; }
        .main-card { background-color: var(--bg-card); border-radius: 12px; padding: 24px; box-shadow: 0 4px 6px rgba(0,0,0,0.02); border: 1px solid var(--border); }
        .card-header-flex { display: flex; justify-content: space-between; align-items: center; border-bottom: 1px solid var(--border); padding-bottom: 15px; margin-bottom: 20px; flex-wrap: wrap; gap: 15px; }
        .card-title { font-size: 1.25rem; font-weight: 700; color: var(--primary); }
        .visual-chart-container { margin-bottom: 30px; background: #fafbfc; border-radius: 8px; padding: 20px; border: 1px dashed var(--border); }
        .coverage-bar-group { margin-bottom: 15px; }
        .coverage-labels { display: flex; justify-content: space-between; font-size: 0.85rem; margin-bottom: 5px; }
        .campaign-name-label { font-weight: 600; color: var(--primary); max-width: 70%; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
        .bar-line {
    display: grid;
    grid-template-columns: 52px minmax(0, 1fr);
    align-items: center;
    gap: 8px;
    margin: 5px 0;
}

.bar-series {
    font-size: 0.7rem;
    font-weight: 700;
    color: var(--text-light);
}

.bar-track {
    width: 100%;
    height: 10px;
    background-color: #edf2f7;
    border-radius: 12px;
    overflow: hidden;
}

.bar-fill-gclid,
.bar-fill-logs {
    height: 100%;
    border-radius: 12px;
}

.bar-fill-gclid {
    background-color: var(--havas-red);
}

.bar-fill-logs {
    background-color: var(--primary);
}

        .table-responsive { overflow-x: auto; }
        table { width: 100%; border-collapse: collapse; text-align: left; font-size: 0.9rem; }
        th { background-color: #111111; color: #ffffff; padding: 12px 16px; font-weight: 700; border-bottom: 2px solid var(--border); text-transform: uppercase; font-size: 0.75rem; letter-spacing: 0.5px; }
        td { padding: 14px 16px; border-bottom: 1px solid var(--border); color: var(--text-dark); }
        tr:hover td { background-color: #fcfdfe; }
        .badge-coverage { display: inline-block; padding: 3px 8px; border-radius: 12px; font-size: 0.8rem; font-weight: 600; }
        .badge-good { background-color: rgba(72, 187, 120, 0.15); color: var(--success); }
        .badge-warning { background-color: rgba(237, 137, 54, 0.15); color: var(--warning); }
        .badge-danger { background-color: rgba(229, 62, 98, 0.15); color: var(--danger); }
        .info-banner { background-color: #f7fafc; border-left: 4px solid var(--havas-red); padding: 15px 20px; border-radius: 0 8px 8px 0; font-size: 0.85rem; color: var(--text-dark); margin-bottom: 25px; display: flex; align-items: center; gap: 12px; }
        .search-input { padding: 8px 12px; border: 1px solid var(--border); border-radius: 6px; font-size: 0.85rem; width: 220px; outline: none; }
        .btn-action { background-color: var(--primary); color: white; border: none; padding: 8px 16px; border-radius: 6px; font-weight: 600; font-size: 0.85rem; cursor: pointer; display: inline-flex; align-items: center; gap: 8px; text-decoration: none; }
        .tab-btn { background-color: transparent; border: none; font-size: 0.95rem; font-weight: 600; padding: 8px 16px; cursor: pointer; color: var(--text-light); border-bottom: 2px solid transparent; }
        .tab-btn.active { color: var(--primary); border-bottom-color: var(--havas-red); }
        .tab-nav { display: flex; gap: 15px; margin-bottom: 25px; border-bottom: 1px solid var(--border); }
        .python-sync-box { background: #edf2f7; border-radius: 8px; padding: 15px; font-size: 0.8rem; margin-top: 25px; border: 1px solid #cbd5e0; }
        /* Evolutivo mensual: sección separada de filtros, barras y CSV */
#monthly-view {
    display: none;
}

.monthly-heading {
    margin: 0 0 16px;
}

.monthly-heading h2 {
    margin: 4px 0;
    font-size: 1.4rem;
}

.monthly-heading p {
    color: var(--text-light);
    font-size: 0.85rem;
}

.monthly-grid {
    display: grid;
    grid-template-columns: repeat(2, minmax(0, 1fr));
    gap: 16px;
}

.monthly-card {
    min-width: 0;
    background: var(--bg-card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 18px;
    box-shadow: 0 4px 6px rgba(0,0,0,.02);
}

.monthly-card h3 {
    font-size: 1rem;
    margin: 0 0 3px;
}

.monthly-card p {
    color: var(--text-light);
    font-size: .78rem;
    margin: 0 0 8px;
}

.monthly-chart {
    display: block;
    width: 100%;
    height: auto;
}

.monthly-gridline {
    stroke: #e7ebf1;
    stroke-width: 1;
}

.monthly-axis {
    fill: #718096;
    font-size: 10px;
}

.monthly-month {
    fill: #64748b;
    font-size: 10px;
}

.monthly-line {
    fill: none;
    stroke-width: 2.7;
    stroke-linecap: round;
    stroke-linejoin: round;
}

.monthly-point {
    stroke: #fff;
    stroke-width: 1.7;
    cursor: crosshair;
}

.monthly-bar {
    cursor: crosshair;
}

.monthly-point:focus-visible,
.monthly-bar:focus-visible {
    stroke: #111;
    stroke-width: 3;
}

.monthly-legend {
    display: flex;
    justify-content: center;
    flex-wrap: wrap;
    gap: 16px;
    margin-top: 5px;
    color: var(--text-light);
    font-size: .72rem;
}

.monthly-legend-item {
    display: inline-flex;
    align-items: center;
    gap: 6px;
}

.monthly-swatch {
    width: 9px;
    height: 9px;
    border-radius: 50%;
}

.monthly-tooltip {
    display: none;
    position: fixed;
    z-index: 9999;
    pointer-events: none;
    max-width: 290px;
    padding: 8px 10px;
    border-radius: 7px;
    background: #17212b;
    color: #fff;
    box-shadow: 0 8px 22px rgba(16,32,48,.25);
    font-size: 12px;
    line-height: 1.45;
}

.monthly-tooltip strong {
    display: block;
    margin-bottom: 2px;
}

@media (max-width: 760px) {
    .monthly-grid {
        grid-template-columns: 1fr;
    }

    .monthly-card {
        padding: 14px;
    }
}

    </style>
</head>
<body>
    <header>
        <div class="logo-area">
            <img class="logo-havas" src="havas-logo.png" alt="HAVAS">
            <span class="project-title">Auditor de Conversiones (GCLID vs LOGS)</span>
        </div>
        <div><span class="badge-client">Cliente: Naturgy Energía</span></div>
    </header>
    <div class="container">
        <div class="info-banner">
            <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"></circle><line x1="12" y1="16" x2="12" y2="12"></line><line x1="12" y1="8" x2="12.01" y2="8"></line></svg>
            <div>Este reporte audita la discrepancia entre las conversiones registradas en el link con GCLID y las confirmadas en los LOGS internos de Naturgy.</div>
        </div>
        <div class="kpi-row">
    <div class="kpi-card">
        <div class="kpi-label" id="kpi-link-label">LINK con GCLID Totales</div>
        <div class="kpi-value" id="kpi-link">0</div>
        <div class="kpi-desc" id="kpi-link-desc">
            Conversiones asociadas a clicks calificados
        </div>
    </div>

    <div class="kpi-card">
        <div class="kpi-label" id="kpi-logs-label">LOGS Confirmados Totales</div>
        <div class="kpi-value" id="kpi-logs">0</div>
        <div class="kpi-desc" id="kpi-logs-desc">
            Conversiones reportadas en sistemas internos
        </div>
    </div>

    <div class="kpi-card" id="kpi-cobertura-card">
        <div class="kpi-label" id="kpi-cobertura-label">% Cobertura General</div>
        <div class="kpi-value" id="kpi-cobertura">0%</div>
        <div class="kpi-desc" id="kpi-cobertura-desc">
            Ratio promedio LOGS vs LINK
        </div>
    </div>

    <div class="kpi-card alert" id="kpi-alerts-card">
        <div class="kpi-label">Alertas de Desviación</div>
        <div class="kpi-value" id="kpi-alerts">0</div>
        <div class="kpi-desc" id="kpi-alerts-desc">
            Contratos fuera del margen óptimo (90%–105%)
        </div>
    </div>
</div>


        
        <!-- Pestañas corregidas con IDs para evitar fallos de comillas -->
        <div class="tab-nav">
            <button id="btn-tab-normal" class="tab-btn active" onclick="switchTab('normal')">Vista General (Contratos)</button>
            <button id="btn-tab-campana" class="tab-btn" onclick="switchTab('campana')">Desglose por Campaña</button>
            <button id="btn-tab-evolutivo" class="tab-btn"onclick="switchTab('evolutivo')">Evolutivo Mensual</button>

        </div>
        
        <div class="dashboard-grid">
            <div class="sidebar-card">
                <h3 style="font-size: 1.05rem; margin-bottom: 20px; color: var(--primary);">Filtros de Análisis</h3>
                <div class="filter-group">
                    <label class="filter-label" for="contract-filter">Acción de conversión:</label>
                    <select id="contract-filter" class="select-input" onchange="applyFilters()">
                        <option value="all">-- Todos los Contratos --</option>
                    </select>
                </div>
                <div class="filter-group" id="campaign-filter-wrapper" style="display: none;">
                    <label class="filter-label" for="campaign-filter">Campaña:</label>
                    <select id="campaign-filter" class="select-input" onchange="applyFilters()">
                        <option value="all">-- Todas las campañas --</option>
                    </select>
                </div>
                <button type="button" class="btn-action" onclick="resetFilters()">
                    Restablecer filtros
                </button>
                <div class="python-sync-box">
                    <h4 style="margin-bottom: 8px;">🔄 Sincronizado por Python</h4>
                    <p>Los datos han sido leídos y procesados del excel original automáticamente.</p>
                </div>
            </div>
            <div class="main-card">
                <div class="card-header-flex">
                    <div>
    <div class="card-title" id="table-title">Análisis de Cobertura Global</div>
    <div id="report-period" style="font-size:.75rem;color:var(--text-light);margin-top:4px">
        Datos de noviembre 2026 · corte al 23/11/2026
    </div>
</div>

                    <div><button class="btn-action" onclick="exportCSV()">Exportar CSV Limpio</button></div>
                </div>
                <div class="visual-chart-container" id="visual-chart-box">
                    <h4 style="font-size: 0.9rem; margin-bottom: 15px; color: var(--text-light); text-transform: uppercase;">Comparación Visual: GCLID vs LOGS</h4>
                    <div id="chart-list"></div>
                </div>
                <div class="table-responsive">
                    <table id="data-table">
                        <thead><tr id="table-headers"></tr></thead>
                        <tbody id="table-body"></tbody>
                    </table>
                </div>
            </div>
        </div>
        <div id="monthly-view">
    <div class="monthly-heading">
        <h2>Evolutivo Mensual</h2>
        <p>
            Enero–Noviembre de 2026. Pasa el cursor por un punto o una barra
            para consultar el valor exacto.
        </p>
    </div>

    <div class="monthly-grid">
        <article class="monthly-card">
            <h3>Conversiones LINK vs GCLID</h3>
            <p>Volumen mensual</p>
            <div id="monthly-link-chart"></div>
            <div class="monthly-legend">
                <span class="monthly-legend-item">
                    <i class="monthly-swatch" style="background:#e31b23"></i>LINK total
                </span>
                <span class="monthly-legend-item">
                    <i class="monthly-swatch" style="background:#3672bd"></i>LINK con GCLID
                </span>
            </div>
        </article>

        <article class="monthly-card">
            <h3>Cobertura GCLID</h3>
            <p>LINK con GCLID ÷ LINK sin CE</p>
            <div id="monthly-gclid-chart"></div>
            <div class="monthly-legend">
                <span class="monthly-legend-item">
                    <i class="monthly-swatch" style="background:#e31b23"></i>Cobertura GCLID
                </span>
            </div>
        </article>

        <article class="monthly-card">
            <h3>LOGS vs conversiones de GAds</h3>
            <p>Volumen mensual</p>
            <div id="monthly-logs-chart"></div>
            <div class="monthly-legend">
                <span class="monthly-legend-item">
                    <i class="monthly-swatch" style="background:#e31b23"></i>LOGS
                </span>
                <span class="monthly-legend-item">
                    <i class="monthly-swatch" style="background:#3672bd"></i>GAds
                </span>
            </div>
        </article>

        <article class="monthly-card">
            <h3>Cobertura de GAds</h3>
            <p>GAds ÷ LOGS</p>
            <div id="monthly-gads-chart"></div>
            <div class="monthly-legend">
                <span class="monthly-legend-item">
                    <i class="monthly-swatch" style="background:#e31b23"></i>Cobertura GAds vs LOGS
                </span>
            </div>
        </article>
    </div>
</div>

<div id="monthly-tooltip" class="monthly-tooltip" role="status" aria-live="polite"></div>

    </div>
    <script>
        // DATOS INYECTADOS POR PYTHON
        // INSERT_DATA_RESULTADOS_HERE
        // INSERT_DATA_CAMPANAS_HERE

let currentTab = 'normal';
let currentFilteredData = [];

function initFilters() {
    const contractSelect = document.getElementById('contract-filter');

    contractSelect.innerHTML =
        '<option value="all">-- Todos los Contratos --</option>';

    const contracts = [
        ...new Set(
            [...dataResultados, ...dataCampanas]
                .map(item => item.contrato)
                .filter(Boolean)
        )
    ].sort((a, b) => a.localeCompare(b, 'es'));

    contracts.forEach(contract => {
        const option = document.createElement('option');
        option.value = contract;
        option.textContent = contract;
        contractSelect.appendChild(option);
    });

    updateCampaignOptions();
}

function updateCampaignOptions() {
    const campaignSelect = document.getElementById('campaign-filter');
    const selectedContract =
        document.getElementById('contract-filter').value;
    const previousCampaign = campaignSelect.value;

    const campaigns = [
        ...new Set(
            dataCampanas
                .filter(item =>
                    selectedContract === 'all' ||
                    item.contrato === selectedContract
                )
                .map(item => item.campana)
                .filter(Boolean)
        )
    ].sort((a, b) => a.localeCompare(b, 'es'));

    campaignSelect.innerHTML =
        '<option value="all">-- Todas las campañas --</option>';

    campaigns.forEach(campaign => {
        const option = document.createElement('option');
        option.value = campaign;
        option.textContent = campaign;
        campaignSelect.appendChild(option);
    });

    // Mantiene la selección si sigue disponible para el contrato elegido.
    if (campaigns.includes(previousCampaign)) {
        campaignSelect.value = previousCampaign;
    }
}

function switchTab(tab) {
    currentTab = tab;

    const buttons = {
        normal: document.getElementById('btn-tab-normal'),
        campana: document.getElementById('btn-tab-campana'),
        evolutivo: document.getElementById('btn-tab-evolutivo')
    };

    document.querySelectorAll('.tab-btn').forEach(button => {
        button.classList.remove('active');
        button.setAttribute('aria-selected', 'false');
    });

    const selectedButton = buttons[tab];
    if (!selectedButton) {
        console.error('Pestaña desconocida:', tab);
        return;
    }

    selectedButton.classList.add('active');
    selectedButton.setAttribute('aria-selected', 'true');

    const dashboard = document.querySelector('.dashboard-grid');
    const monthlyView = document.getElementById('monthly-view');
    const campaignFilter = document.getElementById('campaign-filter-wrapper');

    if (tab === 'evolutivo') {
        dashboard.style.display = 'none';
        monthlyView.style.display = 'block';
        campaignFilter.style.display = 'none';
        updateMonthlyKPIs();
        return;
    }

    dashboard.style.display = '';
    monthlyView.style.display = 'none';

    if (tab === 'normal') {
        document.getElementById('table-title').textContent =
            'Análisis de Cobertura Global (Contratos)';
        campaignFilter.style.display = 'none';
    } else {
        document.getElementById('table-title').textContent =
            'Análisis de Cobertura Detallado (Campañas)';
        campaignFilter.style.display = 'block';
        updateCampaignOptions();
    }

    applyFilters();
}


function applyFilters() {
    const selectedContract =
        document.getElementById('contract-filter').value;

    if (currentTab === 'normal') {
        currentFilteredData = dataResultados.filter(item =>
            selectedContract === 'all' ||
            item.contrato === selectedContract
        );
    } else {
        const selectedCampaign =
            document.getElementById('campaign-filter').value;

        currentFilteredData = dataCampanas.filter(item =>
            (selectedContract === 'all' ||
                item.contrato === selectedContract) &&
            (selectedCampaign === 'all' ||
                item.campana === selectedCampaign)
        );
    }

    renderDashboard(currentFilteredData, currentTab === 'campana');
}

function resetFilters() {
    document.getElementById('contract-filter').value = 'all';
    document.getElementById('campaign-filter').value = 'all';
    updateCampaignOptions();
    applyFilters();
}


        function getCoverageStatus(ratio) {
            if (ratio >= 90 && ratio <= 105) return { class: 'badge-good', label: 'ÓPTIMO' };
            if ((ratio >= 80 && ratio < 90) || (ratio > 105 && ratio <= 115)) return { class: 'badge-warning', label: 'DESVIADO' };
            return { class: 'badge-danger', label: 'CRÍTICO' };
        }

        function renderDashboard(data, isCampanaView) {
            const headersRow = document.getElementById('table-headers');
            const tbody = document.getElementById('table-body');
            const chartList = document.getElementById('chart-list');

            if (!isCampanaView) {
                headersRow.innerHTML = `<th>Contrato</th><th style="text-align: right;">LINK con GCLID</th><th style="text-align: right;">LOGS</th><th style="text-align: right;">Cobertura %</th><th style="text-align: center;">Estado</th>`;
            } else {
                headersRow.innerHTML = `<th>Contrato</th><th>Campaña</th><th style="text-align: right;">LINK con GCLID</th><th style="text-align: right;">LOGS</th><th style="text-align: right;">Cobertura %</th><th style="text-align: center;">Estado</th>`;
            }

            tbody.innerHTML = '';
            chartList.innerHTML = '';
            let totalLink = 0; let totalLogs = 0; let alertCount = 0;
            const maxGclidVal = Math.max(
    ...data.flatMap(d => [Number(d.gclid) || 0, Number(d.logs) || 0]),
    10
);

const contratoSinFiltro =
    document.getElementById('contract-filter').value === 'all';

const campanaSinFiltro =
    document.getElementById('campaign-filter').value === 'all';

const filasGrafico = isCampanaView
    ? (
        contratoSinFiltro && campanaSinFiltro
            ? [...data]
                .sort((a, b) => b.gclid - a.gclid)
                .slice(0, 5)
            : data
      )
    : data.slice(0, 8); // Mantiene el límite actual en Vista General

const filasGraficoSet = new Set(filasGrafico);


            if (data.length === 0) {
                tbody.innerHTML = `<tr><td colspan="${isCampanaView ? 6 : 5}" style="text-align: center; color: var(--text-light);">No se encontraron registros.</td></tr>`;
                document.getElementById('visual-chart-box').style.display = 'none';
            } else {
                document.getElementById('visual-chart-box').style.display = 'block';
                data.forEach(item => {
                    totalLink += item.gclid;
                    totalLogs += item.logs;
                    const status = getCoverageStatus(item.ratio);
                    if (status.label !== 'ÓPTIMO') alertCount++;

                    const tr = document.createElement('tr');
                    if (!isCampanaView) {
                        tr.innerHTML = `<td style="font-weight:600; color:var(--primary);">${item.contrato}</td><td style="text-align:right;">${item.gclid.toLocaleString()}</td><td style="text-align:right;">${item.logs.toLocaleString()}</td><td style="text-align:right; font-weight:bold;">${item.ratio.toFixed(1)}%</td><td style="text-align:center;"><span class="badge-coverage ${status.class}">${status.label}</span></td>`;
                    } else {
                        tr.innerHTML = `<td style="font-size:0.8rem; color:var(--text-light);">${item.contrato}</td><td style="font-weight:600; color:var(--primary);">${item.campana}</td><td style="text-align:right;">${item.gclid.toLocaleString()}</td><td style="text-align:right;">${item.logs.toLocaleString()}</td><td style="text-align:right; font-weight:bold;">${item.ratio.toFixed(1)}%</td><td style="text-align:center;"><span class="badge-coverage ${status.class}">${status.label}</span></td>`;
                    }
                    tbody.appendChild(tr);

                    if (filasGraficoSet.has(item)) {
    const displayName = isCampanaView ? item.campana : item.contrato;
    const gclidWidth = (Number(item.gclid) || 0) / maxGclidVal * 100;
    const logsWidth = (Number(item.logs) || 0) / maxGclidVal * 100;

    const barHtml = `
        <div class="coverage-bar-group">
            <div class="coverage-labels">
                <span class="campaign-name-label">${displayName}</span>
                <span style="font-weight:bold;color:var(--primary);">
                    GCLID: ${item.gclid} vs LOGS: ${item.logs}
                    (${item.ratio.toFixed(1)}%)
                </span>
            </div>

            <div class="bar-line">
                <span class="bar-series">GCLID</span>
                <div class="bar-track">
                    <div class="bar-fill-gclid" style="width:${gclidWidth}%"></div>
                </div>
            </div>

            <div class="bar-line">
                <span class="bar-series">LOGS</span>
                <div class="bar-track">
                    <div class="bar-fill-logs" style="width:${logsWidth}%"></div>
                </div>
            </div>
        </div>`;

    chartList.insertAdjacentHTML('beforeend', barHtml);
}

                });
            }

            document.getElementById('kpi-link').textContent = totalLink.toLocaleString();
            document.getElementById('kpi-logs').textContent = totalLogs.toLocaleString();
            const generalRatio = totalLink > 0 ? (totalLogs / totalLink) * 100 : 0;
            document.getElementById('kpi-cobertura').textContent = `${generalRatio.toFixed(1)}%`;
            
            const alertsKpiCard = document.getElementById('kpi-alerts-card');
            const alertsKpiVal = document.getElementById('kpi-alerts');
            alertsKpiVal.textContent = alertCount;
            document.getElementById('kpi-link-label').textContent = 'LINK con GCLID Totales';
document.getElementById('kpi-link-desc').textContent =
    'Conversiones asociadas a clicks calificados';

document.getElementById('kpi-logs-label').textContent = 'LOGS Confirmados Totales';
document.getElementById('kpi-logs-desc').textContent =
    'Conversiones reportadas en sistemas internos';

document.getElementById('kpi-cobertura-label').textContent = '% Cobertura General';
document.getElementById('kpi-cobertura-desc').textContent =
    'Ratio promedio LOGS vs LINK';

document.getElementById('kpi-alerts-desc').textContent =
    'Contratos fuera del margen óptimo (90% - 105%)';

            if (alertCount > 0) {
                alertsKpiCard.style.borderColor = 'var(--accent)';
                alertsKpiVal.style.color = 'var(--danger)';
            } else {
                alertsKpiCard.style.borderColor = 'var(--border)';
                alertsKpiVal.style.color = 'var(--success)';
            }
        }

       function exportCSV() {
    const isCampaignView = currentTab === 'campana';
    const isMonthlyView = currentTab === 'evolutivo';

    if (isMonthlyView) {
        alert('El CSV corresponde al análisis de noviembre; el evolutivo mensual no se exporta desde este botón.');
        return;
    }

    const contractSelect = document.getElementById('contract-filter');
    const campaignSelect = document.getElementById('campaign-filter');

    const contractName =
        contractSelect.value === 'all'
            ? 'Todos los contratos'
            : contractSelect.selectedOptions[0].textContent;

    const campaignName = isCampaignView
        ? (campaignSelect.value === 'all'
            ? 'Todas las campañas'
            : campaignSelect.selectedOptions[0].textContent)
        : '';

    const headers = isCampaignView
        ? ['Contrato', 'Campaña', 'LINK con GCLID', 'LOGS', 'Ratio Cobertura']
        : ['Contrato', 'LINK con GCLID', 'LOGS', 'Ratio Cobertura'];

    const csvCell = value =>
        '"' + String(value ?? '').replace(/"/g, '""') + '"';

    const metadata = [
        ['Pestaña', isCampaignView ? 'Desglose por Campaña' : 'Vista General'],
        ['Periodo', 'Noviembre 2026'],
        ['Fecha de corte', '23/11/2026'],
        ['Filtro de contrato', contractName]
    ];

    if (isCampaignView) {
        metadata.push(['Filtro de campaña', campaignName]);
    }

    const lines = [
        ...metadata.map(row => row.map(csvCell).join(';')),
        '',
        headers.map(csvCell).join(';'),
        ...currentFilteredData.map(item => {
            const values = isCampaignView
                ? [item.contrato, item.campana, item.gclid, item.logs, item.ratio]
                : [item.contrato, item.gclid, item.logs, item.ratio];

            return values.map(csvCell).join(';');
        })
    ];

    const csvText =
        String.fromCharCode(0xFEFF) +
        lines.join(String.fromCharCode(13, 10));

    const blob = new Blob([csvText], { type: 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');

    link.href = url;
    link.download = isCampaignView
        ? 'Havas_Cobertura_campanas_filtradas.csv'
        : 'Havas_Cobertura_contratos_filtrados.csv';

    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
}


// Datos mensuales: bloque total Contratación Offline CMB/900.
// No participan en las barras, filtros ni exportación CSV del análisis principal.
const monthlyData = [
    {month:'Ene',link:1209,gclid:170,linkNoCE:633,logs:169,gads:175.34,gclidRate:26.9,gadsRate:103.8},
    {month:'Feb',link:2212,gclid:368,linkNoCE:1103,logs:357,gads:393.73,gclidRate:33.4,gadsRate:110.3},
    {month:'Mar',link:2585,gclid:685,linkNoCE:1439,logs:608,gads:634.57,gclidRate:47.6,gadsRate:104.4},
    {month:'Abr',link:2245,gclid:911,linkNoCE:1668,logs:936,gads:814.83,gclidRate:54.6,gadsRate:87.1},
    {month:'May',link:1725,gclid:773,linkNoCE:1328,logs:736,gads:754.86,gclidRate:58.2,gadsRate:102.6},
    {month:'Jun',link:1921,gclid:973,linkNoCE:1556,logs:911,gads:880.98,gclidRate:62.5,gadsRate:96.7},
    {month:'Jul',link:1878,gclid:753,linkNoCE:1234,logs:723,gads:750.37,gclidRate:61.0,gadsRate:103.8},
    {month:'Ago',link:2266,gclid:1121,linkNoCE:1957,logs:965,gads:992.28,gclidRate:57.3,gadsRate:102.8},
    {month:'Sep',link:3043,gclid:1590,linkNoCE:2640,logs:1521,gads:1428.14,gclidRate:60.2,gadsRate:93.9},
    {month:'Oct',link:2801,gclid:1340,linkNoCE:2218,logs:1171,gads:1338.08,gclidRate:60.4,gadsRate:114.3},
    {month:'Nov',link:1756,gclid:843,linkNoCE:1401,logs:796,gads:2786.23,gclidRate:60.2,gadsRate:350.0}
];
function updateMonthlyKPIs() {
    const totalGclid = monthlyData.reduce((sum, item) => sum + item.gclid, 0);
    const totalLogs = monthlyData.reduce((sum, item) => sum + item.logs, 0);
    const coverage = totalGclid ? totalLogs / totalGclid * 100 : 0;

    // Para el KPI de alertas del evolutivo:
    // cuenta meses cuya cobertura LOGS/GCLID está fuera del rango 90–105%.
    const monthlyAlerts = monthlyData.filter(item => {
        const ratio = item.gclid ? item.logs / item.gclid * 100 : 0;
        return ratio < 90 || ratio > 105;
    }).length;

    const numberFormat = new Intl.NumberFormat('es-ES');
    const percentFormat = new Intl.NumberFormat('es-ES', {
        minimumFractionDigits: 1,
        maximumFractionDigits: 1
    });

    document.getElementById('kpi-link').textContent = numberFormat.format(totalGclid);
    document.getElementById('kpi-logs').textContent = numberFormat.format(totalLogs);
    document.getElementById('kpi-cobertura').textContent =
        percentFormat.format(coverage) + '%';
    document.getElementById('kpi-alerts').textContent = numberFormat.format(monthlyAlerts);

    document.getElementById('kpi-link-label').textContent = 'GCLID acumulado';
document.getElementById('kpi-link-desc').textContent =
    `Acumulado enero–noviembre de 2026 · ${monthlyData.length} meses`;

document.getElementById('kpi-logs-label').textContent = 'LOGS acumulados';
document.getElementById('kpi-logs-desc').textContent =
    `Acumulado enero–noviembre de 2026 · ${monthlyData.length} meses`;

document.getElementById('kpi-cobertura-label').textContent = 'Cobertura LOGS / GCLID';
document.getElementById('kpi-cobertura-desc').textContent =
    'LOGS acumulados ÷ GCLID acumulado';

document.getElementById('kpi-alerts-desc').textContent =
    `Meses fuera del rango 90%–105% · ${monthlyData.length} meses analizados`;

}

const monthlyNumber = value =>
    new Intl.NumberFormat('es-ES', {maximumFractionDigits:2}).format(value);

const monthlyPercent = value =>
    new Intl.NumberFormat('es-ES', {
        minimumFractionDigits:1,
        maximumFractionDigits:1
    }).format(value) + '%';

function drawMonthlyLineChart(targetId, series, isPercent=false) {
    const W=680, H=250, L=58, R=16, T=14, B=34;
    const plotW=W-L-R, plotH=H-T-B;
    const values=series.flatMap(item=>item.values);
    const maxValue=isPercent
        ? Math.max(125, Math.ceil(Math.max(...values)/25)*25)
        : Math.ceil(Math.max(...values)/500)*500;

    const ticks=isPercent
        ? Array.from({length:Math.floor(maxValue/25)+1},(_,i)=>i*25)
        : [0,.25,.5,.75,1].map(value=>Math.round(maxValue*value));

    const x=index=>L+index*(plotW/(monthlyData.length-1));
    const y=value=>T+plotH-(value/maxValue)*plotH;

    let svg=`<svg class="monthly-chart" viewBox="0 0 ${W} ${H}"
    role="group" aria-label="Gráfico mensual de LOGS y GAds">`;

    ticks.forEach(value=>{
        svg+=`<line class="monthly-gridline" x1="${L}" y1="${y(value)}" x2="${W-R}" y2="${y(value)}"></line>`;
        svg+=`<text class="monthly-axis" x="${L-8}" y="${y(value)+3}" text-anchor="end">${isPercent?value+'%':monthlyNumber(value)}</text>`;
    });

    monthlyData.forEach((item,index)=>{
        svg+=`<text class="monthly-month" x="${x(index)}" y="${H-10}" text-anchor="middle">${item.month}</text>`;
    });

    series.forEach(item=>{
        const points=item.values.map((value,index)=>`${x(index)},${y(value)}`).join(' ');
        svg+=`<polyline class="monthly-line" points="${points}" stroke="${item.color}"></polyline>`;

        item.values.forEach((value,index)=>{
            const displayValue=isPercent?monthlyPercent(value):monthlyNumber(value);
            svg+=`<circle class="monthly-point"
    tabindex="0"
    role="img"
    aria-label="${monthlyData[index].month}, ${item.label}: ${displayValue}"
    cx="${x(index)}"
    cy="${y(value)}"
    r="4.5"
    fill="${item.color}"
    data-month="${monthlyData[index].month}"
    data-series="${item.label}"
    data-value="${displayValue}">
    <title>${monthlyData[index].month} · ${item.label}: ${displayValue}</title>
</circle>`;
        });
    });

    svg+='</svg>';
    document.getElementById(targetId).innerHTML=svg;
}

function drawMonthlyBars(targetId) {
    const W=680, H=250, L=58, R=16, T=14, B=34;
    const plotW=W-L-R, plotH=H-T-B;
    const maxValue=Math.ceil(
        Math.max(...monthlyData.flatMap(item=>[item.logs,item.gads]))/500
    )*500;
    const ticks=[0,.25,.5,.75,1].map(value=>Math.round(maxValue*value));
    const groupW=plotW/monthlyData.length;
    const barW=Math.min(16,groupW*.24);
    const y=value=>T+plotH-(value/maxValue)*plotH;

    let svg=`<svg class="monthly-chart" viewBox="0 0 ${W} ${H}" role="img">`;

    ticks.forEach(value=>{
        svg+=`<line class="monthly-gridline" x1="${L}" y1="${y(value)}" x2="${W-R}" y2="${y(value)}"></line>`;
        svg+=`<text class="monthly-axis" x="${L-8}" y="${y(value)+3}" text-anchor="end">${monthlyNumber(value)}</text>`;
    });

    monthlyData.forEach((item,index)=>{
        const center=L+groupW*(index+.5);
        const logsHeight=plotH*item.logs/maxValue;
        const gadsHeight=plotH*item.gads/maxValue;

        svg+=`<text class="monthly-month" x="${center}" y="${H-10}" text-anchor="middle">${item.month}</text>`;

        svg+=`<rect class="monthly-bar"
    tabindex="0"
    role="img"
    aria-label="${item.month}, LOGS: ${monthlyNumber(item.logs)}"
    x="${center-barW-1}"
    y="${y(item.logs)}"
    width="${barW}"
    height="${logsHeight}"
    rx="3"
    fill="#e31b23"
    data-month="${item.month}"
    data-series="LOGS"
    data-value="${monthlyNumber(item.logs)}">
    <title>${item.month} · LOGS: ${monthlyNumber(item.logs)}</title>
</rect>`;

        svg+=`<rect class="monthly-bar"
    tabindex="0"
    role="img"
    aria-label="${item.month}, GAds: ${monthlyNumber(item.gads)}"
    x="${center+1}"
    y="${y(item.gads)}"
    width="${barW}"
    height="${gadsHeight}"
    rx="3"
    fill="#3672bd"
    data-month="${item.month}"
    data-series="GAds"
    data-value="${monthlyNumber(item.gads)}">
    <title>${item.month} · GAds: ${monthlyNumber(item.gads)}</title>
</rect>`;
    });

    svg+='</svg>';
    document.getElementById(targetId).innerHTML=svg;
}

function showMonthlyTooltip(event, element) {
    const tooltip=document.getElementById('monthly-tooltip');
    tooltip.innerHTML=
        `<strong>${element.dataset.month}</strong>`+
        `${element.dataset.series}: ${element.dataset.value}`;
    tooltip.style.display='block';
    moveMonthlyTooltip(event);
}

function moveMonthlyTooltip(event) {
    const tooltip=document.getElementById('monthly-tooltip');
    if(tooltip.style.display!=='block') return;

    let left=event.clientX+14;
    let top=event.clientY+14;
    const bounds=tooltip.getBoundingClientRect();

    if(left+bounds.width>window.innerWidth-8) left=event.clientX-bounds.width-14;
    if(top+bounds.height>window.innerHeight-8) top=event.clientY-bounds.height-14;

    tooltip.style.left=Math.max(8,left)+'px';
    tooltip.style.top=Math.max(8,top)+'px';
}

function hideMonthlyTooltip() {
    document.getElementById('monthly-tooltip').style.display='none';
}

function renderMonthlyCharts() {
    drawMonthlyLineChart('monthly-link-chart',[
        {label:'LINK total',values:monthlyData.map(item=>item.link),color:'#e31b23'},
        {label:'LINK con GCLID',values:monthlyData.map(item=>item.gclid),color:'#3672bd'}
    ]);

    drawMonthlyLineChart('monthly-gclid-chart',[
        {label:'Cobertura GCLID',values:monthlyData.map(item=>item.gclidRate),color:'#e31b23'}
    ],true);

    drawMonthlyBars('monthly-logs-chart');

    drawMonthlyLineChart('monthly-gads-chart',[
        {label:'Cobertura GAds vs LOGS',values:monthlyData.map(item=>item.gadsRate),color:'#e31b23'}
    ],true);
}

document.addEventListener('pointerover',event=>{
    const point=event.target.closest('[data-series]');
    if(point) showMonthlyTooltip(event,point);
});

document.addEventListener('pointermove',moveMonthlyTooltip);

document.addEventListener('pointerout',event=>{
    if(event.target.closest('[data-series]')) hideMonthlyTooltip();
});

document.addEventListener('focusin',event=>{
    const point=event.target.closest('[data-series]');
    if(!point) return;

    const bounds=point.getBoundingClientRect();
    showMonthlyTooltip(
        {clientX:bounds.left+bounds.width/2,clientY:bounds.top},
        point
    );
});

document.addEventListener('focusout',event=>{
    if(event.target.closest('[data-series]')) hideMonthlyTooltip();
});

renderMonthlyCharts();


        // Se inyectarán los arrays dataResultados y dataCampanas arriba
        document.getElementById('contract-filter').addEventListener('change', () => {
    updateCampaignOptions();
    applyFilters();
});

document.getElementById('campaign-filter').addEventListener(
    'change',
    applyFilters
);

initFilters();
applyFilters();

    </script>
</body>
</html>
"""

def limpiar_valores_numericos(val):
    """Limpia strings con %, comas, espacios y convierte a número."""
    if pd.isna(val):
        return 0
    if isinstance(val, (int, float)):
        return val
    s_val = str(val).replace('%', '').replace(' ', '').replace(',', '.').strip()
    try:
        return float(s_val) if '.' in s_val else int(s_val)
    except ValueError:
        return 0

def detectar_columnas_inteligente(df, es_campana=False):
    """Detecta las columnas correctas buscando palabras clave de forma flexible."""
    columnas_originales = df.columns.tolist()
    columnas_limpias = [str(c).strip().lower() for c in columnas_originales]
    
    mapa_columnas = {}
    
    # 1. Identificar columna Contrato (primera columna siempre)
    mapa_columnas["Contrato"] = columnas_originales[0]
    
    # 2. Si es la hoja de campaña, la campaña es la segunda columna
    if es_campana and len(columnas_originales) > 1:
        mapa_columnas["Campana"] = columnas_originales[1]
    
    # 3. Buscar GCLID
    for orig, limpia in zip(columnas_originales, columnas_limpias):
        if "gclid" in limpia and "%" not in limpia and "cobertura" not in limpia:
            mapa_columnas["GCLID"] = orig
            break
            
    # 4. Buscar LOGS
    for orig, limpia in zip(columnas_originales, columnas_limpias):
        if "logs" in limpia and "%" not in limpia and "cobertura" not in limpia:
            mapa_columnas["LOGS"] = orig
            break
            
    # 5. Buscar Cobertura/Ratio
    for orig, limpia in zip(columnas_originales, columnas_limpias):
        if "cobertura" in limpia or "ratio" in limpia or "%" in limpia:
            if "gclid" not in limpia:
                mapa_columnas["Ratio"] = orig
                break
                
    # Respaldos manuales por si falla la búsqueda flexible
    if "GCLID" not in mapa_columnas:
        mapa_columnas["GCLID"] = next((c for c in columnas_originales if "gclid" in str(c).lower()), None)
    if "LOGS" not in mapa_columnas:
         mapa_columnas["LOGS"] = next((c for c in columnas_originales if "logs" in str(c).lower()), None)
    if "Ratio" not in mapa_columnas:
         mapa_columnas["Ratio"] = next((c for c in columnas_originales if "%" in str(c) or "cobertura" in str(c).lower()), None)

    return mapa_columnas

def _normalizar_cabecera(valor):
    import unicodedata

    texto = str(valor).strip().casefold()
    return "".join(
        caracter
        for caracter in unicodedata.normalize("NFKD", texto)
        if not unicodedata.combining(caracter)
    )


def _leer_tabla_mensual(ruta, hoja, mes, es_campana=False):
    df = pd.read_excel(ruta, sheet_name=hoja)
    df.columns = df.columns.astype(str).str.strip()

    if len(df.columns) < (2 if es_campana else 1):
        raise ValueError(f"La hoja '{hoja}' de {ruta} no tiene columnas suficientes.")

    # En las hojas de campaña: primera columna = acción; segunda = campaña.
    # En Resultados: primera columna = acción.
    action_col = df.columns[0]
    campaign_col = df.columns[1] if es_campana else None

    gclid_col = next(
        (
            col for col in df.columns
            if "gclid" in _normalizar_cabecera(col)
            and "%" not in str(col)
            and "cobertura" not in _normalizar_cabecera(col)
        ),
        None,
    )
    logs_col = next(
        (
            col for col in df.columns
            if "logs" in _normalizar_cabecera(col)
            and "%" not in str(col)
            and "cobertura" not in _normalizar_cabecera(col)
        ),
        None,
    )

    if gclid_col is None or logs_col is None:
        raise ValueError(
            f"No se identificaron las columnas GCLID y LOGS en '{hoja}' "
            f"({os.path.basename(ruta)}). Columnas: {list(df.columns)}"
        )

    renombres = {
        action_col: "Contrato",
        gclid_col: "GCLID",
        logs_col: "LOGS",
    }
    if es_campana:
        renombres[campaign_col] = "Campana"

    df = df.rename(columns=renombres)

    columnas = ["Contrato", "GCLID", "LOGS"]
    if es_campana:
        columnas.insert(1, "Campana")

    df = df[columnas].copy()
    df["Contrato"] = df["Contrato"].astype("string").str.strip()

    if es_campana:
        df["Campana"] = df["Campana"].astype("string").str.strip()
        df = df[df["Campana"].notna() & df["Campana"].ne("")]
        # Excluye filas como “Total Contrato…”, que resumen las campañas.
        df = df[
            ~df["Campana"].str.contains(
                r"^\s*total\b", case=False, na=False, regex=True
            )
        ]

    df = df[df["Contrato"].notna() & df["Contrato"].ne("")]
    df = df[
        ~df["Contrato"].str.contains(
            r"\b(total general|total)\b", case=False, na=False, regex=True
        )
    ]

    df["GCLID"] = df["GCLID"].apply(limpiar_valores_numericos).astype(int)
    df["LOGS"] = df["LOGS"].apply(limpiar_valores_numericos).astype(int)
    df["Ratio"] = df.apply(
        lambda fila: round(fila["LOGS"] / fila["GCLID"] * 100, 1)
        if fila["GCLID"] > 0 else 0.0,
        axis=1,
    )
    df["month"] = mes
    return df


def procesar_datos():
    print("🚀 Procesando agregados de noviembre y diciembre...")

    resultados = []
    campanas = []

    for mes, ruta in FUENTES_MENSUALES.items():
        if not os.path.exists(ruta):
            raise FileNotFoundError(f"No se encuentra el informe de {mes}: {ruta}")

        print(f"📖 Leyendo informe {mes}: {os.path.basename(ruta)}")

        resultados.append(
            _leer_tabla_mensual(ruta, "Resultados", mes, es_campana=False)
        )
        campanas.append(
            _leer_tabla_mensual(
                ruta, "Resultados (Por campaña)", mes, es_campana=True
            )
        )

    df_res_clean = pd.concat(resultados, ignore_index=True)
    df_camp_clean = pd.concat(campanas, ignore_index=True)

    return df_res_clean, df_camp_clean

def crear_datos_evolutivo():
    """Serie histórica ene-oct y valores de noviembre/diciembre desde sus informes."""
    historico = [
        {"month": "Ene", "link": 1209, "gclid": 170, "linkNoCE": 633, "logs": 169, "gads": 175.34},
        {"month": "Feb", "link": 2212, "gclid": 368, "linkNoCE": 1103, "logs": 357, "gads": 393.73},
        {"month": "Mar", "link": 2585, "gclid": 685, "linkNoCE": 1439, "logs": 608, "gads": 634.57},
        {"month": "Abr", "link": 2245, "gclid": 911, "linkNoCE": 1668, "logs": 936, "gads": 814.83},
        {"month": "May", "link": 1725, "gclid": 773, "linkNoCE": 1328, "logs": 736, "gads": 754.86},
        {"month": "Jun", "link": 1921, "gclid": 973, "linkNoCE": 1556, "logs": 911, "gads": 880.98},
        {"month": "Jul", "link": 1878, "gclid": 753, "linkNoCE": 1234, "logs": 723, "gads": 750.37},
        {"month": "Ago", "link": 2266, "gclid": 1121, "linkNoCE": 1957, "logs": 965, "gads": 992.28},
        {"month": "Sep", "link": 3043, "gclid": 1590, "linkNoCE": 2640, "logs": 1521, "gads": 1428.14},
        {"month": "Oct", "link": 2801, "gclid": 1340, "linkNoCE": 2218, "logs": 1171, "gads": 1338.08},
    ]

    meses_archivo = {
        "2026-11": "Nov",
        "2026-12": "Dic",
    }

    def encontrar_columna(columnas, predicado, descripcion, archivo):
        encontrada = next(
            (col for col in columnas if predicado(_normalizar_cabecera(col))),
            None
        )
        if encontrada is None:
            raise ValueError(
                f"No se encontró la columna de {descripcion} en "
                f"{os.path.basename(archivo)}. Columnas: {list(columnas)}"
            )
        return encontrada

    def sumar_columna(df, columna, etiqueta_columna):
        # Excluye filas agregadas para no sumar los totales junto a sus detalles.
        primera = df.iloc[:, 0].astype("string").fillna("").str.strip()
        es_total_general = primera.str.casefold().isin(
            {"total general", "total", "total conversiones"}
        )

        if es_total_general.any():
            valores = df.loc[es_total_general, columna].head(1)
        else:
            es_total = primera.str.contains(
                r"\btotal\b|\bgeneral\b",
                case=False,
                na=False,
                regex=True
            )
            valores = df.loc[~es_total, columna]

        numeros = valores.map(limpiar_valores_numericos)
        return float(numeros.sum())

    datos = historico.copy()

    for mes, nombre_corto in meses_archivo.items():
        ruta = FUENTES_MENSUALES[mes]
        df = pd.read_excel(ruta, sheet_name="Resultados")
        df.columns = df.columns.astype(str).str.strip()

        link_col = encontrar_columna(
            df.columns,
            lambda h: "total conversiones link" in h
            and "sin ce" not in h
            and "gclid" not in h,
            "LINK total",
            ruta
        )

        link_no_ce_col = encontrar_columna(
            df.columns,
            lambda h: "total conversiones link sin ce" in h,
            "LINK sin CE",
            ruta
        )

        gclid_col = encontrar_columna(
            df.columns,
            lambda h: "gclid" in h
            and "%" not in h
            and "cobertura" not in h,
            "LINK con GCLID",
            ruta
        )

        logs_col = encontrar_columna(
            df.columns,
            lambda h: "logs" in h
            and "%" not in h
            and "cobertura" not in h,
            "LOGS",
            ruta
        )

        # Se utiliza “Todas las conversiones”, no “por momento de conversión”.
        gads_col = encontrar_columna(
            df.columns,
            lambda h: "gads" in h
            and "todas las conversiones" in h
            and "por momento" not in h,
            "Google Ads · Todas las conversiones",
            ruta
        )

        datos.append({
            "month": nombre_corto,
            "link": sumar_columna(df, link_col, "LINK total"),
            "linkNoCE": sumar_columna(df, link_no_ce_col, "LINK sin CE"),
            "gclid": sumar_columna(df, gclid_col, "LINK con GCLID"),
            "logs": sumar_columna(df, logs_col, "LOGS"),
            "gads": sumar_columna(df, gads_col, "Google Ads"),
        })

    return datos


def exportar_excel_visual(df_res, df_camp):
    print(f"🎨 Generando Excel visual y estilizado en '{EXCEL_SALIDA}'...")
    with pd.ExcelWriter(EXCEL_SALIDA, engine='openpyxl') as writer:
        df_res.to_excel(writer, sheet_name="Resultados", index=False)
        df_camp.to_excel(writer, sheet_name="Resultados por Campaña", index=False)
        
        workbook = writer.book
        
        # Fuentes corporativas
        font_header = Font(name="Segoe UI", size=11, bold=True, color=COLOR_WHITE)
        font_data = Font(name="Segoe UI", size=10)
        font_bold = Font(name="Segoe UI", size=10, bold=True)
        
        fill_header = PatternFill(start_color=COLOR_HAVAS_BLACK, end_color=COLOR_HAVAS_BLACK, fill_type="solid")
        fill_zebra = PatternFill(start_color=COLOR_LIGHT_BG, end_color=COLOR_LIGHT_BG, fill_type="solid")
        fill_accent = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid") # Rojo sutil
        
        thin_border = Border(
            left=Side(style='thin', color="E2E8F0"),
            right=Side(style='thin', color="E2E8F0"),
            top=Side(style='thin', color="E2E8F0"),
            bottom=Side(style='thin', color="E2E8F0")
        )
        
        for sheet_name in workbook.sheetnames:
            ws = workbook[sheet_name]
            ws.views.sheetView[0].showGridLines = True
            
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=1, column=col_idx)
                cell.font = font_header
                cell.fill = fill_header
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = thin_border
            
            for row_idx in range(2, ws.max_row + 1):
                is_even = row_idx % 2 == 0
                for col_idx in range(1, ws.max_column + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    cell.font = font_data
                    cell.border = thin_border
                    
                    if is_even:
                        cell.fill = fill_zebra
                    
                    col_name = ws.cell(row=1, column=col_idx).value
                    if col_name in ["GCLID", "LOGS"]:
                        cell.number_format = '#,##0'
                        cell.alignment = Alignment(horizontal="right")
                    elif col_name == "Ratio":
                        cell.number_format = '0.0"%"'
                        cell.alignment = Alignment(horizontal="right")
                        cell.font = font_bold
                        cell.fill = fill_accent
                    else:
                        cell.alignment = Alignment(horizontal="left")
            
            for col in ws.columns:
                max_len = max(len(str(cell.value or '')) for cell in col)
                col_letter = get_column_letter(col[0].column)
                ws.column_dimensions[col_letter].width = max(max_len + 3, 12)
                
    print("✔️ Archivo Excel visual generado.")

DATA_DIR = os.path.join(BASE_DIR, "data")
ARENA_FILE = os.path.join(DATA_DIR, "Arena_noviembre_2026.xlsx")
LOGS_FILE = os.path.join(DATA_DIR, "logs_noviembre_2026.xlsx")


def normalizar_id(value):
    if pd.isna(value):
        return ""
    value = str(value).strip().strip('"').strip("'")
    if value.casefold() in {"", "nan", "none", "nat", "<na>"}:
        return ""
    return value.removesuffix(".0").casefold()


def _parsear_fecha_fuente(valor):
    """Interpreta fechas ISO y fechas LOGS en formato estadounidense."""
    if pd.isna(valor):
        return pd.NaT

    texto = str(valor).strip()
    formatos = (
        "%Y-%m-%d",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%dT%H:%M:%S",
        "%m/%d/%y %H:%M",
        "%m/%d/%y",
        "%m/%d/%Y %H:%M",
        "%m/%d/%Y",
    )

    for formato in formatos:
        fecha = pd.to_datetime(texto, format=formato, errors="coerce")
        if not pd.isna(fecha):
            return fecha

    return pd.NaT


def crear_datos_diarios():
    """Combina el resumen diario de Arena y el detalle de conversiones LOGS."""
    fuentes = {
        "2026-11": {
            "arena": os.path.join(DATA_DIR, "Arena_noviembre_2026.xlsx"),
            "logs": os.path.join(DATA_DIR, "logs_noviembre_2026.xlsx"),
        },
        "2026-12": {
            "arena": os.path.join(DATA_DIR, "Arena_diciembre_2026.xlsx"),
            "logs": os.path.join(DATA_DIR, "logs_diciembre_2026.xlsx"),
        },
    }

    daily = []
    detalle_diario = []
    alertas_logs = [] 

    for mes, archivos in fuentes.items():
        for ruta in archivos.values():
            if not os.path.exists(ruta):
                raise FileNotFoundError(f"No se encuentra: {ruta}")

        # El libro de diciembre conserva este nombre de hoja, aunque contenga
        # registros de diciembre. El periodo se determina por DateSale.
        arena = pd.read_excel(
            archivos["arena"],
            sheet_name="Arena_noviembre_2026",
            dtype="string",
        )
        logs = pd.read_excel(
            archivos["logs"],
            sheet_name="logs",
            dtype="string",
        )

        arena.columns = arena.columns.astype(str).str.strip()
        logs.columns = logs.columns.astype(str).str.strip()

        required_arena = {"sale", "DateSale", "IdSale", "IdLead"}
        required_logs = {"IdWs", "ActivityId"}

        faltan_arena = required_arena - set(arena.columns)
        faltan_logs = required_logs - set(logs.columns)

        if faltan_arena:
            raise ValueError(f"Faltan columnas en Arena ({mes}): {faltan_arena}")
        if faltan_logs:
            raise ValueError(f"Faltan columnas en LOGS ({mes}): {faltan_logs}")

        def buscar_columna(nombre):
            return next(
                (
                    col for col in logs.columns
                    if str(col).strip().casefold() == nombre.casefold()
                ),
                None,
            )

        type_col = buscar_columna("Tipo de Conversion")
        upload_col = buscar_columna("UploadDate")
        campaign_col = buscar_columna("Campaign")

        if type_col is None or upload_col is None or campaign_col is None:
            raise ValueError(
                f"En LOGS de {mes} se necesita Tipo de Conversion, "
                f"UploadDate y Campaign. Columnas: {list(logs.columns)}"
            )

        # Arena: el mes se determina por DateSale, no por el nombre de la hoja.
        arena["sale_date"] = arena["DateSale"].map(_parsear_fecha_fuente)
        arena["sale_flag"] = (
            arena["sale"]
            .fillna("")
            .astype("string")
            .str.strip()
            .str.casefold()
            .str.replace("í", "i", regex=False)
            .eq("si")
        )
        arena["sale_id"] = arena["IdSale"].map(normalizar_id)
        arena["lead_key"] = arena["IdLead"].map(normalizar_id)

        ventas = arena.loc[
            arena["sale_flag"]
            & arena["sale_date"].notna()
            & arena["sale_date"].dt.strftime("%Y-%m").eq(mes)
            & arena["sale_id"].ne("")
        ].copy()

        ventas["date"] = ventas["sale_date"].dt.strftime("%Y-%m-%d")
        ventas = ventas.drop_duplicates(subset=["sale_id"])

        # LOGS: interpretar UploadDate; 12/1/26 significa 1 de diciembre.
        logs["log_date"] = logs[upload_col].map(_parsear_fecha_fuente)
        logs["upload_day"] = logs["log_date"].dt.strftime("%Y-%m-%d")

        # Recuento de todas las filas LOGS recibidas por UploadDate,
        # incluidos los registros Offline.
        recuento_logs_upload = (
            logs.loc[
                logs["log_date"].notna()
                & logs["log_date"].dt.strftime("%Y-%m").eq(mes)
            ]
            .groupby("upload_day")
            .size()
            .to_dict()
        )

        logs["lead_key"] = logs["IdWs"].map(normalizar_id)
        logs["activity_key"] = (
            logs["ActivityId"].fillna("").astype("string").str.strip()
        )
        logs["conversion_type"] = (
            logs[type_col].fillna("").astype("string").str.strip()
        )
        logs["campaign_value"] = (
            logs[campaign_col].fillna("").astype("string").str.strip()
        )

        # Completa tipos vacíos solo cuando ActivityId tiene un tipo único
        # dentro del mismo archivo/mes. No se cruzan tipos entre meses.
        tipos_por_activity = (
            logs.loc[
                logs["activity_key"].ne("")
                & logs["conversion_type"].ne(""),
                ["activity_key", "conversion_type"],
            ]
            .drop_duplicates()
            .groupby("activity_key")["conversion_type"]
            .agg(lambda valores: sorted(set(valores)))
            .to_dict()
        )
        tipos_unicos = {
            activity_id: tipos[0]
            for activity_id, tipos in tipos_por_activity.items()
            if len(tipos) == 1
        }
        logs["conversion_type"] = logs["conversion_type"].where(
            logs["conversion_type"].ne(""),
            logs["activity_key"].map(tipos_unicos).fillna(""),
        )
                # En estos archivos, "Offline" aparece en Tipo de Conversion,
        # no en la columna Log (que puede contener valores como "OK").
        logs["is_offline"] = (
            logs["conversion_type"]
            .fillna("")
            .astype("string")
            .str.contains("offline", case=False, na=False)
        )

        # Se compara contra las ventas válidas de Arena del mismo mes.
        # Así no se alerta a un IdWs que sí haya contratado, aunque la fecha
        # de UploadDate de LOGS y la fecha DateSale no coincidan.
        leads_con_venta = set(
            ventas.loc[ventas["lead_key"].ne(""), "lead_key"]
        )

        logs["log_day"] = logs["log_date"].dt.strftime("%Y-%m-%d")

        intentos_offline = logs.loc[
            logs["log_date"].notna()
            & logs["log_date"].dt.strftime("%Y-%m").eq(mes)
            & logs["lead_key"].ne("")
            & logs["is_offline"]
        ].copy()

        recuentos_offline = (
            intentos_offline
            .groupby(["log_day", "lead_key"], as_index=False)
            .agg(
                idWs=("IdWs", "first"),
                offlineRows=("IdWs", "size")
            )
        )

        anomalos = recuentos_offline.loc[
            (recuentos_offline["offlineRows"] >= 2)
            & ~recuentos_offline["lead_key"].isin(leads_con_venta)
        ]

        for fecha, grupo in anomalos.groupby("log_day"):
            alertas_logs.append({
                "date": fecha,
                "month": mes,
                "day": fecha[8:10],
                "affectedIds": [
                    {
                        "idWs": str(fila["idWs"]).strip(),
                        "offlineRows": int(fila["offlineRows"]),
                    }
                    for _, fila in grupo.sort_values(
                        "offlineRows", ascending=False
                    ).iterrows()
                ],
            })

        # Resumen diario de Arena, con actividades LOGS asociadas por IdLead/IdWs.
        for fecha, ventas_dia in ventas.groupby("date"):
            lead_keys = set(
                ventas_dia.loc[
                    ventas_dia["lead_key"].ne(""), "lead_key"
                ]
            )

            logs_asociados = logs.loc[
                logs["lead_key"].isin(lead_keys)
            ].copy()

                        # El detalle diario se asigna por DateSale de Arena.
            # Se deduplica exactamente como el KPI de actividades únicas:
            # una fila por IdWs/lead y ActivityId.
            actividades_detalle = (
                logs_asociados.loc[
                    logs_asociados["activity_key"].ne("")
                ]
                .sort_values("log_date", na_position="last")
                .drop_duplicates(
                    subset=["lead_key", "activity_key"],
                    keep="first"
                )
            )

            for _, evento in actividades_detalle.iterrows():
                fecha_log = evento["log_date"]
                fecha_log_texto = (
                    fecha_log.strftime("%Y-%m-%d")
                    if pd.notna(fecha_log)
                    else fecha
                )

                detalle_diario.append({
                    "date": fecha_log_texto,
                    "saleDate": fecha,
                    "month": mes,
                    "day": fecha[8:10],
                    "idWs": str(evento["IdWs"]).strip(),
                    "campaign": str(evento["campaign_value"]).strip(),
                    "conversionType": str(evento["conversion_type"]).strip(),
                })

            actividades = (
                logs_asociados.loc[logs_asociados["activity_key"].ne("")]
                .drop_duplicates(subset=["lead_key", "activity_key"])
            )

            numero_actividades = int(len(actividades))
            numero_filas_logs = int(len(logs_asociados))

            ratio_filas_actividad = (
                round(numero_filas_logs / numero_actividades, 2)
                if numero_actividades > 0
                else None
            )

            daily.append({
                "date": fecha,
                "month": mes,
                "day": fecha[8:10],
                "sales": int(ventas_dia["sale_id"].nunique()),
                "uniqueActivities": numero_actividades,
                "logRows": numero_filas_logs,
                "logsPerActivity": ratio_filas_actividad,
                "reviewLogsVolume": (
                    ratio_filas_actividad is not None
                    and ratio_filas_actividad >= 1.5
                ),
            })
                    # Añade el recuento LOGS a las fechas existentes.
        fechas_diarias_mes = {
            fila["date"]: fila
            for fila in daily
            if fila["month"] == mes
        }

        for fecha, numero_logs in recuento_logs_upload.items():
            if fecha in fechas_diarias_mes:
                fechas_diarias_mes[fecha]["logsUploaded"] = int(numero_logs)
            else:
                # Incluye fechas LOGS aunque no haya ventas de Arena ese día.
                daily.append({
                    "date": fecha,
                    "month": mes,
                    "day": fecha[8:10],
                    "sales": 0,
                    "uniqueActivities": 0,
                    "logRows": 0,
                    "logsPerActivity": None,
                    "reviewLogsVolume": False,
                    "logsUploaded": int(numero_logs),
                })

        # Las fechas que solo aparecen en Arena tendrán cero filas LOGS cargadas.
        for fila in daily:
            if fila["month"] == mes:
                fila.setdefault("logsUploaded", 0)


    daily.sort(key=lambda fila: fila["date"])
    detalle_diario.sort(
        key=lambda fila: (
            fila["date"],
            fila["idWs"],
            fila["campaign"],
            fila["conversionType"],
        )
    )

    available_months = [
        mes for mes in ("2026-11", "2026-12")
        if any(fila["month"] == mes for fila in daily + detalle_diario)
    ]

    alertas_logs.sort(key=lambda fila: (fila["date"], fila["day"]))
    return daily, available_months, detalle_diario, alertas_logs



def actualizar_dashboard(df_res, df_camp):
    print("🌐 Generando el dashboard con los datos procesados...")
    print("Plantilla:", os.path.abspath(PLANTILLA_HTML))

    datos_diarios, meses_diarios, detalle_diario, alertas_logs = crear_datos_diarios()

    acciones = [
        {
            "action": str(row["Contrato"]),
            "gclid": int(row["GCLID"]),
            "logs": int(row["LOGS"]),
            "month": str(row["month"]),
        }
        for _, row in df_res.iterrows()
    ]

    campanas = [
        {
            "action": str(row["Contrato"]),
            "campaign": str(row["Campana"]),
            "gclid": int(row["GCLID"]),
            "logs": int(row["LOGS"]),
            "month": str(row["month"]),
        }
        for _, row in df_camp.iterrows()
    ]

    with open(PLANTILLA_HTML, "r", encoding="utf-8") as archivo:
        html = archivo.read()

    datos_evolutivo = crear_datos_evolutivo()

    reemplazos = {
        "__DATA_RESULTADOS__": json.dumps(acciones, ensure_ascii=False),
        "__DATA_CAMPANAS__": json.dumps(campanas, ensure_ascii=False),
        "__DATA_DIARIA__": json.dumps(datos_diarios, ensure_ascii=False),
        "__MESES_DIARIOS__": json.dumps(meses_diarios, ensure_ascii=False),
        "__DETALLE_DIARIO__": json.dumps(detalle_diario, ensure_ascii=False),
        "__DATA_EVOLUTIVO__": json.dumps(datos_evolutivo, ensure_ascii=False),
        "__ALERTAS_LOGS__": json.dumps(alertas_logs, ensure_ascii=False),
    }

    for marcador, datos in reemplazos.items():
        if marcador not in html:
            raise ValueError(
                f"No se encuentra {marcador} en: {PLANTILLA_HTML}"
            )
        html = html.replace(marcador, datos)

    with open(DASHBOARD_SALIDA, "w", encoding="utf-8") as archivo:
        archivo.write(html)

    print(f"✔️ Dashboard generado: {DASHBOARD_SALIDA}")





# =====================================================================
# EJECUCIÓN PRINCIPAL
# =====================================================================

if __name__ == "__main__":
    try:
        df_res, df_camp = procesar_datos()
        exportar_excel_visual(df_res, df_camp)
        actualizar_dashboard(df_res, df_camp)
        print("\n🎉 ¡Proceso finalizado con éxito! Revisa tu carpeta 'Dashboard'.")
    except Exception as e:
        print(f"❌ Ocurrió un error durante la ejecución: {e}")