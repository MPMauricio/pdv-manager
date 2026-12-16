import glob
import json
import os
from datetime import datetime
import pandas as pd

print("📁 BUSCANDO ARCHIVO EXCEL EN LA CARPETA...")
print("=" * 50)

archivos_excel = [
    f for f in (glob.glob("*.xlsx") + glob.glob("*.xls"))
    if not os.path.basename(f).startswith("~$")
]

if not archivos_excel:
    print("❌ Error: No se encontró ningún archivo Excel en esta carpeta.")
    print("👉 Por favor, copia o mueve tu archivo Excel dentro de la carpeta del proyecto.")
    input("\nPresiona ENTER para salir...")
    raise SystemExit(1)

archivos_excel.sort(reverse=True)
filename = archivos_excel[0]
print(f"✅ Archivo encontrado: {filename}")

excel_file = pd.ExcelFile(filename)
datos_consolidados = []
pestanas_a_procesar = [
    "OCSA 01",
    "OCSA 02",
    "OCSA 03",
    "OCSA 04",
    "OCSA 05",
    "OCSA 07",
    "OCSA 08",
    "OCSA 09",
    "OCSA 10",
]

for pestana in pestanas_a_procesar:
    if pestana in excel_file.sheet_names:
        df_p = pd.read_excel(excel_file, sheet_name=pestana, header=None)
        df_procesado = df_p.iloc[6:].copy()
        df_procesado.reset_index(drop=True, inplace=True)
        df_procesado = df_procesado.iloc[:, :6]
        df_procesado["Ruta"] = pestana
        datos_consolidados.append(df_procesado)

if not datos_consolidados:
    print("❌ No se encontraron datos en las pestañas indicadas.")
    raise SystemExit(1)

df_final = pd.concat(datos_consolidados, ignore_index=True)
encabezados = [
    "Telefono PDV",
    "Nombre PDV",
    "Última Clasificación",
    "Saldo Actual",
    "Promedio Recarga Prox. 48h",
    "Abastecimiento Sugerido Prox. 48 Hrs.",
    "Ruta",
]
df_final.columns = encabezados

for col in df_final.columns:
    df_final[col] = df_final[col].fillna("").astype(str).str.strip()

df_final = df_final[
    (df_final["Telefono PDV"] != "")
    & (df_final["Telefono PDV"].str.lower() != "telefono pdv")
]

print(f"📊 Registros listos: {len(df_final)}")

data_list = df_final.to_dict("records")
output_structure = {
    "last_update": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    "total_records": len(data_list),
    "data": data_list,
}
json_data = json.dumps(output_structure, ensure_ascii=False)

html_template = """<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
    <title>PDV Manager - Por Ruta</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; background: #eef2f6; color: #1e293b; }

        .header {
            background: linear-gradient(135deg, #1e3a5f 0%, #2b4c7e 100%);
            color: white;
            padding: 15px;
            position: sticky;
            top: 0;
            z-index: 1000;
            box-shadow: 0 2px 10px rgba(30, 58, 95, 0.16);
        }
        .header h1 { font-size: 1.3rem; margin-bottom: 5px; }
        .header .subtitle { font-size: 0.8rem; opacity: 0.92; color: #e2e8f0; }

        .btn {
            padding: 12px 20px;
            border: none;
            border-radius: 10px;
            font-size: 0.95rem;
            cursor: pointer;
            font-weight: 600;
            transition: all 0.2s;
            user-select: none;
        }
        .btn:active { transform: scale(0.97); }
        .btn-route {
            background: #2b4c7e;
            color: white;
            width: 100%;
            margin-bottom: 10px;
            padding: 15px;
            font-size: 1rem;
            text-align: center;
        }
        .btn-route.active {
            background: #162d4d;
            box-shadow: 0 4px 12px rgba(22, 45, 77, 0.28);
            transform: scale(1.01);
        }

        .step-indicator {
            background: white;
            padding: 15px;
            margin: 10px;
            border-radius: 12px;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
        }
        .step {
            display: flex;
            align-items: center;
            margin-bottom: 15px;
            padding: 10px;
            background: #f8fafc;
            border-radius: 8px;
            border-left: 4px solid #cbd5e1;
        }
        .step.active { border-left-color: #2b4c7e; background: #e2e9f2; }
        .step.completed { border-left-color: #28a745; background: #dcfce7; }
        .step-number {
            width: 30px;
            height: 30px;
            border-radius: 50%;
            background: #94a3b8;
            color: white;
            display: flex;
            align-items: center;
            justify-content: center;
            font-weight: bold;
            margin-right: 10px;
        }
        .step.active .step-number { background: #2b4c7e; }
        .step.completed .step-number { background: #28a745; }
        .step-label { font-weight: 600; color: #1e293b; }

        .route-section {
            background: white;
            padding: 15px;
            margin: 10px;
            border-radius: 12px;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
        }
        .section-title {
            font-size: 1rem;
            font-weight: bold;
            margin-bottom: 15px;
            color: #1e293b;
        }
        .routes-grid { display: grid; grid-template-columns: 1fr; gap: 10px; }

        .alert-section {
            background: white;
            padding: 15px;
            margin: 10px;
            border-radius: 12px;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
            display: none;
        }
        .alert-section.show { display: block; }
        .alert-buttons { display: grid; grid-template-columns: 1fr; gap: 10px; }

        .alert-btn {
            padding: 14px 20px;
            border: 3px solid #e2e8f0;
            border-radius: 10px;
            cursor: pointer;
            font-weight: 600;
            font-size: 1rem;
            transition: all 0.2s;
            display: flex;
            align-items: center;
            justify-content: space-between;
            width: 100%;
            user-select: none;
        }
        .alert-btn * { pointer-events: none; }
        .alert-btn:active { transform: scale(0.98); }
        .alert-btn.urge { background: #fff3cd; border-color: #ffc107; color: #856404; }
        .alert-btn.urge.active { background: #ffc107; color: white; }
        .alert-btn.desabastecido { background: #f8d7da; border-color: #dc3545; color: #721c24; }
        .alert-btn.desabastecido.active { background: #dc3545; color: white; }
        .alert-btn.sin-riesgo { background: #d4edda; border-color: #28a745; color: #155724; }
        .alert-btn.sin-riesgo.active { background: #28a745; color: white; }

        .badge-count {
            font-size: 1.3rem;
            font-weight: 800;
            min-width: 40px;
            text-align: right;
        }

        .pin-section {
            background: white;
            padding: 15px;
            margin: 10px;
            border-radius: 12px;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
            display: none;
        }
        .pin-section.show { display: block; }
        .pin-input {
            width: 100%;
            padding: 12px;
            border: 2px solid #cbd5e1;
            border-radius: 8px;
            font-size: 1.1rem;
            text-align: center;
            letter-spacing: 2px;
        }
        .pin-input:focus { outline: none; border-color: #2b4c7e; }

        .results-section {
            background: white;
            margin: 10px;
            border-radius: 12px;
            overflow: hidden;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
            display: none;
        }
        .results-section.show { display: block; }
        .results-header {
            background: linear-gradient(135deg, #1e3a5f 0%, #2b4c7e 100%);
            color: white;
            padding: 15px;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }
        .results-count { font-size: 0.9rem; }
        .results-count strong { font-size: 1.2rem; }

        .table-row {
            padding: 15px;
            border-bottom: 1px solid #e2e8f0;
            transition: background 0.2s;
        }
        .table-row:active { background: #f8fafc; }
        .table-row:last-child { border-bottom: none; }

        .row-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 10px;
        }
        .pdv-name { font-weight: bold; font-size: 1rem; color: #1e293b; }
        .pdv-phone { font-size: 0.85rem; color: #475569; margin-top: 3px; }
        .pdv-pin {
            background: #2b4c7e;
            color: white;
            padding: 2px 8px;
            border-radius: 4px;
            font-size: 0.75rem;
            margin-left: 5px;
        }

        .classification-badge {
            padding: 5px 12px;
            border-radius: 20px;
            font-size: 0.75rem;
            font-weight: bold;
            text-transform: uppercase;
        }
        .classification-badge.desabastecido { background: #f8d7da; color: #721c24; }
        .classification-badge.alerta { background: #fff3cd; color: #856404; }
        .classification-badge.sin-riesgo { background: #d4edda; color: #155724; }

        .row-details {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 10px;
            margin-top: 10px;
        }
        .detail-item {
            background: #f8fafc;
            padding: 10px;
            border-radius: 8px;
        }
        .detail-label { font-size: 0.7rem; color: #475569; margin-bottom: 3px; }
        .detail-value { font-weight: 600; color: #1e293b; font-size: 0.95rem; }
        .detail-value.positive { color: #28a745; }
        .detail-value.warning { color: #ffc107; }
        .detail-value.danger { color: #dc3545; }

        .ruta-badge {
            display: inline-block;
            background: #2b4c7e;
            color: white;
            padding: 4px 10px;
            border-radius: 6px;
            font-size: 0.8rem;
            font-weight: 600;
        }

        .no-results {
            text-align: center;
            padding: 40px;
            color: #475569;
        }
        .no-results-icon { font-size: 3rem; margin-bottom: 15px; }

        .last-update {
            text-align: center;
            padding: 10px;
            background: #f8fafc;
            font-size: 0.8rem;
            color: #475569;
            border-top: 1px solid #e2e8f0;
        }
    </style>
</head>
<body>
    <div class="header">
        <h1>📱 PDV Manager</h1>
        <div class="subtitle">Control por Ruta</div>
    </div>

    <div class="step-indicator">
        <div class="step" id="step1">
            <div class="step-number">1</div>
            <div class="step-label">Selecciona tu Ruta</div>
        </div>
        <div class="step" id="step2">
            <div class="step-number">2</div>
            <div class="step-label">Elige Tipo de Alerta</div>
        </div>
        <div class="step" id="step3">
            <div class="step-number">3</div>
            <div class="step-label">Ver PDVs</div>
        </div>
    </div>

    <div class="route-section" id="routeSection">
        <div class="section-title">🛣️ PASO 1: Selecciona tu Ruta</div>
        <div class="routes-grid" id="routesGrid"></div>
    </div>

    <div class="alert-section" id="alertSection">
        <div class="section-title">⚠️ PASO 2: ¿Qué tipo de PDV necesitas ver?</div>
        <div class="alert-buttons">
            <div class="alert-btn urge" onclick="selectAlert('Alerta', this)">
                <div style="width: 40px;"></div>
                <div style="text-align: center; flex: 1;">
                    ⚠️ ALERTA<br>
                    <small style="font-size: 0.8rem; font-weight: normal;">Urgente - Amarillo</small>
                </div>
                <div class="badge-count" id="count-alerta">0</div>
            </div>
            <div class="alert-btn desabastecido" onclick="selectAlert('Desabastecido', this)">
                <div style="width: 40px;"></div>
                <div style="text-align: center; flex: 1;">
                    🚫 DESABASTECIDO<br>
                    <small style="font-size: 0.8rem; font-weight: normal;">Rojo - Crítico</small>
                </div>
                <div class="badge-count" id="count-desabastecido">0</div>
            </div>
            <div class="alert-btn sin-riesgo" onclick="selectAlert('Sin Riesgo', this)">
                <div style="width: 40px;"></div>
                <div style="text-align: center; flex: 1;">
                    ✅ SIN RIESGO<br>
                    <small style="font-size: 0.8rem; font-weight: normal;">Verde - Estable</small>
                </div>
                <div class="badge-count" id="count-sinriesgo">0</div>
            </div>
        </div>
    </div>

    <div class="pin-section" id="pinSection">
        <div class="section-title">🔍 Opcional: Buscar PDV específico por PIN</div>
        <input type="text" class="pin-input" id="pinInput" placeholder="Ingresa los últimos 4 dígitos" maxlength="4" oninput="searchByPin(this.value)">
        <p style="margin-top: 10px; font-size: 0.85rem; color: #475569; text-align: center;">
            Deja vacío para ver todos los PDVs de la selección
        </p>
    </div>

    <div class="results-section" id="resultsSection">
        <div class="results-header">
            <div>
                <div style="font-size: 0.85rem; opacity: 0.9;">PDVs Encontrados</div>
                <div class="results-count"><strong id="resultsCount">0</strong> registros</div>
            </div>
            <div id="currentRoute" style="font-size: 0.9rem;"></div>
        </div>
        <div id="resultsContent"></div>
    </div>

    <div class="last-update" id="lastUpdate">Última actualización: --</div>

    <script>
        const appData = __JSON_DATA__;
        let allData = appData.data || [];
        let selectedRoute = null;
        let selectedAlert = null;
        let filteredData = [];

        function getItemVal(item, keyNames) {
            for (let k in item) {
                let cleanK = k.trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
                for (let name of keyNames) {
                    let cleanName = name.trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
                    if (cleanK === cleanName) {
                        return (item[k] || '').toString().trim();
                    }
                }
            }
            return '';
        }

        document.addEventListener('DOMContentLoaded', function() {
            if (appData.last_update) {
                document.getElementById('lastUpdate').textContent = 'Última actualización: ' + appData.last_update;
            }
            populateRoutes();
        });

        function populateRoutes() {
            const routesSet = new Set();
            allData.forEach(item => {
                const r = getItemVal(item, ['Ruta', 'Ruta PDV', 'RUTA']);
                if (r) routesSet.add(r);
            });

            const routes = Array.from(routesSet).sort();
            const grid = document.getElementById('routesGrid');

            if (routes.length === 0) {
                grid.innerHTML = '<p style="color: #dc3545; text-align: center;">No se encontraron rutas en los datos</p>';
                return;
            }

            grid.innerHTML = '';
            routes.forEach(route => {
                const btn = document.createElement('div');
                btn.className = 'btn btn-route';
                btn.textContent = route;
                btn.onclick = () => selectRoute(route, btn);
                grid.appendChild(btn);
            });
        }

        function selectRoute(route, btnElement) {
            selectedRoute = route;

            document.querySelectorAll('.btn-route').forEach(b => b.classList.remove('active'));
            btnElement.classList.add('active');

            let cAlerta = 0;
            let cDesabastecido = 0;
            let cSinRiesgo = 0;

            const targetRoute = route.trim().toLowerCase();

            allData.forEach(item => {
                const itemRoute = getItemVal(item, ['Ruta', 'Ruta PDV', 'RUTA']).toLowerCase();
                if (itemRoute === targetRoute) {
                    const clas = getItemVal(item, ['Última Clasificación', 'Ultima Clasificacion', 'Clasificacion', 'Clasificación']).toLowerCase();
                    if (clas.includes('alerta')) cAlerta++;
                    else if (clas.includes('desabastecido')) cDesabastecido++;
                    else if (clas.includes('sin riesgo') || clas.includes('sinriesgo')) cSinRiesgo++;
                }
            });

            document.getElementById('count-alerta').textContent = cAlerta;
            document.getElementById('count-desabastecido').textContent = cDesabastecido;
            document.getElementById('count-sinriesgo').textContent = cSinRiesgo;

            document.getElementById('step1').classList.add('completed');
            document.getElementById('step2').classList.add('active');

            document.getElementById('alertSection').classList.add('show');
            document.getElementById('alertSection').scrollIntoView({ behavior: 'smooth' });
        }

        function selectAlert(alertType, btnElement) {
            selectedAlert = alertType;

            document.querySelectorAll('.alert-btn').forEach(b => b.classList.remove('active'));
            btnElement.classList.add('active');

            document.getElementById('step2').classList.add('completed');
            document.getElementById('step3').classList.add('active');

            document.getElementById('pinSection').classList.add('show');
            document.getElementById('resultsSection').classList.add('show');

            applyFilters();
            document.getElementById('resultsSection').scrollIntoView({ behavior: 'smooth' });
        }

        function applyFilters() {
            if (!selectedRoute || !selectedAlert) return;

            const targetRoute = selectedRoute.trim().toLowerCase();
            const targetAlert = selectedAlert.trim().toLowerCase();

            filteredData = allData.filter(item => {
                const itemRoute = getItemVal(item, ['Ruta', 'Ruta PDV', 'RUTA']).toLowerCase();
                const itemClasificacion = getItemVal(item, ['Última Clasificación', 'Ultima Clasificacion', 'Clasificacion', 'Clasificación']).toLowerCase();

                return itemRoute === targetRoute && itemClasificacion.includes(targetAlert);
            });

            displayResults(filteredData);
        }

        function searchByPin(pin) {
            if (!selectedRoute || !selectedAlert) {
                alert('Primero selecciona ruta y tipo de alerta');
                return;
            }

            if (!pin || pin.length < 4) {
                applyFilters();
                return;
            }

            const pinResults = filteredData.filter(item => {
                const phone = getItemVal(item, ['Telefono PDV', 'Telefono', 'TEL']);
                return phone.endsWith(pin);
            });

            displayResults(pinResults);
        }

        function displayResults(data) {
            const content = document.getElementById('resultsContent');
            const countEl = document.getElementById('resultsCount');
            const routeEl = document.getElementById('currentRoute');

            countEl.textContent = data.length;
            routeEl.textContent = selectedRoute || '';

            if (data.length === 0) {
                content.innerHTML = `
                    <div class="no-results">
                        <div class="no-results-icon">📂</div>
                        <h3>Sin resultados</h3>
                        <p>No hay PDVs que coincidan con los filtros</p>
                    </div>
                `;
                return;
            }

            let html = '';
            data.forEach((item, index) => {
                try {
                    const classification = getItemVal(item, ['Última Clasificación', 'Ultima Clasificacion', 'Clasificacion', 'Clasificación']);
                    const classificationClass = getClassificationClass(classification);
                    const balance = parseFloat(getItemVal(item, ['Saldo Actual', 'Saldo'])) || 0;
                    const balanceClass = getBalanceClass(balance, classification);
                    const promedio = parseFloat(getItemVal(item, ['Promedio Recarga Prox. 48h', 'Promedio'])) || 0;
                    const abastecimiento = parseFloat(getItemVal(item, ['Abastecimiento Sugerido Prox. 48 Hrs.', 'Abastecimiento Sugerido'])) || 0;
                    const phone = getItemVal(item, ['Telefono PDV', 'Telefono', 'TEL']);
                    const pin = phone.length >= 4 ? phone.slice(-4) : phone;
                    const nombre = getItemVal(item, ['Nombre PDV', 'Nombre', 'PDV']) || 'N/A';
                    const ruta = getItemVal(item, ['Ruta', 'RUTA']) || 'N/A';

                    html += `
                        <div class="table-row">
                            <div class="row-header">
                                <div>
                                    <div class="pdv-name">${nombre}</div>
                                    <div class="pdv-phone">
                                         ${phone}
                                        <span class="pdv-pin">${pin}</span>
                                    </div>
                                </div>
                                <span class="classification-badge ${classificationClass}">${classification}</span>
                            </div>
                            <div class="row-details">
                                <div class="detail-item">
                                    <div class="detail-label">💰 Saldo Actual</div>
                                    <div class="detail-value ${balanceClass}">$${balance.toFixed(2)}</div>
                                </div>
                                <div class="detail-item">
                                    <div class="detail-label">📊 Promedio 48h</div>
                                    <div class="detail-value">$${promedio.toFixed(2)}</div>
                                </div>
                                <div class="detail-item">
                                    <div class="detail-label">📦 Abastecimiento</div>
                                    <div class="detail-value">$${abastecimiento.toFixed(2)}</div>
                                </div>
                                <div class="detail-item">
                                    <div class="detail-label">🛣️ Ruta</div>
                                    <div class="ruta-badge">${ruta}</div>
                                </div>
                            </div>
                        </div>
                    `;
                } catch (error) {
                    console.error("Error renderizando item", index, error);
                }
            });

            content.innerHTML = html;
        }

        function getClassificationClass(classification) {
            const clas = classification.toLowerCase();
            if (clas.includes('alerta')) return 'alerta';
            if (clas.includes('desabastecido')) return 'desabastecido';
            if (clas.includes('sin riesgo') || clas.includes('sinriesgo')) return 'sin-riesgo';
            return '';
        }

        function getBalanceClass(balance, classification) {
            const clas = classification.toLowerCase();
            if (clas.includes('desabastecido')) return 'danger';
            if (clas.includes('alerta')) return 'warning';
            if (balance < 5) return 'warning';
            return 'positive';
        }
    </script>
</body>
</html>"""

html_content = html_template.replace("__JSON_DATA__", json_data)

output_filename = "index.html"
with open(output_filename, "w", encoding="utf-8") as f:
    f.write(html_content)

print(f"\n✨ HTML generado y actualizado: {output_filename}")
print(f"📦 Tamaño total: {len(html_content)} bytes")
print("\n✅ ¡PROCESO COMPLETADO EXITOSAMENTE!")
