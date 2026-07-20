"""
Analisis: Lead de Compra (tasacion) -> Lead de Venta
============================================================================
El lead de venta es el eslabon ANTERIOR a la oportunidad de venta en el
funnel (Lead de compra -> Lead de venta -> Oportunidad de venta -> Venta
concretada). Este script cruza el lead de compra con el lead de venta para
ver cuantos leads de venta llegan con una tasacion asociada, separando
Nuevos vs Usados, y por que Origen/Sub-Origen entra el lead de venta.

Regla de tiempo (distinta a la del cruce con oportunidad):
  - el lead de compra puede ser anterior al lead de venta sin limite, O
  - si el lead de compra es POSTERIOR al lead de venta, se acepta solo si
    la diferencia es de hasta 10 dias (fecha_compra - fecha_venta <= 10).
Esto cubre el caso en que el cliente llega primero por venta y, dentro del
mismo proceso comercial, se le hace la tasacion de su auto en los dias
siguientes.

Asignacion: cascada RUT -> Telefono -> Correo, 1 a 1, eligiendo para cada
par el que tenga la MENOR diferencia absoluta de dias entre lead de compra
y lead de venta (no necesariamente el mas reciente hacia atras, dado que
ahora la ventana permite que la compra sea ligeramente posterior).

Salidas:
  - Lead_Compra_Lead_Venta.xlsx
  - metricas_leadventa.json
"""
import pandas as pd
import numpy as np
import re
import json
import warnings
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

warnings.filterwarnings('ignore')

BASE = r'C:\Users\maryorin.vivas\Downloads'
MESES = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun']
MES_NOMBRE = {'Ene': 'Enero', 'Feb': 'Febrero', 'Mar': 'Marzo', 'Abr': 'Abril', 'May': 'Mayo', 'Jun': 'Junio'}
TOLERANCIA_DIAS = 10

# ═══════════════════════════════════════════════════════════════════════════
# 1. CARGA
# ═══════════════════════════════════════════════════════════════════════════
compras_l = []
for m in MESES:
    d = pd.read_excel(f'{BASE}\\Lead_compra_{m}2026_V2.xlsx', sheet_name='Cliente potencial')
    d.columns = ['fecha', 'cliente', 'rut', 'telefono', 'correo', 'marca', 'modelo',
                 'origen', 'sub_origen', 'responsable', 'sucursal', 'patente',
                 'categoria_cliente', 'urgencia_venta']
    d['mes'] = MES_NOMBRE[m]
    compras_l.append(d)
compras = pd.concat(compras_l, ignore_index=True)
compras['id_compra'] = compras.index

leadventa_l = []
for m in MESES:
    d = pd.read_excel(f'{BASE}\\Lead_ventas_{m}2026.xlsx', sheet_name='Cliente potencial')
    d.columns = ['fecha', 'cliente', 'rut', 'telefono', 'correo', 'marca', 'modelo',
                 'origen', 'sub_origen', 'responsable', 'sucursal', 'patente',
                 'categoria_cliente', 'urgencia_venta', 'tipo_negocio']
    d['mes'] = MES_NOMBRE[m]
    leadventa_l.append(d)
leadventa = pd.concat(leadventa_l, ignore_index=True)
leadventa['id_leadventa'] = leadventa.index
leadventa['tipo_negocio'] = leadventa['tipo_negocio'].fillna('Sin dato')
leadventa['origen'] = leadventa['origen'].fillna('Sin dato').astype(str).str.strip()
leadventa['sub_origen'] = leadventa['sub_origen'].fillna('Sin dato').astype(str).str.strip()

print(f'[OK] Leads de compra cargados: {len(compras):,} (Ene-Jun 2026)')
print(f'[OK] Leads de venta cargados: {len(leadventa):,} (Ene-Jun 2026)')

# ═══════════════════════════════════════════════════════════════════════════
# 2. NORMALIZACION DE CAMPOS DE CRUCE
# ═══════════════════════════════════════════════════════════════════════════
def norm_rut(x):
    if pd.isna(x):
        return ''
    s = str(x).upper().strip().replace('.', '').replace('-', '').replace(' ', '')
    s = re.sub(r'[^0-9K]', '', s)
    if len(s) < 7:
        return ''
    cuerpo = s[:-1]
    if len(set(cuerpo)) == 1:
        return ''
    return s

def norm_tel(x):
    if pd.isna(x):
        return ''
    s = re.sub(r'\D', '', str(x))
    s = re.sub(r'^56', '', s)
    return s if len(s) >= 8 else ''

def norm_correo(x):
    if pd.isna(x):
        return ''
    s = str(x).strip().lower()
    return s if '@' in s else ''

for df in (compras, leadventa):
    df['rut_n'] = df['rut'].apply(norm_rut)
    df['tel_n'] = df['telefono'].apply(norm_tel)
    df['mail_n'] = df['correo'].apply(norm_correo)
    df['fecha'] = pd.to_datetime(df['fecha'], errors='coerce')

# ═══════════════════════════════════════════════════════════════════════════
# 3. CRUCE — cascada RUT -> Telefono -> Correo
#    condicion de tiempo: (fecha_compra - fecha_leadventa).days <= TOLERANCIA_DIAS
#    (sin piso: la compra puede ser arbitrariamente anterior al lead de venta)
#    asignacion 1 a 1 por menor diferencia absoluta de dias
# ═══════════════════════════════════════════════════════════════════════════
compras['asignado_lv'] = False
leadventa['tiene_tasacion'] = False
leadventa['id_compra_match'] = pd.NA
leadventa['metodo_match'] = ''
leadventa['dias_compra_a_leadventa'] = pd.NA

resumen_metodo = {}

for campo in ['rut_n', 'tel_n', 'mail_n']:
    disponibles_c = compras[(compras[campo] != '') & (~compras['asignado_lv'])]
    disponibles_v = leadventa[(leadventa[campo] != '') & (~leadventa['tiene_tasacion'])]
    if disponibles_c.empty or disponibles_v.empty:
        continue

    grp_c = disponibles_c.groupby(campo)
    grp_v = disponibles_v.groupby(campo)
    claves_comunes = set(grp_c.groups) & set(grp_v.groups)
    n_asignados_metodo = 0

    for clave in claves_comunes:
        compras_cli = list(grp_c.get_group(clave)[['id_compra', 'fecha']].itertuples(index=False, name=None))
        ventas_cli = list(grp_v.get_group(clave)[['id_leadventa', 'fecha']].itertuples(index=False, name=None))

        pares = []
        for id_c, fc in compras_cli:
            if pd.isna(fc):
                continue
            for id_v, fv in ventas_cli:
                if pd.isna(fv):
                    continue
                diff_dias = (fc - fv).days
                if diff_dias <= TOLERANCIA_DIAS:
                    pares.append((abs(diff_dias), id_c, id_v, diff_dias))

        pares.sort(key=lambda t: t[0])
        usados_c, usados_v = set(), set()
        for _, id_c, id_v, diff_dias in pares:
            if id_c in usados_c or id_v in usados_v:
                continue
            usados_c.add(id_c)
            usados_v.add(id_v)

            idx_compra = compras.index[compras['id_compra'] == id_c][0]
            idx_venta = leadventa.index[leadventa['id_leadventa'] == id_v][0]
            compras.at[idx_compra, 'asignado_lv'] = True
            leadventa.at[idx_venta, 'tiene_tasacion'] = True
            leadventa.at[idx_venta, 'id_compra_match'] = id_c
            leadventa.at[idx_venta, 'metodo_match'] = {'rut_n': 'RUT', 'tel_n': 'Telefono', 'mail_n': 'Correo'}[campo]
            leadventa.at[idx_venta, 'dias_compra_a_leadventa'] = diff_dias
            n_asignados_metodo += 1

    resumen_metodo[{'rut_n': 'RUT', 'tel_n': 'Telefono', 'mail_n': 'Correo'}[campo]] = n_asignados_metodo

print('\n[OK] Cruce completado. Asignaciones por metodo:', resumen_metodo)

# ═══════════════════════════════════════════════════════════════════════════
# 4. METRICAS — denominador SIEMPRE el total de leads de compra (106.134),
#    no el total de leads de venta. El volumen total de leads de venta no es
#    el foco: lo que importa es cuanto de la BASE DE COMPRA genero un lead
#    de venta, y de que linea (Nuevos/Usados) fue ese lead de venta.
# ═══════════════════════════════════════════════════════════════════════════
TOTAL_LEADVENTA = len(leadventa)
TOTAL_COMPRAS_LV = len(compras)
TOTAL_CON_TASACION = int(leadventa['tiene_tasacion'].sum())  # == compras['asignado_lv'].sum(), match 1 a 1
TASA_CON_TASACION_PCT = round(TOTAL_CON_TASACION / TOTAL_COMPRAS_LV * 100, 2)

print(f'\n=== RESULTADO GLOBAL (denominador: leads de compra) ===')
print(f'Leads de compra (Ene-Jun 2026): {TOTAL_COMPRAS_LV:,}')
print(f'Generaron un lead de venta asociado: {TOTAL_CON_TASACION:,}')
print(f'% de leads de compra que generan lead de venta: {TASA_CON_TASACION_PCT}%')

print('\n=== DIAS ENTRE LEAD DE COMPRA Y LEAD DE VENTA (con match) ===')
con_tasacion = leadventa[leadventa['tiene_tasacion']]
print(con_tasacion['dias_compra_a_leadventa'].describe().to_string())
compra_antes = int((con_tasacion['dias_compra_a_leadventa'] < 0).sum())
compra_despues = int((con_tasacion['dias_compra_a_leadventa'] >= 0).sum())
print(f"Casos donde la compra es ANTERIOR al lead de venta (patron normal): {compra_antes:,}")
print(f"Casos donde la compra es POSTERIOR al lead de venta (0 a {TOLERANCIA_DIAS} dias, tolerancia): {compra_despues:,}")

print('\n=== NUEVOS vs USADOS — DE LOS LEADS DE COMPRA QUE GENERARON LEAD DE VENTA (% sobre el total de leads de compra) ===')
nvu_leadventa = con_tasacion.groupby('tipo_negocio').agg(leads=('id_leadventa', 'count')).reset_index()
nvu_leadventa['pct_de_leads_compra'] = round(nvu_leadventa['leads'] / TOTAL_COMPRAS_LV * 100, 2)
print(nvu_leadventa.to_string(index=False))

print('\n=== ORIGEN DEL LEAD DE VENTA — de los leads de compra que generaron uno (% sobre el total de leads de compra) ===')
origen_tasacion = con_tasacion['origen'].value_counts().reset_index()
origen_tasacion.columns = ['origen', 'leads']
origen_tasacion['pct_de_leads_compra'] = round(origen_tasacion['leads'] / TOTAL_COMPRAS_LV * 100, 2)
print(origen_tasacion.head(15).to_string(index=False))

# ═══════════════════════════════════════════════════════════════════════════
# 5. EXPORTAR JSON
# ═══════════════════════════════════════════════════════════════════════════
metricas = {
    'total_compras_lv': TOTAL_COMPRAS_LV,
    'total_con_tasacion': TOTAL_CON_TASACION,
    'tasa_con_tasacion_pct': TASA_CON_TASACION_PCT,
    'metodo_match': resumen_metodo,
    'dias_compra_a_leadventa': {
        'mediana': float(con_tasacion['dias_compra_a_leadventa'].median()),
        'promedio': float(con_tasacion['dias_compra_a_leadventa'].mean()),
        'compra_antes_count': compra_antes,
        'compra_despues_count': compra_despues,
    },
    'nuevos_vs_usados_con_tasacion': [
        {'linea': r['tipo_negocio'], 'leads': int(r['leads']), 'pct_de_leads_compra': float(r['pct_de_leads_compra'])}
        for _, r in nvu_leadventa.iterrows()
    ],
    'origen_con_tasacion': [
        {'origen': r['origen'], 'leads': int(r['leads']), 'pct_de_leads_compra': float(r['pct_de_leads_compra'])}
        for _, r in origen_tasacion.head(15).iterrows()
    ],
}
with open(f'{BASE}\\metricas_leadventa.json', 'w', encoding='utf-8') as f:
    json.dump(metricas, f, ensure_ascii=False, indent=2)
print(f'\n[OK] metricas_leadventa.json guardado')

# ═══════════════════════════════════════════════════════════════════════════
# 6. EXCEL DE DETALLE
# ═══════════════════════════════════════════════════════════════════════════
output = f'{BASE}\\Lead_Compra_Lead_Venta.xlsx'
wb = Workbook()

AZUL = 'FF1F3A6E'; AZUL2 = 'FF2E75B6'; AZUL3 = 'FFD6E4F0'
VERDE = 'FF70AD47'; NARANJ = 'FFED7D31'; ROJO = 'FFC00000'; BLANCO = 'FFFFFFFF'
ctr = Alignment(horizontal='center', vertical='center', wrap_text=True)
lft = Alignment(horizontal='left', vertical='center', wrap_text=True)
thin = Side(style='thin', color='FFBFBFBF')
brd = Border(left=thin, right=thin, top=thin, bottom=thin)
altf = PatternFill('solid', fgColor=AZUL3)

def titulo(ws, row, txt, col_fin=6, color=AZUL):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=col_fin)
    c = ws.cell(row=row, column=1, value=txt)
    c.font = Font(bold=True, color=BLANCO, size=13); c.fill = PatternFill('solid', fgColor=color); c.alignment = ctr

def escribir(ws, df_w, start_row, col_fin=None, col_color=AZUL2):
    hdrs = list(df_w.columns)
    for ci, h in enumerate(hdrs, 1):
        c = ws.cell(row=start_row, column=ci, value=h)
        c.font = Font(bold=True, color=BLANCO, size=10); c.fill = PatternFill('solid', fgColor=col_color)
        c.alignment = ctr; c.border = brd
    for ri, (_, row) in enumerate(df_w.iterrows()):
        re_ = start_row + 1 + ri
        fill = altf if re_ % 2 == 0 else PatternFill('solid', fgColor=BLANCO)
        for ci, val in enumerate(row, 1):
            cell = ws.cell(row=re_, column=ci, value=val)
            cell.alignment = lft; cell.border = brd; cell.fill = fill
    for ci, h in enumerate(hdrs, 1):
        ws.column_dimensions[get_column_letter(ci)].width = max(16, len(str(h)) + 4)
    return start_row + 1 + len(df_w)

# HOJA 1 — Resumen
ws1 = wb.active; ws1.title = 'Resumen'; ws1.sheet_view.showGridLines = False
titulo(ws1, 1, 'LEAD DE COMPRA (TASACION) -> LEAD DE VENTA · Ene-Jun 2026 (base: leads de compra)', col_fin=5)

kpis = [
    ('Leads de compra\n(Ene-Jun)', TOTAL_COMPRAS_LV, AZUL),
    ('Generaron lead\nde venta', TOTAL_CON_TASACION, VERDE),
    ('% que genera\nlead de venta', f'{TASA_CON_TASACION_PCT}%', AZUL2),
    ('Dias medianos\ncompra -> lead venta', round(con_tasacion['dias_compra_a_leadventa'].median(), 0), NARANJ),
]
for ci, (lbl, val, color) in enumerate(kpis, 1):
    ws1.cell(row=3, column=ci, value=lbl).alignment = ctr
    ws1.cell(row=3, column=ci).font = Font(bold=True, color=BLANCO, size=9)
    ws1.cell(row=3, column=ci).fill = PatternFill('solid', fgColor=color)
    ws1.cell(row=3, column=ci).border = brd
    ws1.cell(row=4, column=ci, value=val).alignment = ctr
    ws1.cell(row=4, column=ci).font = Font(bold=True, size=18)
    ws1.cell(row=4, column=ci).border = brd
    ws1.column_dimensions[get_column_letter(ci)].width = 22
ws1.row_dimensions[3].height = 34; ws1.row_dimensions[4].height = 44

titulo(ws1, 6, 'NUEVOS vs USADOS (% sobre el total de leads de compra, 106.134)', col_fin=3, color=VERDE)
fin1 = escribir(ws1, nvu_leadventa.rename(columns={'tipo_negocio': 'Linea', 'leads': 'Leads', 'pct_de_leads_compra': '% de Leads de Compra'}),
                start_row=7, col_fin=3, col_color=VERDE)

chart = BarChart(); chart.type = 'col'; chart.title = 'Leads de Compra que generan Lead de Venta — Nuevos vs Usados'
chart.style = 10; chart.width = 18; chart.height = 10
d_ref = Reference(ws1, min_col=2, min_row=7, max_row=fin1 - 1)
c_ref = Reference(ws1, min_col=1, min_row=8, max_row=fin1 - 1)
chart.add_data(d_ref, titles_from_data=True); chart.set_categories(c_ref)
ws1.add_chart(chart, 'F6')

# HOJA 2 — Origen
ws2 = wb.create_sheet('Origen'); ws2.sheet_view.showGridLines = False
titulo(ws2, 1, 'ORIGEN DEL LEAD DE VENTA (% sobre el total de leads de compra, 106.134)', col_fin=3, color=NARANJ)
escribir(ws2, origen_tasacion.rename(columns={'origen': 'Origen Lead', 'leads': 'Leads', 'pct_de_leads_compra': '% de Leads de Compra'}),
         start_row=2, col_fin=3, col_color=NARANJ)
for ci in range(1, 4):
    ws2.column_dimensions[get_column_letter(ci)].width = 26

# HOJA 3 — Detalle leads de venta con tasacion
ws3 = wb.create_sheet('Detalle con Tasacion'); ws3.sheet_view.showGridLines = False
titulo(ws3, 1, 'DETALLE — Leads de venta con tasacion (lead de compra) asociada', col_fin=10, color=VERDE)
det = con_tasacion[['fecha', 'cliente', 'rut', 'telefono', 'tipo_negocio', 'origen',
                     'sucursal', 'mes', 'dias_compra_a_leadventa', 'metodo_match']].copy()
det['fecha'] = det['fecha'].dt.strftime('%d/%m/%Y')
det = det.sort_values('dias_compra_a_leadventa')
det.columns = ['Fecha Lead Venta', 'Cliente', 'RUT', 'Telefono', 'Linea', 'Origen',
               'Sucursal', 'Mes', 'Dias (Compra-LeadVenta)', 'Match por']
escribir(ws3, det, start_row=2, col_fin=10, col_color=VERDE)

wb.save(output)
print(f'\n[OK] Excel guardado: {output}')
