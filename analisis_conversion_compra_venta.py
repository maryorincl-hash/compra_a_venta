"""
Analisis: Conversion de Leads de Compra (tasacion) -> Venta posterior (VPP)
============================================================================
Hipotesis: una parte importante de los autos tasados (lead de compra) termina
siendo entregado como parte de pago (VPP) en una venta de auto usado de
Americar al mismo cliente, pero esa conversion no se mide hoy porque compra
y venta viven en bases separadas del CRM.

Metodo de cruce (cascada, en orden de prioridad): RUT -> Telefono -> Correo.
Se exige que la fecha del lead de compra sea ANTERIOR a la fecha de creacion
de la oportunidad de venta. Cuando un mismo cliente tiene varios leads de
compra y/o varias ventas, se hace una asignacion 1 a 1 tipo "last touch":
cada venta se atribuye al lead de compra mas reciente que la antecede y que
aun no haya sido asignado a otra venta. Esto evita inflar la tasa de
conversion cuando un cliente tiene multiples tasaciones.

Salidas:
  - Conversion_Compra_Venta.xlsx  (detalle + resumenes)
  - metricas_conversion.json      (insumo para el panel HTML)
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
compras['categoria_cliente'] = compras['categoria_cliente'].fillna('Sin dato')
compras['urgencia_venta'] = compras['urgencia_venta'].fillna('Sin dato')

ARCHIVO_VENTA_MES = {
    'Ene': 'Opor_Ene_Ori.xlsx', 'Feb': 'Opor_Feb_Ori.xlsx', 'Mar': 'Opor_Mar_Ori.xlsx',
    'Abr': 'Opor_Abri_Ori.xlsx', 'May': 'Opor_May_Ori.xlsx', 'Jun': 'Opor_Jun_Ori.xlsx',
}
ventas_l = []
for m in MESES:
    d = pd.read_excel(f'{BASE}\\{ARCHIVO_VENTA_MES[m]}', sheet_name='Oportunidad')
    d.columns = ['necesidad', 'fecha', 'cliente', 'rut', 'telefono', 'marca', 'modelo',
                 'correo', 'patente', 'sucursal', 'vpp', 'financiamiento', 'motivo_cancel', 'etapa',
                 'origen_venta', 'sub_origen_venta']
    d['mes'] = MES_NOMBRE[m]
    ventas_l.append(d)
ventas = pd.concat(ventas_l, ignore_index=True)
ventas['id_venta'] = ventas.index
ventas['necesidad'] = ventas['necesidad'].str.strip().str.upper()
ventas['origen_venta'] = ventas['origen_venta'].fillna('Sin dato').astype(str).str.strip()
ventas['sub_origen_venta'] = ventas['sub_origen_venta'].fillna('Sin dato').astype(str).str.strip()

print(f'[OK] Leads de compra cargados: {len(compras):,} (Ene-Jun 2026)')
print(f'[OK] Oportunidades de venta cargadas: {len(ventas):,} (Ene-Jun 2026)')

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
    if len(set(cuerpo)) == 1:  # ej. 99999999-K usado como placeholder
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

for df in (compras, ventas):
    df['rut_n'] = df['rut'].apply(norm_rut)
    df['tel_n'] = df['telefono'].apply(norm_tel)
    df['mail_n'] = df['correo'].apply(norm_correo)
    df['fecha'] = pd.to_datetime(df['fecha'], errors='coerce')

# ═══════════════════════════════════════════════════════════════════════════
# 3. CRUCE — cascada RUT -> Telefono -> Correo, asignacion last-touch 1 a 1
# ═══════════════════════════════════════════════════════════════════════════
compras['asignado'] = False
compras['id_venta_match'] = pd.NA
compras['metodo_match'] = ''
ventas['usada'] = False

resumen_metodo = {}

for campo in ['rut_n', 'tel_n', 'mail_n']:
    disponibles_c = compras[(compras[campo] != '') & (~compras['asignado'])]
    disponibles_v = ventas[(ventas[campo] != '') & (~ventas['usada'])]
    if disponibles_c.empty or disponibles_v.empty:
        continue

    grp_c = disponibles_c.groupby(campo)
    grp_v = disponibles_v.groupby(campo)
    claves_comunes = set(grp_c.groups) & set(grp_v.groups)
    n_asignados_metodo = 0

    for clave in claves_comunes:
        leads_cli = grp_c.get_group(clave)[['id_compra', 'fecha']].sort_values('fecha')
        ventas_cli = grp_v.get_group(clave)[['id_venta', 'fecha']].sort_values('fecha')

        leads_libres = list(leads_cli.itertuples(index=False, name=None))  # [(id_compra, fecha), ...]

        for id_venta, fecha_venta in ventas_cli.itertuples(index=False, name=None):
            # candidatos: leads libres con fecha < fecha_venta
            candidatos = [t for t in leads_libres if pd.notna(t[1]) and pd.notna(fecha_venta) and t[1] < fecha_venta]
            if not candidatos:
                continue
            # last-touch: el mas reciente de los candidatos
            elegido = max(candidatos, key=lambda t: t[1])
            leads_libres.remove(elegido)

            idx_compra = compras.index[compras['id_compra'] == elegido[0]][0]
            idx_venta = ventas.index[ventas['id_venta'] == id_venta][0]
            compras.at[idx_compra, 'asignado'] = True
            compras.at[idx_compra, 'id_venta_match'] = id_venta
            compras.at[idx_compra, 'metodo_match'] = {'rut_n': 'RUT', 'tel_n': 'Telefono', 'mail_n': 'Correo'}[campo]
            ventas.at[idx_venta, 'usada'] = True
            n_asignados_metodo += 1

    resumen_metodo[{'rut_n': 'RUT', 'tel_n': 'Telefono', 'mail_n': 'Correo'}[campo]] = n_asignados_metodo

print('\n[OK] Cruce completado. Asignaciones por metodo:', resumen_metodo)

# ═══════════════════════════════════════════════════════════════════════════
# 4. ENRIQUECER LEADS CONVERTIDOS CON DATOS DE LA VENTA
# ═══════════════════════════════════════════════════════════════════════════
ventas_idx = ventas.set_index('id_venta')
convertidos = compras[compras['asignado']].copy()
convertidos['fecha_venta'] = convertidos['id_venta_match'].map(ventas_idx['fecha'])
convertidos['etapa_venta'] = convertidos['id_venta_match'].map(ventas_idx['etapa'])
convertidos['vpp_venta'] = convertidos['id_venta_match'].map(ventas_idx['vpp'])
convertidos['financiamiento_venta'] = convertidos['id_venta_match'].map(ventas_idx['financiamiento'])
convertidos['sucursal_venta'] = convertidos['id_venta_match'].map(ventas_idx['sucursal'])
convertidos['necesidad_venta'] = convertidos['id_venta_match'].map(ventas_idx['necesidad'])
convertidos['origen_venta'] = convertidos['id_venta_match'].map(ventas_idx['origen_venta'])
convertidos['sub_origen_venta'] = convertidos['id_venta_match'].map(ventas_idx['sub_origen_venta'])
convertidos['dias_a_conversion'] = (convertidos['fecha_venta'] - convertidos['fecha']).dt.days

ETAPAS_CONCRETADAS = ['Facturado', 'Entrega']
convertidos['resultado_venta'] = np.where(
    convertidos['etapa_venta'].isin(ETAPAS_CONCRETADAS), 'Venta concretada', 'Oportunidad abierta, no concretada'
)

compras = compras.merge(
    convertidos[['id_compra', 'fecha_venta', 'etapa_venta', 'vpp_venta', 'sucursal_venta',
                 'necesidad_venta', 'origen_venta', 'sub_origen_venta', 'dias_a_conversion']],
    on='id_compra', how='left'
)

TOTAL_COMPRAS = len(compras)
TOTAL_CONVERTIDOS = int(compras['asignado'].sum())
TASA_GLOBAL = round(TOTAL_CONVERTIDOS / TOTAL_COMPRAS * 100, 2)

print(f'\n=== RESULTADO GLOBAL ===')
print(f'Leads de compra (Ene-Jun 2026): {TOTAL_COMPRAS:,}')
print(f'Convertidos en venta posterior: {TOTAL_CONVERTIDOS:,}')
print(f'Tasa de conversion compra -> venta: {TASA_GLOBAL}%')

# Con VPP = Si en la venta asociada (valida la hipotesis de forma directa)
con_vpp = convertidos[convertidos['vpp_venta'] == 'Si']
print(f'De esos, con VPP=Si en la venta: {len(con_vpp):,} ({round(len(con_vpp)/max(TOTAL_CONVERTIDOS,1)*100,1)}% de los convertidos)')

# Etapa de la venta asociada (embudo)
print('\n=== ETAPA DE LA VENTA ASOCIADA (leads de compra convertidos) ===')
print(convertidos['etapa_venta'].value_counts().to_string())

# ═══════════════════════════════════════════════════════════════════════════
# 4a. VENTA CONCRETADA (Facturado/Entrega) vs OPORTUNIDAD ABIERTA, NO CONCRETADA
# ═══════════════════════════════════════════════════════════════════════════
resultado_venta_tbl = convertidos.groupby('resultado_venta').agg(
    leads=('id_compra', 'count'),
    con_vpp_si=('vpp_venta', lambda s: (s == 'Si').sum()),
).reset_index()
resultado_venta_tbl['pct_de_convertidos'] = round(resultado_venta_tbl['leads'] / TOTAL_CONVERTIDOS * 100, 1)
resultado_venta_tbl['pct_del_total_leads'] = round(resultado_venta_tbl['leads'] / TOTAL_COMPRAS * 100, 3)

print('\n=== DE LOS 2.555 CONVERTIDOS: VENTA CONCRETADA vs OPORTUNIDAD ABIERTA SIN CONCRETAR ===')
print(resultado_venta_tbl.to_string(index=False))
TASA_VENTA_REAL_PCT = round(
    resultado_venta_tbl.loc[resultado_venta_tbl['resultado_venta'] == 'Venta concretada', 'leads'].sum()
    / TOTAL_COMPRAS * 100, 2
)
print(f"\nTasa real de conversion compra -> AUTO EFECTIVAMENTE VENDIDO (Facturado/Entrega): {TASA_VENTA_REAL_PCT}%")

# ═══════════════════════════════════════════════════════════════════════════
# 4c. NUEVOS vs USADOS — que compraron los clientes que tasaron su auto
# ═══════════════════════════════════════════════════════════════════════════
print('\n=== DE LOS CONVERTIDOS: NUEVOS vs USADOS (cualquier etapa) ===')
print(convertidos['necesidad_venta'].value_counts().to_string())
oportunidades_nvu = convertidos.groupby('necesidad_venta').agg(
    oportunidades=('id_compra', 'count'),
    con_vpp_si=('vpp_venta', lambda s: (s == 'Si').sum()),
).reset_index()
oportunidades_nvu['pct_de_oportunidades'] = round(oportunidades_nvu['oportunidades'] / TOTAL_CONVERTIDOS * 100, 1)

print('\n=== NUEVOS vs USADOS — SOLO VENTA CONCRETADA (Facturado/Entrega) ===')
concretadas = convertidos[convertidos['resultado_venta'] == 'Venta concretada']
nuevos_vs_usados = concretadas.groupby('necesidad_venta').agg(
    autos_vendidos=('id_compra', 'count'),
    con_vpp_si=('vpp_venta', lambda s: (s == 'Si').sum()),
    con_financiamiento_si=('financiamiento_venta', lambda s: (s == 'Si').sum()),
).reset_index()
nuevos_vs_usados['pct_de_ventas_concretadas'] = round(nuevos_vs_usados['autos_vendidos'] / len(concretadas) * 100, 1)
nuevos_vs_usados['pct_vpp_dentro_linea'] = round(nuevos_vs_usados['con_vpp_si'] / nuevos_vs_usados['autos_vendidos'] * 100, 1)
nuevos_vs_usados['pct_financiamiento_dentro_linea'] = round(nuevos_vs_usados['con_financiamiento_si'] / nuevos_vs_usados['autos_vendidos'] * 100, 1)
print(nuevos_vs_usados.to_string(index=False))
print(f'\nTotal clientes que tasaron su auto y terminaron con un auto EFECTIVAMENTE vendido: {len(concretadas):,}')

print('\n=== DE LOS QUE COMPRARON DE VERDAD (Facturado/Entrega): CATEGORIA DEL CLIENTE EN EL LEAD DE COMPRA ===')
categoria_concretadas = concretadas.groupby('categoria_cliente').agg(
    clientes=('id_compra', 'count'),
    con_vpp_si=('vpp_venta', lambda s: (s == 'Si').sum()),
).reset_index()
categoria_concretadas['pct_de_concretadas'] = round(categoria_concretadas['clientes'] / len(concretadas) * 100, 1)
categoria_concretadas = categoria_concretadas.sort_values('clientes', ascending=False).reset_index(drop=True)
print(categoria_concretadas.to_string(index=False))

print('\n=== DE LOS QUE COMPRARON DE VERDAD: CATEGORIA DEL CLIENTE x NUEVO/USADO ===')
categoria_x_linea = concretadas.groupby(['categoria_cliente', 'necesidad_venta']).size().unstack(fill_value=0)
for col in ['NUEVOS', 'USADOS']:
    if col not in categoria_x_linea.columns:
        categoria_x_linea[col] = 0
categoria_x_linea = categoria_x_linea[['NUEVOS', 'USADOS']]
categoria_x_linea['total'] = categoria_x_linea['NUEVOS'] + categoria_x_linea['USADOS']
categoria_x_linea = categoria_x_linea.sort_values('total', ascending=False)
print(categoria_x_linea.to_string())

print('\n=== DE LOS QUE COMPRARON DE VERDAD (Facturado/Entrega): ORIGEN DECLARADO EN LA VENTA ===')
origen_concretadas = concretadas.groupby('origen_venta').agg(
    autos_vendidos=('id_compra', 'count'),
    con_vpp_si=('vpp_venta', lambda s: (s == 'Si').sum()),
).reset_index()
origen_concretadas['pct_de_concretadas'] = round(origen_concretadas['autos_vendidos'] / len(concretadas) * 100, 1)
origen_concretadas = origen_concretadas.sort_values('autos_vendidos', ascending=False).reset_index(drop=True)
print(origen_concretadas.to_string(index=False))

# Por mes de lead
print('\n=== CONVERSION POR MES DEL LEAD DE COMPRA ===')
por_mes = compras.groupby('mes').agg(
    total=('id_compra', 'count'),
    convertidos=('asignado', 'sum')
)
por_mes['tasa_pct'] = round(por_mes['convertidos'] / por_mes['total'] * 100, 2)
por_mes = por_mes.reindex([MES_NOMBRE[m] for m in MESES])
print(por_mes.to_string())

print('\n=== DIAS HASTA CONVERSION (distribucion) ===')
print(convertidos['dias_a_conversion'].describe().to_string())

print('\n=== METODO DE MATCH (detalle) ===')
print(convertidos['metodo_match'].value_counts().to_string())

# ═══════════════════════════════════════════════════════════════════════════
# 4b. CONVERSION POR CATEGORIA DEL CLIENTE Y POR URGENCIA DE VENTA
# ═══════════════════════════════════════════════════════════════════════════
ORDEN_CATEGORIA = ['Muy Alta', 'Alta', 'Media Alta', 'Media', 'Media Baja', 'Baja', 'Muy Baja', 'Oferta en vivo', 'Sin dato']
ORDEN_URGENCIA = ['Inmediatamente', 'El próximo mes', 'En unos meses más', 'Solo estoy cotizando', 'Sin dato']

def con_vpp_si(g):
    ids = g.loc[g['asignado'], 'id_venta_match']
    if len(ids) == 0:
        return 0
    return int((ventas_idx.loc[ids, 'vpp'] == 'Si').sum())

def tabla_segmento(col, orden):
    g = compras.groupby(col)
    out = g.agg(total=('id_compra', 'count'), convertidos=('asignado', 'sum')).reset_index()
    out['tasa_pct'] = round(out['convertidos'] / out['total'] * 100, 2)
    out['con_vpp_si'] = [con_vpp_si(g.get_group(v)) for v in out[col]]
    out['pct_del_total_leads'] = round(out['total'] / TOTAL_COMPRAS * 100, 1)
    orden_map = {v: i for i, v in enumerate(orden)}
    out = out.sort_values(col, key=lambda s: s.map(lambda x: orden_map.get(x, 99)))
    return out.reset_index(drop=True)

por_categoria = tabla_segmento('categoria_cliente', ORDEN_CATEGORIA)
por_urgencia = tabla_segmento('urgencia_venta', ORDEN_URGENCIA)

print('\n=== CONVERSION POR CATEGORIA DEL CLIENTE (valor del auto que queremos comprar) ===')
print(por_categoria.to_string(index=False))

print('\n=== CONVERSION POR URGENCIA DE VENTA DECLARADA POR EL CLIENTE ===')
print(por_urgencia.to_string(index=False))

# Cruce: leads de categoria Alta/Muy Alta que ademas convierten con VPP=Si
# -> el "doble valor": tasamos un auto de alto interes Y el cliente nos compra
alto_valor = compras[compras['categoria_cliente'].isin(['Muy Alta', 'Alta'])]
alto_valor_conv = alto_valor[alto_valor['asignado']]
alto_valor_vpp = con_vpp_si(alto_valor)
print(f'\n=== DOBLE VALOR: leads Alta/Muy Alta que ademas compraron (VPP=Si) ===')
print(f'Leads Alta/Muy Alta: {len(alto_valor):,} | Convertidos: {len(alto_valor_conv):,} '
      f'({round(len(alto_valor_conv)/max(len(alto_valor),1)*100,2)}%) | Con VPP=Si: {alto_valor_vpp:,}')

# ═══════════════════════════════════════════════════════════════════════════
# 5. EXPORTAR JSON PARA EL PANEL HTML
# ═══════════════════════════════════════════════════════════════════════════
etapa_counts = convertidos['etapa_venta'].value_counts().to_dict()
metricas = {
    'total_leads_compra': TOTAL_COMPRAS,
    'total_convertidos': TOTAL_CONVERTIDOS,
    'tasa_global_pct': TASA_GLOBAL,
    'con_vpp_si': int(len(con_vpp)),
    'pct_vpp_si_sobre_convertidos': round(len(con_vpp) / max(TOTAL_CONVERTIDOS, 1) * 100, 1),
    'metodo_match': resumen_metodo,
    'por_mes': [
        {'mes': mes, 'total': int(row['total']), 'convertidos': int(row['convertidos']), 'tasa_pct': float(row['tasa_pct'])}
        for mes, row in por_mes.iterrows()
    ],
    'etapa_venta_asociada': {k: int(v) for k, v in etapa_counts.items()},
    'dias_a_conversion': {
        'mediana': float(convertidos['dias_a_conversion'].median()) if len(convertidos) else None,
        'promedio': float(convertidos['dias_a_conversion'].mean()) if len(convertidos) else None,
        'p90': float(convertidos['dias_a_conversion'].quantile(0.9)) if len(convertidos) else None,
    },
    'por_categoria_cliente': [
        {'categoria': r['categoria_cliente'], 'total': int(r['total']), 'convertidos': int(r['convertidos']),
         'tasa_pct': float(r['tasa_pct']), 'con_vpp_si': int(r['con_vpp_si']), 'pct_del_total_leads': float(r['pct_del_total_leads'])}
        for _, r in por_categoria.iterrows()
    ],
    'por_urgencia_venta': [
        {'urgencia': r['urgencia_venta'], 'total': int(r['total']), 'convertidos': int(r['convertidos']),
         'tasa_pct': float(r['tasa_pct']), 'con_vpp_si': int(r['con_vpp_si']), 'pct_del_total_leads': float(r['pct_del_total_leads'])}
        for _, r in por_urgencia.iterrows()
    ],
    'doble_valor_alta_muy_alta': {
        'total_leads': int(len(alto_valor)), 'convertidos': int(len(alto_valor_conv)),
        'tasa_pct': round(len(alto_valor_conv) / max(len(alto_valor), 1) * 100, 2),
        'con_vpp_si': int(alto_valor_vpp),
    },
    'resultado_venta': [
        {'resultado': r['resultado_venta'], 'leads': int(r['leads']), 'con_vpp_si': int(r['con_vpp_si']),
         'pct_de_convertidos': float(r['pct_de_convertidos']), 'pct_del_total_leads': float(r['pct_del_total_leads'])}
        for _, r in resultado_venta_tbl.iterrows()
    ],
    'tasa_venta_real_pct': TASA_VENTA_REAL_PCT,
    'nuevos_vs_usados_ventas_concretadas': [
        {'linea': r['necesidad_venta'], 'autos_vendidos': int(r['autos_vendidos']), 'con_vpp_si': int(r['con_vpp_si']),
         'pct_de_ventas_concretadas': float(r['pct_de_ventas_concretadas']),
         'con_financiamiento_si': int(r['con_financiamiento_si']),
         'pct_vpp_dentro_linea': float(r['pct_vpp_dentro_linea']),
         'pct_financiamiento_dentro_linea': float(r['pct_financiamiento_dentro_linea'])}
        for _, r in nuevos_vs_usados.iterrows()
    ],
    'total_ventas_concretadas': int(len(concretadas)),
    'nuevos_vs_usados_oportunidades': [
        {'linea': r['necesidad_venta'], 'oportunidades': int(r['oportunidades']), 'con_vpp_si': int(r['con_vpp_si']),
         'pct_de_oportunidades': float(r['pct_de_oportunidades'])}
        for _, r in oportunidades_nvu.iterrows()
    ],
    'categoria_cliente_de_concretadas': [
        {'categoria': r['categoria_cliente'], 'clientes': int(r['clientes']), 'con_vpp_si': int(r['con_vpp_si']),
         'pct_de_concretadas': float(r['pct_de_concretadas'])}
        for _, r in categoria_concretadas.iterrows()
    ],
    'categoria_cliente_x_linea': [
        {'categoria': cat, 'nuevos': int(row['NUEVOS']), 'usados': int(row['USADOS']), 'total': int(row['total'])}
        for cat, row in categoria_x_linea.iterrows()
    ],
    'origen_venta_de_concretadas': [
        {'origen': r['origen_venta'], 'autos_vendidos': int(r['autos_vendidos']), 'con_vpp_si': int(r['con_vpp_si']),
         'pct_de_concretadas': float(r['pct_de_concretadas'])}
        for _, r in origen_concretadas.iterrows()
    ],
}
with open(f'{BASE}\\metricas_conversion.json', 'w', encoding='utf-8') as f:
    json.dump(metricas, f, ensure_ascii=False, indent=2)
print(f'\n[OK] metricas_conversion.json guardado')

# ═══════════════════════════════════════════════════════════════════════════
# 6. EXCEL DE DETALLE
# ═══════════════════════════════════════════════════════════════════════════
output = f'{BASE}\\Conversion_Compra_Venta.xlsx'
wb = Workbook()

AZUL = 'FF1F3A6E'; AZUL2 = 'FF2E75B6'; AZUL3 = 'FFD6E4F0'
VERDE = 'FF70AD47'; NARANJ = 'FFED7D31'; ROJO = 'FFC00000'; BLANCO = 'FFFFFFFF'
hf = Font(bold=True, color=BLANCO, size=11)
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

# HOJA 1 — Resumen ejecutivo
ws1 = wb.active; ws1.title = 'Resumen'; ws1.sheet_view.showGridLines = False
titulo(ws1, 1, 'CONVERSION LEADS DE COMPRA (TASACION) -> VENTA POSTERIOR · Ene-Jun 2026', col_fin=6)

kpis = [
    ('Leads de compra\n(Ene-Jun)', TOTAL_COMPRAS, AZUL),
    ('Convertidos en\noportunidad venta', TOTAL_CONVERTIDOS, VERDE),
    ('Con auto\nEFECTIVAMENTE vendido', int(resultado_venta_tbl.loc[resultado_venta_tbl['resultado_venta']=='Venta concretada','leads'].sum()), NARANJ),
    ('Tasa real\n(Facturado/Entrega)', f'{TASA_VENTA_REAL_PCT}%', ROJO),
    ('Con VPP=Si en\nla venta', len(con_vpp), AZUL2),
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

titulo(ws1, 6, 'CONVERSION POR MES DEL LEAD DE COMPRA', col_fin=4, color=AZUL2)
por_mes_out = por_mes.reset_index().rename(columns={'mes': 'Mes', 'total': 'Leads Compra', 'convertidos': 'Convertidos', 'tasa_pct': '% Conversion'})
fin_row = escribir(ws1, por_mes_out, start_row=7, col_fin=4, col_color=AZUL2)

titulo(ws1, fin_row + 2, 'ETAPA DE LA VENTA ASOCIADA (de los convertidos)', col_fin=3, color=VERDE)
etapa_df = convertidos['etapa_venta'].value_counts().reset_index()
etapa_df.columns = ['Etapa Venta', 'Cantidad']
escribir(ws1, etapa_df, start_row=fin_row + 3, col_fin=3, col_color=VERDE)

chart = BarChart(); chart.type = 'col'; chart.title = 'Leads de Compra vs Convertidos por Mes'
chart.style = 10; chart.width = 22; chart.height = 12
d_ref = Reference(ws1, min_col=2, max_col=3, min_row=7, max_row=7 + len(por_mes_out))
c_ref = Reference(ws1, min_col=1, min_row=8, max_row=7 + len(por_mes_out))
chart.add_data(d_ref, titles_from_data=True); chart.set_categories(c_ref)
ws1.add_chart(chart, 'F6')

# HOJA 1b — Segmentacion por categoria y urgencia
ws1b = wb.create_sheet('Segmentacion Cliente'); ws1b.sheet_view.showGridLines = False
titulo(ws1b, 1, 'CONVERSION POR CATEGORIA DEL CLIENTE (interes de Americar en el auto)', col_fin=6, color=NARANJ)
cat_out = por_categoria.rename(columns={
    'categoria_cliente': 'Categoria Cliente', 'total': 'Leads', 'convertidos': 'Convertidos',
    'tasa_pct': '% Conversion', 'con_vpp_si': 'Con VPP=Si', 'pct_del_total_leads': '% del Total Leads'})
fin_cat = escribir(ws1b, cat_out, start_row=2, col_fin=6, col_color=NARANJ)

chart_cat = BarChart(); chart_cat.type = 'col'; chart_cat.title = '% Conversion por Categoria del Cliente'
chart_cat.style = 10; chart_cat.width = 20; chart_cat.height = 11
d_ref = Reference(ws1b, min_col=4, min_row=2, max_row=fin_cat - 1)
c_ref = Reference(ws1b, min_col=1, min_row=3, max_row=fin_cat - 1)
chart_cat.add_data(d_ref, titles_from_data=True); chart_cat.set_categories(c_ref)
ws1b.add_chart(chart_cat, 'H2')

titulo(ws1b, fin_cat + 2, 'CONVERSION POR URGENCIA DE VENTA DECLARADA POR EL CLIENTE', col_fin=6, color=AZUL2)
urg_out = por_urgencia.rename(columns={
    'urgencia_venta': 'Urgencia de Venta', 'total': 'Leads', 'convertidos': 'Convertidos',
    'tasa_pct': '% Conversion', 'con_vpp_si': 'Con VPP=Si', 'pct_del_total_leads': '% del Total Leads'})
fin_urg = escribir(ws1b, urg_out, start_row=fin_cat + 3, col_fin=6, col_color=AZUL2)

chart_urg = BarChart(); chart_urg.type = 'col'; chart_urg.title = '% Conversion por Urgencia de Venta'
chart_urg.style = 10; chart_urg.width = 20; chart_urg.height = 11
d_ref2 = Reference(ws1b, min_col=4, min_row=fin_cat + 3, max_row=fin_urg - 1)
c_ref2 = Reference(ws1b, min_col=1, min_row=fin_cat + 4, max_row=fin_urg - 1)
chart_urg.add_data(d_ref2, titles_from_data=True); chart_urg.set_categories(c_ref2)
ws1b.add_chart(chart_urg, 'H' + str(fin_cat + 3))

titulo(ws1b, fin_urg + 2, 'DOBLE VALOR — Leads categoria Alta/Muy Alta que ademas compraron', col_fin=4, color=VERDE)
dv = pd.DataFrame([{
    'Leads Alta/Muy Alta': len(alto_valor), 'Convertidos': len(alto_valor_conv),
    '% Conversion': round(len(alto_valor_conv) / max(len(alto_valor), 1) * 100, 2),
    'Con VPP=Si': alto_valor_vpp,
}])
escribir(ws1b, dv, start_row=fin_urg + 3, col_fin=4, col_color=VERDE)
for ci in range(1, 7):
    ws1b.column_dimensions[get_column_letter(ci)].width = 20

# HOJA 1c — Venta concretada vs no concretada, y Nuevos vs Usados
ws1c = wb.create_sheet('Concretada · Nuevos-Usados'); ws1c.sheet_view.showGridLines = False
titulo(ws1c, 1, 'DE LOS CONVERTIDOS: VENTA CONCRETADA (Facturado/Entrega) vs OPORTUNIDAD ABIERTA SIN CONCRETAR', col_fin=5, color=ROJO)
rv_out = resultado_venta_tbl.rename(columns={
    'resultado_venta': 'Resultado', 'leads': 'Leads', 'con_vpp_si': 'Con VPP=Si',
    'pct_de_convertidos': '% de los Convertidos', 'pct_del_total_leads': '% del Total Leads Compra'})
fin_rv = escribir(ws1c, rv_out, start_row=2, col_fin=5, col_color=ROJO)

titulo(ws1c, fin_rv + 2, 'DE LAS VENTAS CONCRETADAS (Facturado/Entrega): NUEVOS vs USADOS, VPP y FINANCIAMIENTO', col_fin=7, color=AZUL)
nvu_out = nuevos_vs_usados.rename(columns={
    'necesidad_venta': 'Linea', 'autos_vendidos': 'Autos Vendidos', 'con_vpp_si': 'Con VPP=Si',
    'pct_de_ventas_concretadas': '% de Ventas Concretadas', 'con_financiamiento_si': 'Con Financiamiento=Si',
    'pct_vpp_dentro_linea': '% VPP dentro de la Linea', 'pct_financiamiento_dentro_linea': '% Financiamiento dentro de la Linea'})
fin_nvu = escribir(ws1c, nvu_out, start_row=fin_rv + 3, col_fin=7, col_color=AZUL)

chart_nvu = BarChart(); chart_nvu.type = 'col'; chart_nvu.title = 'Autos Vendidos a clientes que tasaron — Nuevos vs Usados'
chart_nvu.style = 10; chart_nvu.width = 18; chart_nvu.height = 10
d_ref3 = Reference(ws1c, min_col=2, min_row=fin_rv + 3, max_row=fin_nvu - 1)
c_ref3 = Reference(ws1c, min_col=1, min_row=fin_rv + 4, max_row=fin_nvu - 1)
chart_nvu.add_data(d_ref3, titles_from_data=True); chart_nvu.set_categories(c_ref3)
ws1c.add_chart(chart_nvu, 'F' + str(fin_rv + 2))

titulo(ws1c, fin_nvu + 2, 'DE LOS QUE COMPRARON DE VERDAD: CATEGORIA DEL CLIENTE EN EL LEAD DE COMPRA', col_fin=4, color=NARANJ)
cat_conc_out = categoria_concretadas.rename(columns={
    'categoria_cliente': 'Categoria Cliente', 'clientes': 'Clientes', 'con_vpp_si': 'Con VPP=Si',
    'pct_de_concretadas': '% de Concretadas'})
fin_cat_conc = escribir(ws1c, cat_conc_out, start_row=fin_nvu + 3, col_fin=4, col_color=NARANJ)

titulo(ws1c, fin_cat_conc + 2, 'DE LOS QUE COMPRARON DE VERDAD: ORIGEN DECLARADO EN LA VENTA', col_fin=4, color=AZUL2)
origen_conc_out = origen_concretadas.rename(columns={
    'origen_venta': 'Origen Venta', 'autos_vendidos': 'Autos Vendidos', 'con_vpp_si': 'Con VPP=Si',
    'pct_de_concretadas': '% de Concretadas'})
escribir(ws1c, origen_conc_out, start_row=fin_cat_conc + 3, col_fin=4, col_color=AZUL2)
for ci in range(1, 6):
    ws1c.column_dimensions[get_column_letter(ci)].width = 22

# HOJA 2 — Detalle convertidos
ws2 = wb.create_sheet('Convertidos'); ws2.sheet_view.showGridLines = False
titulo(ws2, 1, 'DETALLE — Leads de compra convertidos en venta posterior', col_fin=12, color=VERDE)
det = convertidos[['fecha', 'cliente', 'rut', 'telefono', 'patente', 'sucursal', 'mes',
                    'categoria_cliente', 'urgencia_venta',
                    'fecha_venta', 'etapa_venta', 'resultado_venta', 'necesidad_venta', 'origen_venta', 'vpp_venta',
                    'financiamiento_venta', 'sucursal_venta',
                    'dias_a_conversion', 'metodo_match']].copy()
det['fecha'] = det['fecha'].dt.strftime('%d/%m/%Y')
det['fecha_venta'] = det['fecha_venta'].dt.strftime('%d/%m/%Y')
det = det.sort_values('dias_a_conversion')
det.columns = ['Fecha Lead Compra', 'Cliente', 'RUT', 'Telefono', 'Patente Tasada', 'Sucursal Compra',
               'Mes Lead', 'Categoria Cliente', 'Urgencia Venta',
               'Fecha Venta', 'Etapa Venta', 'Resultado', 'Linea (Nuevos/Usados)', 'Origen Venta', 'VPP',
               'Financiamiento', 'Sucursal Venta',
               'Dias a Conversion', 'Match por']
escribir(ws2, det, start_row=2, col_fin=19, col_color=VERDE)

# HOJA 3 — Muestra de no convertidos (para revision, limitado a 3000 filas por tamano)
ws3 = wb.create_sheet('No Convertidos (muestra)'); ws3.sheet_view.showGridLines = False
titulo(ws3, 1, 'MUESTRA — Leads de compra SIN venta posterior detectada (primeros 3000)', col_fin=8, color=ROJO)
no_conv = compras[~compras['asignado']][['fecha', 'cliente', 'rut', 'telefono', 'patente', 'sucursal', 'mes']].copy().head(3000)
no_conv['fecha'] = no_conv['fecha'].dt.strftime('%d/%m/%Y')
no_conv.columns = ['Fecha Lead Compra', 'Cliente', 'RUT', 'Telefono', 'Patente Tasada', 'Sucursal', 'Mes Lead']
escribir(ws3, no_conv, start_row=2, col_fin=7, col_color=ROJO)

wb.save(output)
print(f'\n[OK] Excel guardado: {output}')
