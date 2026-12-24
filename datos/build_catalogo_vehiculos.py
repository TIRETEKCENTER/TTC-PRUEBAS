#!/usr/bin/env python3
r"""Convierte el Excel del Catálogo Maestro de Vehículos en datos/catalogo_vehiculos.json (Urbiola Llantas).

Uso (en la carpeta del repositorio):
    python build_catalogo_vehiculos.py catalogo_vehiculos.xlsx
    python build_catalogo_vehiculos.py catalogo_vehiculos.xlsx --salida datos\catalogo_vehiculos.json --historial kiosko\vehiculos.js

Qué hace:
  1. Revisa cada fila: medida bien escrita, índice de carga, tipo (P / C / LT) congruente con la medida,
     años, versiones repetidas y que cada equivalente quede dentro del ±3 % de diámetro y sea de carga
     si el vehículo pide carga.
  2. Si hay ERRORES no genera nada y te dice en qué fila. Las ADVERTENCIAS no detienen.
  3. Genera el JSON agrupado por generación (ID) con sus versiones, alias y reglas.
  4. Si le pasas el historial (vehiculos.js), cruza los nombres capturados a mano con los alias y deja
     el reporte reporte_cruce_historial.txt (qué vehículos del historial sí empataron y cuáles no).
Necesita: pip install openpyxl
"""
import sys, os, re, json, math, argparse, unicodedata, datetime

try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit('Falta openpyxl. Instálalo con:  pip install openpyxl')

COLS = ['ID', 'Marca', 'Modelo', 'Segmento', 'Año desde', 'Año hasta', 'Versión', 'Medida OEM', 'Índice de carga',
        'Velocidad', 'Tipo', 'Equivalentes', 'Alias del modelo', 'Verificado', 'Fuente de verificación', 'Notas']
SEGMENTOS = {'pickup', 'carga', 'van', 'suv', 'auto'}
VELOCIDADES = set('LMNPQRSTUHVWYZ')
RE_MED = re.compile(r'^(LT)?(\d{3})(?:/(\d{2}))?R(\d{2}(?:\.5)?)(C)?$')


def norm(t):
    """Mayúsculas, sin acentos, solo letras y números (para empatar nombres mal escritos)."""
    t = unicodedata.normalize('NFKD', str(t or '')).encode('ascii', 'ignore').decode()
    return re.sub(r'[^A-Z0-9]', '', t.upper())


def lista(t):
    return [x.strip() for x in str(t or '').split('|') if x.strip()]


def limpia_medida(t):
    return re.sub(r'\s+', '', str(t or '').upper()).replace('ZR', 'R')


def partes(med):
    m = RE_MED.match(med)
    if not m:
        return None
    lt, ancho, perfil, rin, c = m.groups()
    perfil = int(perfil) if perfil else 82          # "195R15C" sin perfil = 82 % (medida métrica comercial)
    rin_f = float(rin)
    diam = int(ancho) * perfil / 100 * 2 + rin_f * 25.4
    tipo = 'LT' if lt else ('C' if c else 'P')
    return {'ancho': int(ancho), 'perfil': perfil, 'rin': rin, 'diam': diam, 'tipo': tipo}


def carga_num(t):
    m = re.match(r'^\s*(\d{2,3})(?:\s*/\s*(\d{2,3}))?\s*$', str(t or ''))
    return (int(m.group(1)), m.group(2)) if m else (None, None)


def main():
    ap = argparse.ArgumentParser(description='Excel del catálogo de vehículos -> JSON')
    ap.add_argument('excel')
    ap.add_argument('--salida', default=os.path.join('datos', 'catalogo_vehiculos.json'))
    ap.add_argument('--historial', default=None, help='vehiculos.js del kiosko (opcional)')
    a = ap.parse_args()

    wb = load_workbook(a.excel, data_only=True)
    for hoja in ('Vehiculos', 'Marcas', 'Reglas'):
        if hoja not in wb.sheetnames:
            sys.exit('El Excel no tiene la pestaña "%s".' % hoja)
    ws = wb['Vehiculos']
    enc = [str(c.value or '').strip() for c in ws[1]][:len(COLS)]
    if enc != COLS:
        sys.exit('Los encabezados de "Vehiculos" no coinciden. Deben ser:\n  ' + ' | '.join(COLS))

    # Reglas
    reglas = {}
    for r in wb['Reglas'].iter_rows(min_row=2, values_only=True):
        if r and r[0]:
            reglas[str(r[0]).strip()] = r[1]
    pct = float(reglas.get('diametro_pct', 3) or 3)

    # Marcas
    marcas = {}
    for r in wb['Marcas'].iter_rows(min_row=2, values_only=True):
        if r and r[0]:
            marcas[str(r[0]).strip()] = lista(r[1]) or [str(r[0]).strip().upper()]

    errores, avisos, gens, vistos = [], [], {}, set()
    for n, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        r = list(r[:len(COLS)]) + [None] * (len(COLS) - len(r[:len(COLS)]))
        if not any(r):
            continue
        d = dict(zip(COLS, r))
        f = 'Fila %d (%s %s %s)' % (n, d['Marca'] or '', d['Modelo'] or '', d['Versión'] or '')
        id_ = str(d['ID'] or '').strip()
        if not re.match(r'^[a-z0-9]+(?:-[a-z0-9]+)*$', id_):
            errores.append(f + ': ID vacío o con mayúsculas/espacios (usa minúsculas y guiones).')
        for k in ('Marca', 'Modelo', 'Versión', 'Medida OEM', 'Índice de carga', 'Tipo'):
            if not str(d[k] or '').strip():
                errores.append(f + ': falta "%s".' % k)
        marca = str(d['Marca'] or '').strip()
        if marca and marca not in marcas:
            avisos.append(f + ': la marca "%s" no está en la pestaña Marcas (se usará sin alias).' % marca)
        seg = str(d['Segmento'] or '').strip().lower()
        if seg not in SEGMENTOS:
            errores.append(f + ': segmento "%s" no válido (%s).' % (seg, ', '.join(sorted(SEGMENTOS))))
        try:
            a1, a2 = int(d['Año desde']), int(d['Año hasta'])
            if not (1990 <= a1 <= a2 <= datetime.date.today().year + 2):
                errores.append(f + ': años fuera de rango (%s–%s).' % (a1, a2))
        except (TypeError, ValueError):
            errores.append(f + ': "Año desde" y "Año hasta" deben ser números.')
            a1 = a2 = None
        med = limpia_medida(d['Medida OEM'])
        p = partes(med)
        if not p:
            errores.append(f + ': medida "%s" mal escrita (ej. 255/70R16, 195R15C, LT265/70R17).' % d['Medida OEM'])
        tipo = str(d['Tipo'] or '').strip().upper()
        if tipo not in ('P', 'C', 'LT'):
            errores.append(f + ': tipo "%s" no válido (P, C o LT).' % tipo)
        elif p and p['tipo'] != tipo:
            errores.append(f + ': la medida %s es tipo %s pero la fila dice %s.' % (med, p['tipo'], tipo))
        c1, c2 = carga_num(d['Índice de carga'])
        if c1 is None:
            errores.append(f + ': índice de carga "%s" no válido (ej. 111 o 110/108).' % d['Índice de carga'])
        elif tipo in ('C', 'LT') and not c2:
            avisos.append(f + ': llanta %s normalmente lleva carga sencilla/doble (ej. 110/108).' % tipo)
        vel = str(d['Velocidad'] or '').strip().upper()
        if vel and vel not in VELOCIDADES:
            errores.append(f + ': índice de velocidad "%s" no válido.' % vel)
        ver = str(d['Versión'] or '').strip()
        clave = (id_, norm(ver))
        if clave in vistos:
            errores.append(f + ': versión repetida dentro del mismo ID.')
        vistos.add(clave)
        eqs = []
        for e in lista(d['Equivalentes']):
            em = limpia_medida(e); ep = partes(em)
            if not ep:
                errores.append(f + ': equivalente "%s" mal escrito.' % e); continue
            if p:
                if ep['rin'] != p['rin']:
                    avisos.append(f + ': equivalente %s cambia de rin (%s -> %s); solo si el cliente cambia rines.' % (em, p['rin'], ep['rin']))
                dif = (ep['diam'] - p['diam']) / p['diam'] * 100
                if abs(dif) > pct:
                    avisos.append(f + ': equivalente %s difiere %.1f %% de diámetro (máximo %.0f %%).' % (em, dif, pct))
                if tipo in ('C', 'LT') and ep['tipo'] == 'P':
                    errores.append(f + ': el vehículo pide llanta de carga (%s) y el equivalente %s es de pasajero.' % (tipo, em))
            eqs.append({'medida': em, 'dif_diametro_pct': round((ep['diam'] - p['diam']) / p['diam'] * 100, 1) if p else None})
        verif = str(d['Verificado'] or '').strip().lower() in ('sí', 'si', 's', 'x', 'true', '1')
        g = gens.setdefault(id_, {'id': id_, 'marca': marca, 'modelo': str(d['Modelo'] or '').strip(), 'segmento': seg,
                                  'anios': [a1, a2], 'alias': [], 'versiones': []})
        if (g['marca'], g['modelo'], g['anios']) != (marca, str(d['Modelo'] or '').strip(), [a1, a2]):
            errores.append(f + ': el ID %s ya existe con otra marca/modelo/años; cada generación debe tener su propio ID.' % id_)
        for al in [str(d['Modelo'] or '')] + lista(d['Alias del modelo']):
            if al and al.upper() not in [x.upper() for x in g['alias']]:
                g['alias'].append(al.upper())
        g['versiones'].append({
            'nombre': ver,
            'oem': {'medida': med, 'carga': str(d['Índice de carga']).replace(' ', ''), 'carga_min': c1,
                    'velocidad': vel, 'tipo': tipo, 'diametro_mm': round(p['diam']) if p else None, 'rin': p['rin'] if p else None},
            'requiere_carga': tipo in ('C', 'LT'),
            'equivalentes': eqs,
            'verificado': verif,
            'fuente_verificacion': str(d['Fuente de verificación'] or '').strip(),
            'notas': str(d['Notas'] or '').strip()})

    print('Revisión del Excel: %d generaciones, %d versiones.' % (len(gens), sum(len(g['versiones']) for g in gens.values())))
    for x in avisos:
        print('  ⚠️ ', x)
    if errores:
        print('\n❌ %d ERROR(ES). No se generó el JSON:' % len(errores))
        for x in errores:
            print('  ❌', x)
        sys.exit(1)

    vehiculos = sorted(gens.values(), key=lambda g: (g['marca'], g['modelo'], g['anios'][0]))
    for g in vehiculos:
        g['verificado'] = all(v['verificado'] for v in g['versiones'])
        g['alias_norm'] = sorted({norm(x) for x in g['alias']}, key=len, reverse=True)
    out = {
        'version': datetime.date.today().isoformat(),
        'fuente': 'Catálogo maestro Urbiola – equipo original (OEM) México',
        'nota': 'Confirmar siempre con la etiqueta del poste de la puerta del conductor',
        'reglas_equivalencia': {
            'diametro_pct': pct,
            'ancho_mm': float(reglas.get('ancho_mm', 10) or 10),
            'carga_minima': str(reglas.get('carga_minima', 'igual_o_mayor')),
            'carga_sin_pasajero': str(reglas.get('carga_sin_pasajero', 'Sí')).lower() in ('sí', 'si')},
        'marcas': [{'marca': m, 'alias': al, 'alias_norm': sorted({norm(x) for x in al + [m]}, key=len, reverse=True)} for m, al in sorted(marcas.items())],
        'vehiculos': vehiculos}
    os.makedirs(os.path.dirname(os.path.abspath(a.salida)), exist_ok=True)
    with open(a.salida, 'w', encoding='utf-8') as fh:
        json.dump(out, fh, ensure_ascii=False, indent=1)
    sin = sum(1 for g in vehiculos for v in g['versiones'] if not v['verificado'])
    print('\n✅ Generado %s (%d KB). Versiones sin verificar: %d.' % (a.salida, os.path.getsize(a.salida) // 1024, sin))

    if a.historial:
        cruce(out, a.historial)


def emparejar(out, marca, modelo):
    """Misma lógica que usará la app: marca por alias y modelo por el alias más largo que empate."""
    nm, nmod = norm(marca), norm(modelo)
    marca_ok = None
    for m in out['marcas']:
        if nm in m['alias_norm']:
            marca_ok = m['marca']; break
    cands = [g for g in out['vehiculos'] if (marca_ok is None or g['marca'] == marca_ok)]
    mejor, largo = [], 0
    for g in cands:
        for al in g['alias_norm']:
            if not al:
                continue
            if nmod == al or (len(al) >= 3 and (nmod.startswith(al) or al in nmod)):
                L = len(al) + (100 if nmod == al else 0)
                if L > largo:
                    mejor, largo = [g], L
                elif L == largo and g not in mejor:
                    mejor.append(g)
                break
    # todas las generaciones del mismo modelo
    if mejor:
        mods = {(g['marca'], g['modelo']) for g in mejor}
        return [g for g in out['vehiculos'] if (g['marca'], g['modelo']) in mods]
    return []


def traslapa(gens, anios):
    """¿Los años del historial (ej. '2005–2015') se cruzan con alguna generación del catálogo?"""
    ys = [int(y) for y in re.findall(r'\d{4}', str(anios))]
    if not ys:
        return True
    a, b = min(ys), max(ys)
    return any(g['anios'][0] <= b and a <= g['anios'][1] for g in gens)


def cruce(out, ruta):
    txt = open(ruta, encoding='utf-8').read()
    m = re.search(r'var VEHICULOS\s*=\s*(\[.*\])\s*;?', txt, re.S)
    if not m:
        print('No se encontró "var VEHICULOS" en', ruta); return
    hist = json.loads(m.group(1))
    si, no, otros, inst_si, inst_no = [], [], [], 0, 0
    for h in hist:
        marca, modelo, anios, medidas, inst = h[0], h[1], h[2], h[3], h[4]
        g = emparejar(out, marca, modelo)
        if g and not traslapa(g, anios):
            otros.append((marca, modelo, anios, inst, sorted({x['modelo'] + ' %d–%d' % tuple(x['anios']) for x in g}))); inst_no += inst
        elif g:
            si.append((marca, modelo, anios, inst, sorted({x['modelo'] for x in g}))); inst_si += inst
        else:
            no.append((marca, modelo, anios, inst)); inst_no += inst
    rep = ['CRUCE DEL HISTORIAL (vehiculos.js) CON EL CATÁLOGO MAESTRO — %s' % datetime.date.today().isoformat(), '',
           'Vehículos del historial: %d (%d instalaciones)' % (len(hist), inst_si + inst_no),
           'Empatan con el catálogo: %d vehículos (%d instalaciones, %.0f %%)' % (len(si), inst_si, 100 * inst_si / max(1, inst_si + inst_no)),
           'Empata el nombre pero son años de otra generación: %d' % len(otros),
           'No empatan: %d vehículos — agregar el vehículo al Excel o un alias' % len(no), '',
           '=== SÍ EMPATAN ===']
    rep += ['  %-12s %-22s %-11s %3d inst.  ->  %s' % (a, b, c, d, ', '.join(e)) for a, b, c, d, e in sorted(si, key=lambda x: -x[3])]
    rep += ['', '=== EMPATA EL NOMBRE PERO NO LOS AÑOS (generación anterior; no se muestra) ===']
    rep += ['  %-12s %-22s %-11s %3d inst.  (catálogo: %s)' % (a, b, c, d, ', '.join(e)) for a, b, c, d, e in sorted(otros, key=lambda x: -x[3])]
    rep += ['', '=== NO EMPATAN (ordenados por instalaciones) ===']
    rep += ['  %-12s %-22s %-11s %3d inst.' % (a, b, c, d) for a, b, c, d in sorted(no, key=lambda x: -x[3])]
    with open('reporte_cruce_historial.txt', 'w', encoding='utf-8') as fh:
        fh.write('\n'.join(rep) + '\n')
    print('📋 Cruce con el historial: %d de %d vehículos empatan (%d %% de las instalaciones). Detalle en reporte_cruce_historial.txt'
          % (len(si), len(hist), round(100 * inst_si / max(1, inst_si + inst_no))))


if __name__ == '__main__':
    main()
