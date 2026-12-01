#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""KiCad 10: Excel -> simbolos nuevos VACIOS con metadatos, sin copiar pines.

No usa bibliotecas base ni modifica esquematicos. En simbolos existentes
solo COMPLETA campos ausentes o vacios: preserva pines, dibujo y valores.
Python 3.10+, solo biblioteca estandar.
"""
from __future__ import annotations
import argparse
import csv
import json
import re
import shutil
import sys
import tempfile
from datetime import datetime
from pathlib import Path
from posixpath import normpath
from xml.etree import ElementTree as ET
from zipfile import ZipFile

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
REQUIRED = {'SymbolName'}
SKIP_COLUMNS = {'SymbolName', 'BaseLibrary', 'BaseSymbol'}
CORE = ('Reference', 'Value', 'Footprint', 'Datasheet', 'Description')
DEFAULT_CUSTOM = ('Manufacturer', 'Manufacturer Part Number', 'Supplier',
                  'Supplier Part Number', 'MPS PN', 'FARNELL', 'MOUSER',
                  'DIGIKEY', 'Package', 'NoMounted', 'Notes')
LIB_HEADER = '(kicad_symbol_lib\n\t(version 20231120)\n\t(generator "kicad_symbol_editor")\n)\n'


def xlsx_rows(file: Path, sheet: str):
    with ZipFile(file) as z:
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            xml = ET.fromstring(z.read('xl/sharedStrings.xml'))
            shared = [''.join((n.text or '') for n in si.findall('.//m:t', NS))
                      for si in xml.findall('m:si', NS)]
        workbook = ET.fromstring(z.read('xl/workbook.xml'))
        sheets = workbook.findall('m:sheets/m:sheet', NS)
        entry = next((s for s in sheets if s.get('name') == sheet), None)
        if entry is None:
            raise ValueError(f'Hoja {sheet!r} no encontrada. Disponibles: '
                             + ', '.join(s.get('name', '') for s in sheets))
        rel_id = entry.get('{' + NS['r'] + '}id')
        rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        target = next((e.get('Target') for e in rels if e.get('Id') == rel_id), None)
        if not target:
            raise ValueError('No se pudo resolver el archivo de la hoja')
        loc = target.lstrip('/') if target.startswith('/') else normpath('xl/' + target)
        xml = ET.fromstring(z.read(loc))
        allrows = []
        for row in xml.findall('m:sheetData/m:row', NS):
            cells = {}
            for c in row.findall('m:c', NS):
                ref = re.match(r'[A-Z]+', c.get('r', ''))
                if not ref:
                    continue
                col = 0
                for x in ref.group():
                    col = col * 26 + ord(x) - 64
                if c.get('t') == 'inlineStr':
                    v = ''.join(t.text or '' for t in c.findall('.//m:t', NS))
                else:
                    val = c.find('m:v', NS)
                    if c.find('m:f', NS) is not None and val is None:
                        raise ValueError(f'Formula sin valor cacheado en {c.get("r")}; abre y guarda en Excel')
                    v = val.text or '' if val is not None else ''
                    if c.get('t') == 's' and v:
                        v = shared[int(v)]
                cells[col] = str(v).strip()
            allrows.append((int(row.get('r', '0')), cells))
    if not allrows:
        raise ValueError('Hoja vacia')
    headings = {col: value.lstrip('\ufeff') for col, value in allrows[0][1].items() if value}
    if len(set(headings.values())) != len(headings):
        raise ValueError('Encabezados Excel duplicados')
    missing = REQUIRED - set(headings.values())
    if missing:
        raise ValueError('Falta columna obligatoria: ' + ', '.join(missing))
    return [(line, {name: cols.get(col, '') for col, name in headings.items()})
            for line, cols in allrows[1:] if any(v for v in cols.values())]


def q(value: str) -> str:
    return value.replace('\\', '\\\\').replace('"', '\\"').replace('\r', '').replace('\n', '\\n')


def unq(value: str) -> str:
    return re.sub(r'\\([\\"n])', lambda m: '\n' if m.group(1) == 'n' else m.group(1), value)


def direct_blocks(source: str, tag: str, parent_depth: int):
    depth = 0
    quote = False
    esc = False
    start = None
    result = []
    for i, char in enumerate(source):
        if quote:
            if esc:
                esc = False
            elif char == '\\':
                esc = True
            elif char == '"':
                quote = False
            continue
        if char == '"':
            quote = True
        elif char == '(':
            if depth == parent_depth and re.match(r'\(' + re.escape(tag) + r'(?=\s|\))', source[i:i+len(tag)+3]):
                start = i
            depth += 1
        elif char == ')':
            depth -= 1
            if depth < 0:
                raise ValueError('Parentesis desequilibrados')
            if depth == parent_depth and start is not None:
                result.append((start, i+1, source[start:i+1]))
                start = None
    if depth != 0 or quote:
        raise ValueError('Archivo .kicad_sym con sintaxis desequilibrada')
    return result


def symbol_id(block: str) -> str:
    m = re.match(r'\(symbol\s+"((?:\\.|[^"\\])*)"', block)
    if not m:
        raise ValueError('Simbolo sin nombre valido')
    return unq(m.group(1))


def library_symbols(source: str):
    items = direct_blocks(source, 'symbol', 1)
    names = [symbol_id(b) for _, _, b in items]
    if len(names) != len(set(names)):
        raise ValueError('Biblioteca contiene simbolos duplicados')
    return {symbol_id(b): b for _, _, b in items}, items


def property_entries(block: str):
    result = {}
    pattern = re.compile(r'^\(property\s+"((?:\\.|[^"\\])*)"\s+"((?:\\.|[^"\\])*)"')
    for a, b, item in direct_blocks(block, 'property', 1):
        match = pattern.match(item)
        if match:
            result[unq(match.group(1))] = (a, b, item, match)
    return result


def field_text(name: str, value: str, ypos: float, visible=False) -> str:
    hidden = '' if visible else ' (hide yes)'
    return (f'\n\t\t(property "{q(name)}" "{q(value)}" '
            f'(at 0 {ypos:g} 0) (effects (font (size 1.27 1.27))){hidden})')


def infer_reference(row: dict) -> str:
    raw = row.get('Reference', '').strip()
    if raw:
        return re.sub(r'[0-9?*]+$', '', raw).upper() or raw.upper()
    material = ' '.join(row.get(k, '') for k in ('Description', 'Footprint', 'SymbolName', 'Package')).casefold()
    if re.search(r'\b(resistor|resistencia)\b|resistor_smd|^r_', material): return 'R'
    if re.search(r'\b(capacitor|condensador)\b|capacitor_smd|^c_', material): return 'C'
    if re.search(r'\b(inductor|bobina)\b|inductor_smd|^l_', material): return 'L'
    if re.search(r'\b(led|light.emitting)\b|led_smd', material): return 'D'
    if re.search(r'\b(mosfet|transistor)\b|transistor_', material): return 'Q'
    if re.search(r'\b(connector|conector)\b|connector_', material): return 'J'
    if re.search(r'\b(diode|diodo)\b|diode_', material): return 'D'
    return 'U'  # A revisar manualmente: no implica tener pinout verificado.


def new_symbol(name: str, fields: dict, compact=False) -> str:
    default_val = fields.get('Value', '').strip() or name
    ref = fields.get('Reference', '').strip() or 'U'
    fields = dict(fields, Reference=ref, Value=default_val)
    entries = [field_text('Reference', fields['Reference'], 2.54, True),
               field_text('Value', fields['Value'], -2.54, True)]
    for idx, key in enumerate(('Footprint', 'Datasheet', 'Description', *DEFAULT_CUSTOM)):
        if key in CORE or not compact or key in fields:
            entries.append(field_text(key, fields.get(key, ''), -5.08-idx*1.27))
    extras = sorted(k for k in fields if k not in {*(CORE), *DEFAULT_CUSTOM})
    for idx, key in enumerate(extras, start=len(entries)):
        entries.append(field_text(key, fields[key], -5.08-idx*1.27))
    # Unidad vacia: sin formas ni pines. KiCad permite editarla posteriormente.
    return (f'\t(symbol "{q(name)}"\n\t\t(pin_names (offset 0))\n'
            '\t\t(in_bom yes)\n\t\t(on_board yes)'
            + ''.join(entries)
            + f'\n\t\t(symbol "{q(name)}_1_1")\n\t)')


def add_missing_fields(block: str, fields: dict):
    current = property_entries(block)
    additions = []
    for field, val in fields.items():
        if field in current:
            # Never overwrite nonempty data, and never change graphics/pins.
            a, b, original, match = current[field]
            if val and not unq(match.group(2)).strip():
                s, e = match.span(2)
                block = block[:a] + original[:s] + q(val) + original[e:] + block[b:]
                current = property_entries(block)
                additions.append(field)
        else:
            additions.append(field)
            # Added metadata are hidden, except obligatory Reference/Value.
            block = block[:-1] + field_text(field, val, -10-len(additions)*1.27,
                            field in ('Reference', 'Value')) + '\n\t)'
            current = property_entries(block)
    return block, additions


def build_library(source: str, updates: dict, compact=False):
    existing, blocks = library_symbols(source)
    updated = {}
    changes = {}
    for name, fields in updates.items():
        if name in existing:
            updated[name], added = add_missing_fields(existing[name], fields)
            changes[name] = ('COMPLETED' if added else 'UNCHANGED', ','.join(added))
        else:
            updated[name] = new_symbol(name, fields, compact=compact)
            changes[name] = ('CREATED', 'empty symbol; pins/drawing pending')
    out = source
    for a, b, item in reversed(blocks):
        name = symbol_id(item)
        if name in updated and updated[name] != item:
            out = out[:a] + updated[name] + out[b:]
    new_items = [updated[name] for name in updates if name not in existing]
    if new_items:
        pos = out.rfind(')')
        if pos == -1:
            raise ValueError('Cabecera de biblioteca invalida')
        out = out[:pos] + '\n' + '\n'.join(new_items) + '\n' + out[pos:]
    library_symbols(out)
    return out, changes


def load_library(path: Path):
    if not path.exists():
        return LIB_HEADER
    data = path.read_text(encoding='utf-8-sig')
    if not re.match(r'^\s*\(kicad_symbol_lib\s', data):
        raise ValueError('No es una biblioteca KiCad valida')
    if re.search(r'^(<<<<<<< |=======\s*$|>>>>>>> )', data, re.MULTILINE):
        raise ValueError('Resuelve los conflictos de Git en la biblioteca antes de importarla')
    library_symbols(data)
    return data


def atomic_write(path: Path, value: str):
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile('w', encoding='utf-8', newline='\n',
                                     dir=path.parent, prefix='._symbols_', suffix='.tmp',
                                     delete=False) as t:
        t.write(value)
        temporary = Path(t.name)
    try:
        temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('excel', type=Path, help='Excel .xlsx de componentes')
    ap.add_argument('output', type=Path, help='Biblioteca .kicad_sym a crear/actualizar')
    ap.add_argument('--manual', action='store_true', help='Leer filas JSON desde stdin')
    ap.add_argument('--sheet', default='Components', help='Hoja Excel (default: Components)')
    ap.add_argument('--source', type=Path, help='Biblioteca origen opcional, si la salida aun no existe')
    ap.add_argument('--dry-run', action='store_true', help='Simular sin modificar archivos')
    ap.add_argument('--report', type=Path, help='CSV de auditoria opcional')
    args = ap.parse_args()
    try:
        if not args.manual and not args.excel.is_file():
            raise FileNotFoundError(f'Excel no encontrado: {args.excel}')
        if args.output.exists() and args.source and args.source.resolve() != args.output.resolve():
            print('AVISO: la biblioteca de salida ya existe; se prioriza su contenido para preservar tus dibujos')
        source = args.output if args.output.exists() else (args.source or args.output)
        data = load_library(source)
        if args.manual:
            rows = json.load(sys.stdin)
            if not isinstance(rows, list) or not rows or any(
                not isinstance(row, dict) or any(not isinstance(value, str) for value in row.values())
                for row in rows
            ):
                raise ValueError('Añade al menos una fila válida a la tabla')
            excel = enumerate(rows, start=1)
        else:
            excel = xlsx_rows(args.excel, args.sheet)
        updates = {}
        for line, row in excel:
            name = row.get('SymbolName', '').strip()
            if not name:
                raise ValueError(f'Fila {line}: falta SymbolName')
            if ':' in name or '\n' in name or '"' in name:
                raise ValueError(f'Fila {line}: nombre de simbolo no permitido: {name!r}')
            if name in updates:
                raise ValueError(f'Fila {line}: SymbolName duplicado: {name}')
            fields = {k: v for k, v in row.items() if k not in SKIP_COLUMNS}
            fields['Reference'] = infer_reference(row)
            fields['Value'] = row.get('Value', '').strip() or name
            if args.manual:
                fields = {k: v for k, v in fields.items() if v}
            else:
                for key in (*CORE, *DEFAULT_CUSTOM):
                    fields.setdefault(key, '')
            updates[name] = fields
        out, changes = build_library(data, updates, compact=args.manual)
        for name, (status, info) in changes.items():
            print(f'{status:10} {name}  {info}')
        totals = {status: sum(s == status for s, _ in changes.values()) for status in ('CREATED', 'COMPLETED', 'UNCHANGED')}
        print('RESUMEN:', ', '.join(f'{key}={value}' for key, value in totals.items()))
        if args.dry_run:
            print('DRY-RUN: no se ha escrito ningun archivo')
            return 0
        if out != data or not args.output.exists():
            if args.output.exists():
                backup = args.output.with_name(args.output.name + '.' + datetime.now().strftime('%Y%m%d_%H%M%S_%f') + '.bak')
                shutil.copy2(args.output, backup)
                print('BACKUP:', backup)
            atomic_write(args.output, out)
            print('GUARDADO:', args.output)
        else:
            print('SIN CAMBIOS: biblioteca intacta')
        if args.report:
            args.report.parent.mkdir(parents=True, exist_ok=True)
            with args.report.open('w', encoding='utf-8-sig', newline='') as f:
                w = csv.writer(f)
                w.writerow(['SymbolName', 'Status', 'Details'])
                for name, (status, info) in changes.items():
                    w.writerow([name, status, info])
            print('INFORME:', args.report)
        return 0
    except (ValueError, OSError, ET.ParseError) as e:
        print('ERROR:', e, file=sys.stderr)
        return 1


if __name__ == '__main__':
    sys.exit(main())
