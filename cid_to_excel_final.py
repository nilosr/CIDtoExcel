#!/usr/bin/env python3
"""
CID -> Excel Auxiliar  |  SIPROTEC 5 / IEC 61850
Uso: python cid_to_excel_final.py <arquivo.cid> [saida.xlsx]
Requer: pip install openpyxl

Gera um .xlsx simples com 3 abas planas (sem formatacao, sem mesclagem):
  - _Dados    : LD | LN | DO | FC | Valor | Path | Chave | DA
  - _Listas   : listas para dropdowns (col A = LDs, demais = LNs e DOs por LD)
  - Resumo    : resumo dos IEDs
"""

import sys, os, re, zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from openpyxl import Workbook

NS = 'http://www.iec.ch/61850/2003/SCL'
def fa(e,t):  return e.findall(f'.//{{{NS}}}{t}')
def f1(e,t):  return e.find(f'{{{NS}}}{t}')
def fad(e,t): return e.findall(f'{{{NS}}}{t}')

def sanitize(name):
    s = re.sub(r'[^A-Za-z0-9_]', '_', name)
    if s and s[0].isdigit(): s = 'LD_' + s
    return s[:100]

# ── Parsers ───────────────────────────────────────────────────────────────────

def build_type_maps(root):
    dtt = root.find(f'{{{NS}}}DataTypeTemplates')
    if dtt is None: return {}, {}
    do_types = {d.get('id',''): {a.get('name',''): a.get('fc','')
                for a in d.findall(f'{{{NS}}}DA')}
                for d in dtt.findall(f'{{{NS}}}DOType')}
    ln_types = {l.get('id',''): {o.get('name',''): o.get('type','')
                for o in l.findall(f'{{{NS}}}DO')}
                for l in dtt.findall(f'{{{NS}}}LNodeType')}
    return ln_types, do_types

def parse_data(root):
    ln_types, do_types = build_type_maps(root)
    flat_rows = []
    structure = defaultdict(lambda: defaultdict(lambda: defaultdict(list)))

    for ied in root.findall(f'{{{NS}}}IED'):
        ied_name = ied.get('name', '')
        for ld in fa(ied, 'LDevice'):
            ld_inst = ld.get('inst', '')
            lns_all = ([f1(ld,'LN0')] if f1(ld,'LN0') is not None else []) + fad(ld,'LN')
            for ln_elem in lns_all:
                ln_type_id = ln_elem.get('lnType', '')
                prefix = ln_elem.get('prefix', '')
                lc     = ln_elem.get('lnClass', 'LLN0')
                inst   = ln_elem.get('inst', '')
                ln_ref = f'{prefix}{lc}{inst}'
                do_map = ln_types.get(ln_type_id, {})
                for doi in fad(ln_elem, 'DOI'):
                    do_name = doi.get('name', '')
                    da_map  = do_types.get(do_map.get(do_name, ''), {})
                    for dai in fad(doi, 'DAI'):
                        da_name = dai.get('name', '')
                        val_e   = f1(dai, 'Val')
                        val     = val_e.text if val_e is not None else ''
                        fc      = da_map.get(da_name, '')
                        path    = f'{ied_name}{ld_inst}/{ln_ref}.{do_name}.{da_name}'
                        flat_rows.append([ld_inst, ln_ref, do_name, fc, val, path,
                                          f'{ld_inst}|{ln_ref}|{do_name}', da_name])
                        structure[ld_inst][ln_ref][do_name].append((da_name, fc, val, path))
                    for sdi in fad(doi, 'SDI'):
                        sdi_name = sdi.get('name', '')
                        for dai in fad(sdi, 'DAI'):
                            da_name = dai.get('name', '')
                            val_e   = f1(dai, 'Val')
                            val     = val_e.text if val_e is not None else ''
                            fc      = da_map.get(sdi_name, '')
                            da_full = f'{sdi_name}.{da_name}'
                            path    = f'{ied_name}{ld_inst}/{ln_ref}.{do_name}.{sdi_name}.{da_name}'
                            flat_rows.append([ld_inst, ln_ref, do_name, fc, val, path,
                                              f'{ld_inst}|{ln_ref}|{do_name}', da_full])
                            structure[ld_inst][ln_ref][do_name].append((da_full, fc, val, path))
                    if not fad(doi, 'DAI') and not fad(doi, 'SDI'):
                        path = f'{ied_name}{ld_inst}/{ln_ref}.{do_name}'
                        flat_rows.append([ld_inst, ln_ref, do_name, '', '', path,
                                          f'{ld_inst}|{ln_ref}|{do_name}', ''])
                        structure[ld_inst][ln_ref][do_name].append(('', '', '', path))
    return flat_rows, structure

def parse_summary(root):
    rows = []
    for ied in root.findall(f'{{{NS}}}IED'):
        name = ied.get('name', '')
        lds  = [ld.get('inst','') for ld in fa(ied,'LDevice')]
        ln_classes = sorted(set(ln.get('lnClass','') for ln in fa(ied,'LN')
                                if ln.get('lnClass','') not in ('','LPHD')))
        rows.append([
            name,
            ied.get('desc',''),
            ied.get('type',''),
            ied.get('manufacturer',''),
            ied.get('configVersion',''),
            len(lds),
            ', '.join(lds),
            len(ln_classes),
            ', '.join(ln_classes),
        ])
    return rows

# ── Escritores ────────────────────────────────────────────────────────────────

def write_dados(wb, flat_rows):
    ws = wb.create_sheet("_Dados")
    ws.append(["LD", "LN", "DO", "FC", "Valor", "Path", "Chave", "DA"])
    for row in flat_rows:
        ws.append(row)
    # Congelar cabecalho
    ws.freeze_panes = "A2"

def write_listas(wb, structure):
    ws = wb.create_sheet("_Listas")
    lds_sorted = sorted(structure.keys())

    # Linha 1: cabecalho de cada coluna (nome do named range)
    # Coluna A: lista mestre de LDs
    ws.cell(1, 1, "__LDs__")
    for i, ld in enumerate(lds_sorted, 2):
        ws.cell(i, 1, ld)

    cur_col = 2
    col_map = {}
    for ld in lds_sorted:
        lns = sorted(structure[ld].keys())
        col_map[ld] = cur_col
        ws.cell(1, cur_col, sanitize(ld))
        for i, ln in enumerate(lns, 2):
            ws.cell(i, cur_col, ln)
        cur_col += 1
        for ln in lns:
            dos = sorted(structure[ld][ln].keys())
            key = f"{ld}__{ln}"
            col_map[key] = cur_col
            ws.cell(1, cur_col, f"{sanitize(ld)}__{sanitize(ln)}")
            for i, do in enumerate(dos, 2):
                ws.cell(i, cur_col, do)
            cur_col += 1

    return lds_sorted, structure, col_map

def write_resumo(wb, summary_rows):
    ws = wb.create_sheet("Resumo")
    ws.append(["IED", "Descricao", "Tipo", "Fabricante", "Versao Config",
               "Qtd LDevices", "Logical Devices", "Qtd Classes LN", "Classes LN"])
    for row in summary_rows:
        ws.append(row)
    ws.freeze_panes = "A2"

# ── Fix inlineStr ─────────────────────────────────────────────────────────────

def fix_inline_str(xlsx_path):
    with zipfile.ZipFile(xlsx_path, 'r') as zin:
        names = zin.namelist()
        files = {n: zin.read(n) for n in names}
    shared = []; shared_idx = {}
    def get_idx(s):
        if s not in shared_idx: shared_idx[s] = len(shared); shared.append(s)
        return shared_idx[s]
    sheet_files = [n for n in names if n.startswith('xl/worksheets/sheet') and n.endswith('.xml')]
    new_sheets = {}
    for sn in sheet_files:
        content = files[sn].decode('utf-8')
        content = re.sub(
            r'(<c [^>]*?)t="inlineStr"([^>]*?)><is><t>(.*?)</t></is></c>',
            lambda m: f'{m.group(1)} t="s"{m.group(2)}><v>{get_idx(m.group(3))}</v></c>',
            content)
        content = re.sub(r'(<c [^>]*?) t="inlineStr"(></c>)', r'\1\2', content)
        new_sheets[sn] = content.encode('utf-8')
    ss = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
          f'count="{len(shared)}" uniqueCount="{len(shared)}">\n')
    for s in shared:
        se = s.replace('&','&amp;').replace('<','&lt;').replace('>','&gt;').replace('"','&quot;')
        ss += f'<si><t xml:space="preserve">{se}</t></si>\n'
    ss += '</sst>'
    rels = files.get('xl/_rels/workbook.xml.rels', b'').decode('utf-8')
    if 'sharedStrings' not in rels:
        rels = rels.replace('</Relationships>',
            '<Relationship Id="rIdSS" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" '
            'Target="sharedStrings.xml"/></Relationships>')
    ct = files.get('[Content_Types].xml', b'').decode('utf-8')
    if 'sharedStrings' not in ct:
        ct = ct.replace('</Types>',
            '<Override PartName="/xl/sharedStrings.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
            '</Types>')
    tmp = xlsx_path + '.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for name in names:
            if name in new_sheets: zout.writestr(name, new_sheets[name])
            elif name == 'xl/_rels/workbook.xml.rels': zout.writestr(name, rels.encode('utf-8'))
            elif name == '[Content_Types].xml': zout.writestr(name, ct.encode('utf-8'))
            else: zout.writestr(name, files[name])
        zout.writestr('xl/sharedStrings.xml', ss.encode('utf-8'))
    os.replace(tmp, xlsx_path)

# ── Main ──────────────────────────────────────────────────────────────────────

def cid_to_excel(cid_path, output_path=None):
    if not os.path.exists(cid_path):
        print(f"[ERRO] Arquivo nao encontrado: {cid_path}"); sys.exit(1)

    print(f"[INFO] Lendo {os.path.basename(cid_path)} ({os.path.getsize(cid_path)//1024} KB)...")
    tree = ET.parse(cid_path)
    root = tree.getroot()

    print("[INFO] Extraindo dados...")
    flat_rows, structure = parse_data(root)
    summary_rows = parse_summary(root)
    print(f"       {len(flat_rows)} registros  |  {len(summary_rows)} IEDs  |  {len(structure)} LDs")

    if output_path is None:
        output_path = os.path.splitext(cid_path)[0] + "_auxiliar.xlsx"
    if not output_path.endswith('.xlsx'):
        output_path = os.path.splitext(output_path)[0] + '.xlsx'

    print("[INFO] Gerando planilha auxiliar...")
    wb = Workbook()
    wb.remove(wb.active)
    write_dados(wb, flat_rows)
    write_listas(wb, structure)
    write_resumo(wb, summary_rows)
    wb.save(output_path)

    print("[INFO] Corrigindo compatibilidade Excel...")
    fix_inline_str(output_path)

    print(f"[OK]  {output_path}  ({os.path.getsize(output_path)//1024} KB)")
    print(f"      Abas: _Dados ({len(flat_rows)} linhas) | _Listas | Resumo ({len(summary_rows)} IEDs)")
    return output_path

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Uso:    python cid_to_excel_final.py <arquivo.cid> [saida.xlsx]")
        print("Requer: pip install openpyxl")
        sys.exit(1)
    cid_to_excel(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)