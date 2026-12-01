"""
PROCESSADOR DO PACOTE DE PREJUÍZO
==================================
Como usar:
1. Coloque este arquivo na mesma pasta que a planilha
2. Instale dependências: pip install openpyxl requests
3. Execute: python processar_planilha.py
4. Os dados serão enviados para a nuvem automaticamente

O dashboard em https://guilherme150497.github.io/dashboard-prejuizo
será atualizado para todos os usuários.
"""

import re, json, sys
from openpyxl import load_workbook
from collections import defaultdict

# ── CONFIGURAÇÃO ──
SUPABASE_URL = "https://mbteychnzitqvakqloes.supabase.co"
SUPABASE_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Im1idGV5Y2hueml0cXZha3Fsb2VzIiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODI1MDYyNDEsImV4cCI6MjA5ODA4MjI0MX0.0uoMcN0uU8lS0svEvI-iC8XH-Gge-unaunELoGrwi2M"
import glob

# Encontra automaticamente qualquer arquivo .xlsx na pasta
arquivos = glob.glob("*.xlsx")
if not arquivos:
    print("❌ Nenhum arquivo .xlsx encontrado nesta pasta!")
    print("   Coloque a planilha na mesma pasta que este script.")
    sys.exit(1)

ARQUIVO = arquivos[0]
if len(arquivos) > 1:
    print(f"⚠️  Múltiplos arquivos encontrados. Usando: {ARQUIVO}")

CODES = {
    (108,7000):'Quebra Entrega (Retorno de Rota)',(108,7008):'Acidente',
    (108,7015):'Refugo',(108,7013):'Assalto BO',(108,6996):'AmassadosEntr',
    (108,7002):'Quebra Armazém - Avaria',(108,7004):'Acidente Armazém',
    (108,6999):'Amassados Armazém',(108,7003):'Shelf Armazém',(108,7010):'Shelf Armazém',
    (108,7011):'Diferença de PA (Inventário)',(108,9100):'Erro de Programação',
    (108,7019):'Refugo Puxada',(108,7006):'Acidente Puxada',
    (108,7001):'Avarias no Recebimento (Puxada)',
}
# Lookup só pelo código (sem filtrar operação)
COD_MAP = {cod: nome for (op, cod), nome in CODES.items()}
WQI_CODES = {7002,6999,7004}
ALL_LINHAS = list(set(CODES.values())) + ['Diferença de AG','Reposição Entrega','Trocas Mercado (RN)']

# A partir de Set/2026 Reposição Entrega e Trocas Mercado (RN) saem de 03.18.05
# A partir de quando 03.02.37 existir, ela substitui 03.18.05 para esses meses
NOVA_FONTE_ANO  = 2026
NOVA_FONTE_MES  = 9   # setembro

# Meses cobertos pela aba 03.02.37 (preenchido durante leitura dessa aba)
MESES_0237 = set()  # conjunto de (ano, mes)

def nm(s):
    s=str(s).upper().strip()
    if 'LAGOA' in s or 'COBEB LP' in s: return 'COBEB LP'
    if 'PARA DE MINAS' in s or 'COBEB PM' in s: return 'COBEB PM'
    if 'RDC' in s or 'ABAET' in s: return 'RDC ABAETÉ'
    return None

def sf(v):
    try: return float(v) if isinstance(v,(int,float)) else 0.0
    except: return 0.0

def add(d,nome,base,ano,mes,brl,hl=0):
    for b in [base,'ALL']:
        d.setdefault(nome,{}).setdefault(b,{}).setdefault(ano,{}).setdefault(mes,{'brl':0.0,'hl':0.0})
        d[nome][b][ano][mes]['brl']+=brl; d[nome][b][ano][mes]['hl']+=hl

print(f"📂 Abrindo {ARQUIVO}...")
try:
    wb  = load_workbook(ARQUIVO, read_only=True, data_only=True)
    wb2 = load_workbook(ARQUIVO, read_only=True)
    print(f"   Abas encontradas: {wb.sheetnames}")
except FileNotFoundError:
    print(f"❌ Arquivo '{ARQUIVO}' não encontrado!")
    print("   Coloque este script na mesma pasta da planilha.")
    sys.exit(1)

# Lookup 01.11
print("🔍 Lendo cadastro de produtos (01.11)...")
ws11=wb['01.11']; lookup={}
for row in ws11.iter_rows(min_row=2,values_only=True):
    cod=row[0]
    if not isinstance(cod,(int,float)): continue
    marca=re.sub(r'^\d{3}\s*-\s*','',str(row[4] or '').strip())
    embal=re.sub(r'^\d{3}\s*-\s*','',str(row[6] or '').strip())
    fator_hl = float(row[14]) if isinstance(row[14],(int,float)) else 0.0  # Col O = Fator Hecto
    lookup[int(cod)]={'marca':marca or 'Não Identificado','embal':embal or 'Não Identificado','fatorHL':fator_hl}
print(f"   {len(lookup):,} produtos")

# Mensal
print("📊 Lendo 03.05.17 mensal...")
data={}; rawProd=[]; rawDiario=[]; wqiMensal={}; volEntregue={}
wqiMetaAcc=defaultdict(lambda:{'hl_perd':0.0,'hl_vend':0.0})
n=0
for row in wb['03.05.17'].iter_rows(min_row=2,values_only=True):
    dt=row[3]; base=nm(row[2])
    if not hasattr(dt,'month') or not base: continue
    op=int(row[6]) if isinstance(row[6],(int,float)) else 0
    cod=int(row[8]) if isinstance(row[8],(int,float)) else 0
    hl=sf(row[20]); vl=sf(row[32])
    prod=str(row[18]).strip() if row[18] else ''
    cod_prod=int(row[16]) if isinstance(row[16],(int,float)) else None
    # WQI e Volume Entregue: ANTES do filtro de nome (ops 1 e 2 não têm nome)
    ym=f"{dt.year}-{dt.month:02d}"
    wqiMensal.setdefault(base,{}).setdefault(ym,{'hl_perd':0.0,'hl_vend':0.0})
    if cod in WQI_CODES: wqiMensal[base][ym]['hl_perd']+=hl
    if op in [1,2]: wqiMensal[base][ym]['hl_vend']+=hl
    # Volume entregue real (ops 1+2) — usado como denominador do R$/HL
    volEntregue.setdefault(base,{}).setdefault(ym,0.0)
    if op in [1,2]: volEntregue[base][ym]+=hl
    if dt.year==2025:
        if cod in WQI_CODES: wqiMetaAcc[base]['hl_perd']+=hl
        if op in [1,2]: wqiMetaAcc[base]['hl_vend']+=hl

    # Prioridade: cod define a linha de prejuízo; op=107 só identifica Diferença de AG quando cod não está no mapa
    nome=COD_MAP.get(cod) or ('Diferença de AG' if op==107 else None)
    if not nome: continue
    add(data,nome,base,dt.year,dt.month,vl,hl)
    if prod and vl:
        info=lookup.get(cod_prod,{}) if cod_prod else {}
        rawProd.append({'base':base,'ano':dt.year,'mes':dt.month,'linha':nome,'prod':prod,
            'brl':round(vl,2),'hl':round(hl,4),'marca':info.get('marca',''),'embal':info.get('embal','')})
    n+=1
    if n%50000==0: print(f"   {n:,} linhas...")
print(f"   ✓ {n:,} linhas processadas, {len(rawProd):,} produtos")

# ── 03.02.37 — Reposição Entrega (Promax) e Trocas Mercado (RN) (Force) ──
# Estrutura atual (a partir de Set/2026):
#   Col A (idx 0)  = Sistema: "Promax" → Reposição Entrega; "Force" → Trocas Mercado (RN)
#   Col B (idx 1)  = Motorista
#   Col C (idx 2)  = Setor
#   Col D (idx 3)  = Base
#   Col E (idx 4)  = Unidades (qtde com prejuízo)
#   Col G (idx 6)  = Valor TT (valor total do prejuízo)
#   Col N (idx 13) = Emissao (data — usar esta para mês/ano)
#   Col W (idx 22) = Código produto
#   Col Y (idx 24) = Descrição produto
print("📊 Lendo 03.02.37 (Reposição Entrega / Trocas Mercado RN)...")
n_0237=0
if '03.02.37' in wb.sheetnames:
    for row in wb['03.02.37'].iter_rows(min_row=2,values_only=True):
        sistema = str(row[0] or '').strip()
        if sistema == 'Promax':
            linha = 'Reposição Entrega'
        elif sistema == 'Force':
            linha = 'Trocas Mercado (RN)'
        else:
            continue
        base = nm(row[3])   # Col D = Base
        if not base: continue
        dt = row[13]        # Col N = Emissao (data)
        if not hasattr(dt,'month'): continue
        vl = sf(row[6])     # Col G = Valor TT
        if vl <= 0: continue
        MESES_0237.add((dt.year, dt.month))
        add(data, linha, base, dt.year, dt.month, vl)
        cod_prod = int(row[22]) if isinstance(row[22],(int,float)) else None  # Col W
        prod     = str(row[24] or '').strip()   # Col Y = Descrição produto
        motorista= str(row[1] or '').strip()    # Col B = Motorista
        setor    = str(row[2] or '').strip()    # Col C = Setor
        qtde     = sf(row[4])                   # Col E = Unidades
        info     = lookup.get(cod_prod, {}) if cod_prod else {}
        fator_hl = info.get('fatorHL', 0) if isinstance(info.get('fatorHL'), (int,float)) else 0
        hl       = round(qtde * fator_hl, 4) if qtde > 0 and fator_hl > 0 else 0.0
        if prod:
            rawProd.append({
                'base': base, 'ano': dt.year, 'mes': dt.month,
                'linha': linha, 'prod': prod,
                'brl': round(vl, 2), 'hl': hl,
                'marca': info.get('marca',''), 'embal': info.get('embal',''),
                'motorista': motorista, 'setor': setor
            })
        ds = dt.strftime('%Y-%m-%d')
        rawDiario.append({
            'base': base, 'data': ds, 'linha': linha,
            'brl': round(vl, 2), 'hl': hl,
            'prod': prod, 'marca': '', 'embal': '',
            'wqi': False, 'op': 0,
            'motorista': motorista, 'setor': setor
        })
        n_0237 += 1
    print(f"   ✓ {n_0237} registros | meses cobertos: {sorted(MESES_0237)}")
else:
    print("   ⚠️  Aba 03.02.37 não encontrada — usando apenas 03.18.05")

# ── 03.05.28.01 — Reposição Entrega e Trocas Mercado (RN) até Ago/2026 ──
# A partir de Set/2026 essas linhas saem de 03.18.05 (ver abaixo)
# Meses já cobertos por 03.02.37 são ignorados
print("📊 Lendo 03.05.28.01 (até Ago/2026)...")
n_rep=0
for row in wb['03.05.28.01'].iter_rows(min_row=2,values_only=True):
    if str(row[2] or '').strip()!='Total Gerente': continue
    dt=row[1]; base=nm(row[0])
    if not hasattr(dt,'month') or not base: continue
    # Somente meses ANTES de Set/2026 — a partir de Set/2026 usa 03.18.05
    if dt.year > NOVA_FONTE_ANO: continue
    if dt.year == NOVA_FONTE_ANO and dt.month >= NOVA_FONTE_MES: continue
    # Pula meses já cobertos por 03.02.37
    if (dt.year, dt.month) in MESES_0237: continue
    vR=sf(row[4]); vT=sum(sf(row[i]) for i in [3,5,6,7,8,9,10])
    if vR: add(data,'Reposição Entrega',base,dt.year,dt.month,vR); n_rep+=1
    if vT: add(data,'Trocas Mercado (RN)',base,dt.year,dt.month,vT); n_rep+=1
print(f"   ✓ {n_rep} registros (somente até Ago/2026)")

# ── 03.18.05 — Reposição Entrega e Trocas Mercado (RN) a partir de Set/2026 ──
# Regras:
#   Col A (idx 0)  = Base (filial)
#   Col H (idx 7)  = Data da solicitação
#   Col J (idx 9)  = Status — somente "Aprovada"
#   Col O (idx 14) = Status NF — somente "E" ou VAZIO (excluir "D")
#   Col P (idx 15) = Código produto
#   Col R (idx 17) = Descrição produto
#   Col U (idx 20) = Valor total (prejuízo) — NÃO é col V/idx21 que é Pallet
#   Col X (idx 23) = Justificativa — EXCLUIR se contiver "Falta de Produto"
#   Col BL (idx 63)= Sistema Origem — "Promax" → Reposição Entrega; "Force" → Trocas Mercado (RN)
print("📊 Lendo 03.18.05 (a partir de Set/2026)...")
n_nova=0
for row in wb['03.18.05'].iter_rows(min_row=2,values_only=True):
    base = nm(row[0])
    if not base: continue

    dt = row[7]   # Col H — data
    if not hasattr(dt,'month'): continue

    # Somente SET/2026 em diante
    if dt.year < NOVA_FONTE_ANO: continue
    if dt.year == NOVA_FONTE_ANO and dt.month < NOVA_FONTE_MES: continue

    # A partir de Set/2026, Reposição e Trocas vêm SOMENTE da 03.02.37
    # A 03.18.05 só é fonte válida até Ago/2026 para essas linhas
    if dt.year > NOVA_FONTE_ANO or (dt.year == NOVA_FONTE_ANO and dt.month >= NOVA_FONTE_MES):
        continue

    # Col X (idx 23) — Justificativa: excluir se contiver "Falta de Produto"
    justificativa = str(row[23] or '').strip()
    if 'Falta de Produto' in justificativa: continue

    # Col BL (idx 63) — Sistema Origem
    sistema = str(row[63] or '').strip()
    if sistema == 'Promax':
        linha = 'Reposição Entrega'
    elif sistema in ('Force', 'Customer'):
        linha = 'Trocas Mercado (RN)'
    else:
        continue  # ignora linhas sem sistema reconhecido

    vl = sf(row[20])   # Col U (idx 20) — Valor total
    if vl <= 0: continue

    # Col P (idx 15) = código produto, Col Q (idx 16) = descrição produto
    cod_prod  = int(row[15]) if isinstance(row[15],(int,float)) else None
    prod      = str(row[16] or '').strip()
    motorista = str(row[35] or '').strip()   # Col AJ (idx 35) — Nome Motorista
    setor     = str(row[69] or '').strip()   # Col BN (idx 69) — Setor Venda

    add(data, linha, base, dt.year, dt.month, vl)
    info = lookup.get(cod_prod, {}) if cod_prod else {}
    rawProd.append({
        'base': base, 'ano': dt.year, 'mes': dt.month,
        'linha': linha, 'prod': prod or 'Não identificado',
        'brl': round(vl, 2), 'hl': 0.0,
        'marca': info.get('marca',''), 'embal': info.get('embal',''),
        'motorista': motorista,
        'setor': setor
    })
    n_nova += 1
    if n_nova % 10000 == 0: print(f"   {n_nova:,} linhas 03.18.05...")
print(f"   ✓ {n_nova:,} linhas 03.18.05 processadas")

# ── Diário — 03.05.17 ──
print("📊 Lendo 03.05.17 diária...")
wqiDiario={}; n=0
for row in wb['03.05.17 diária'].iter_rows(min_row=2,values_only=True):
    dt=row[1]; base=nm(row[0])
    if not hasattr(dt,'date') or not base: continue
    op=int(row[3]) if isinstance(row[3],(int,float)) else 0
    cod=int(row[5]) if isinstance(row[5],(int,float)) else 0
    vol=sf(row[17]); vl=sf(row[29])
    prod=str(row[15]).strip() if row[15] else ''
    cod_prod=int(row[13]) if isinstance(row[13],(int,float)) else None
    ds=dt.strftime('%Y-%m-%d')
    wqiDiario.setdefault(base,{}).setdefault(ds,{'hl_perd':0.0,'hl_vend':0.0})
    if cod in WQI_CODES: wqiDiario[base][ds]['hl_perd']+=vol
    if op in [1,2]: wqiDiario[base][ds]['hl_vend']+=vol
    nome=COD_MAP.get(cod) or ('Diferença de AG' if op==107 else None)
    if not nome: continue
    info=lookup.get(cod_prod,{}) if cod_prod else {}
    rawDiario.append({'base':base,'data':ds,'linha':nome,'brl':round(vl,2),'hl':round(vol,4),
        'prod':prod,'marca':info.get('marca',''),'embal':info.get('embal',''),
        'wqi':cod in WQI_CODES,'op':op})
    n+=1
    if n%100000==0: print(f"   {n:,} linhas...")
print(f"   ✓ {n:,} linhas, {len(rawDiario):,} registros pacote")

# ── Diário — 03.05.28.01 (somente até Ago/2026) ──
print("📊 Lendo 03.05.28.01 diário (até Ago/2026)...")
n_drep=0
for row in wb['03.05.28.01 diário'].iter_rows(min_row=2,values_only=True):
    if str(row[2] or '').strip()!='Total Gerente': continue
    dt=row[1]; base=nm(row[0])
    if not hasattr(dt,'date') or not base: continue
    # Somente meses ANTES de Set/2026
    if dt.year > NOVA_FONTE_ANO: continue
    if dt.year == NOVA_FONTE_ANO and dt.month >= NOVA_FONTE_MES: continue
    # Pula meses já cobertos por 03.02.37
    if (dt.year, dt.month) in MESES_0237: continue
    ds=dt.strftime('%Y-%m-%d')
    vR=sf(row[4]); vT=sum(sf(row[i]) for i in [3,5,6,7,8,9,10])
    if vR:
        rawDiario.append({'base':base,'data':ds,'linha':'Reposição Entrega','brl':round(vR,2),'hl':0,'prod':'','marca':'','embal':'','wqi':False,'op':0})
        n_drep+=1
    if vT:
        rawDiario.append({'base':base,'data':ds,'linha':'Trocas Mercado (RN)','brl':round(vT,2),'hl':0,'prod':'','marca':'','embal':'','wqi':False,'op':0})
        n_drep+=1
print(f"   ✓ {n_drep} registros diários (somente até Ago/2026)")

# ── Diário — 03.18.05 (a partir de Set/2026) ──
print("📊 Lendo 03.18.05 diário (a partir de Set/2026)...")
n_dnova=0
for row in wb['03.18.05'].iter_rows(min_row=2,values_only=True):
    base = nm(row[0])
    if not base: continue

    dt = row[7]   # Col H
    if not hasattr(dt,'date'): continue

    # Somente SET/2026 em diante
    if dt.year < NOVA_FONTE_ANO: continue
    if dt.year == NOVA_FONTE_ANO and dt.month < NOVA_FONTE_MES: continue

    # A partir de Set/2026, Reposição e Trocas vêm SOMENTE da 03.02.37
    if dt.year > NOVA_FONTE_ANO or (dt.year == NOVA_FONTE_ANO and dt.month >= NOVA_FONTE_MES):
        continue

    # Filtros
    if 'Falta de Produto' in str(row[23] or ''): continue

    sistema = str(row[63] or '').strip()
    if sistema == 'Promax':
        linha = 'Reposição Entrega'
    elif sistema in ('Force', 'Customer'):
        linha = 'Trocas Mercado (RN)'
    else:
        continue

    vl = sf(row[20])   # Col U (idx 20) — Valor total
    if vl <= 0: continue

    cod_prod  = int(row[15]) if isinstance(row[15],(int,float)) else None
    prod      = str(row[16] or '').strip()
    motorista = str(row[35] or '').strip()  # Col AJ — Nome Motorista
    setor     = str(row[69] or '').strip()  # Col BN — Setor Venda
    ds        = dt.strftime('%Y-%m-%d')
    info      = lookup.get(cod_prod, {}) if cod_prod else {}

    rawDiario.append({
        'base': base, 'data': ds, 'linha': linha,
        'brl': round(vl, 2), 'hl': 0.0,
        'prod': prod or 'Não identificado',
        'marca': info.get('marca',''), 'embal': info.get('embal',''),
        'wqi': False, 'op': 0,
        'motorista': motorista,
        'setor': setor
    })
    n_dnova += 1
print(f"   ✓ {n_dnova} registros diários 03.18.05")

# Metas
print("📊 Lendo BASE_METAS...")
# Nomes que devem ser ignorados como linhas de meta (cabeçalhos, subtítulos, volumes)
SKIP={'entrega','armazém','armazem','puxada','cobeb pm','cobeb lp','rdc abaeté','cobeb total',
      'meta','janeiro','volume pm','volume lp','volume ab','volume tt pm','volume tt lp','volume tt ab',
      'pm','lp','ab','rdc abaete',''}
rows_bm=list(wb2['BASE_METAS'].iter_rows(min_row=1,values_only=True))

def _flt(v):
    try: return float(v or 0)
    except: return 0.0

# ── Volumes mensais (BASE_METAS linhas 3-5) ──────────────────────────────
# Estrutura real: label em col F (idx 5), valores mensais em cols G-R (idx 6-17)
vol_pm=[0.0]*12; vol_lp=[0.0]*12; vol_ab=[0.0]*12
for row in rows_bm:
    if not row or len(row) < 7: continue
    # Label pode estar em col F (idx 5) — volumes, ou col E (idx 4) — metas
    lbl_f = str(row[5] or '').strip().lower()
    # Só captura volume se 'volume' estiver no label (evita sobrescrever com linhas de cabeçalho como 'COBEB PM')
    if 'volume' in lbl_f and ('pm' in lbl_f):
        vol_pm = [_flt(row[6+m]) for m in range(min(12, len(row)-6))]
    elif 'volume' in lbl_f and ('lp' in lbl_f):
        vol_lp = [_flt(row[6+m]) for m in range(min(12, len(row)-6))]
    elif 'volume' in lbl_f and ('ab' in lbl_f or 'abaet' in lbl_f):
        vol_ab = [_flt(row[6+m]) for m in range(min(12, len(row)-6))]

print(f"   Volumes PM Jan: {vol_pm[0]:.0f}, LP Jan: {vol_lp[0]:.0f}, AB Jan: {vol_ab[0]:.0f}")

# ── Metas por linha de prejuízo ───────────────────────────────────────────
# Estrutura real: nome da linha em col E (idx 4), taxas em cols F/G/H (idx 5/6/7), TOTAL col I (idx 8)
metas={}
taxas_rhl={}   # {nome: {'COBEB PM': taxa, 'COBEB LP': taxa, 'RDC ABAETÉ': taxa, 'ALL': taxa_total}}
# Linhas que têm meta como VALOR ABSOLUTO R$ por base (não taxa × volume)
META_ABSOLUTA = {'Erro de Programação'}

for row in rows_bm:
    if not row or len(row) < 6: continue
    nome = str(row[4] or '').strip()
    if not nome or nome.lower() in SKIP: continue
    if nome not in ALL_LINHAS: continue

    if nome in META_ABSOLUTA:
        # Meta absoluta R$/mês: cols F=PM(idx5), G=LP(idx6), H=AB(idx7) são valores R$ diretos
        val_pm = _flt(row[5])
        val_lp = _flt(row[6]) if len(row) > 6 else 0.0
        val_ab = _flt(row[7]) if len(row) > 7 else 0.0
        if val_pm == 0.0 and val_lp == 0.0 and val_ab == 0.0: continue
        for m in range(12):
            for bk, val in [('COBEB PM', val_pm), ('COBEB LP', val_lp), ('RDC ABAETÉ', val_ab)]:
                if val <= 0: continue
                for ano in [2025, 2026]:
                    metas.setdefault(nome, {}).setdefault(bk, {}).setdefault(ano, {})[m+1] = round(val, 2)
                    metas.setdefault(nome, {}).setdefault('ALL', {}).setdefault(ano, {})
                    metas[nome]['ALL'][ano][m+1] = round(metas[nome]['ALL'][ano].get(m+1, 0) + val, 2)
        # Taxa R$/HL para EP não se aplica (valor absoluto)
    else:
        # Meta como taxa × volume — cols F=PM, G=LP, H=AB, I=TOTAL
        taxa_pm  = _flt(row[5])
        taxa_lp  = _flt(row[6]) if len(row) > 6 else 0.0
        taxa_ab  = _flt(row[7]) if len(row) > 7 else 0.0
        taxa_tot = _flt(row[8]) if len(row) > 8 else 0.0
        if taxa_pm == 0.0 and taxa_lp == 0.0 and taxa_ab == 0.0: continue
        # Salva taxas R$/HL diretamente (para exibição correta no dashboard)
        taxas_rhl[nome] = {
            'COBEB PM': round(taxa_pm, 10),
            'COBEB LP': round(taxa_lp, 10),
            'RDC ABAETÉ': round(taxa_ab, 10),
            'ALL': round(taxa_tot if taxa_tot > 0 else taxa_pm + taxa_lp + taxa_ab, 10)
        }
        for m in range(12):
            for bk, taxa, vol in [('COBEB PM', taxa_pm, vol_pm),
                                   ('COBEB LP', taxa_lp, vol_lp),
                                   ('RDC ABAETÉ', taxa_ab, vol_ab)]:
                v = round(taxa * vol[m], 2)
                if v <= 0: continue
                for ano in [2025, 2026]:
                    metas.setdefault(nome, {}).setdefault(bk, {}).setdefault(ano, {})[m+1] = v
                    metas.setdefault(nome, {}).setdefault('ALL', {}).setdefault(ano, {})
                    metas[nome]['ALL'][ano][m+1] = round(metas[nome]['ALL'][ano].get(m+1, 0) + v, 2)

print(f"   {len(metas)} linhas de meta carregadas: {list(metas.keys())[:5]}")
print(f"   Exemplo taxas_rhl Quebra Entrega: {taxas_rhl.get('Quebra Entrega (Retorno de Rota)',{})}")

# Volume Real (Venda) e Volume Puxado — aba VOLUME_REAL
# Localiza as linhas de cada base dinamicamente (ignora cabeçalhos com texto como 'JANEIRO')
rows_vr=list(wb2['VOLUME_REAL'].iter_rows(min_row=1,max_row=30,values_only=True))

def sf_cell(v):
    try: return float(v or 0)
    except: return 0.0

# Encontra índices de cada base (pode aparecer 2x: tabela venda + tabela puxado)
idx_pm,idx_lp,idx_ab=[],[],[]
for i,row in enumerate(rows_vr):
    if not row or len(row)<3: continue
    # testa coluna A (índice 0) e coluna B (índice 1) — planilha pode usar qualquer uma
    bv=' '.join(str(row[c] or '') for c in range(min(3,len(row)))).upper().strip()
    if not bv: continue
    if 'PARA DE MINAS' in bv or 'COBEB PM' in bv or 'TT PM' in bv: idx_pm.append(i)
    elif 'LAGOA' in bv or 'COBEB LP' in bv or 'TT LP' in bv:       idx_lp.append(i)
    elif 'RDC' in bv or 'ABAET' in bv or 'TT AB' in bv:            idx_ab.append(i)
print(f"   VOLUME_REAL idx: PM={idx_pm}, LP={idx_lp}, AB={idx_ab}")

# Tabela 1 — Volume Venda (primeira ocorrência de cada base)
vol_real={'ALL':{}}
for base,idxs in [('COBEB PM',idx_pm),('COBEB LP',idx_lp),('RDC ABAETÉ',idx_ab)]:
    if not idxs: continue
    vol_real[base]={}
    row=rows_vr[idxs[0]]
    for m in range(12):
        v=sf_cell(row[2+m] if 2+m<len(row) else None)
        if v:
            for ano in [2025,2026]:
                vol_real[base].setdefault(ano,{})[m+1]=v
                vol_real['ALL'].setdefault(ano,{})[m+1]=vol_real['ALL'].get(ano,{}).get(m+1,0)+v

# Tabela 2 — Volume Puxado (segunda ocorrência de cada base)
vol_puxado={'ALL':{}}
for base,idxs in [('COBEB PM',idx_pm),('COBEB LP',idx_lp),('RDC ABAETÉ',idx_ab)]:
    if len(idxs)<2: print(f"   ⚠️  {base}: só 1 tabela encontrada, volPuxado não preenchido"); continue
    vol_puxado[base]={}
    row=rows_vr[idxs[1]]
    for m in range(12):
        v=sf_cell(row[2+m] if 2+m<len(row) else None)
        if v:
            for ano in [2025,2026]:
                vol_puxado[base].setdefault(ano,{})[m+1]=v
                vol_puxado['ALL'].setdefault(ano,{})[m+1]=vol_puxado['ALL'].get(ano,{}).get(m+1,0)+v
print(f"   volReal LP Jan/26: {vol_real.get('COBEB LP',{}).get(2026,{}).get(1,'—')}")
print(f"   volPuxado LP Jan/26: {vol_puxado.get('COBEB LP',{}).get(2026,{}).get(1,'—')}")

# WQI Meta
wqiMeta={}
for b,v in wqiMetaAcc.items():
    wqiMeta[b]=round(v['hl_perd']/v['hl_vend']*1e6,2) if v['hl_vend']>0 else 0
tp=sum(v['hl_perd'] for v in wqiMetaAcc.values())
tv=sum(v['hl_vend'] for v in wqiMetaAcc.values())
wqiMeta['ALL']=round(tp/tv*1e6,2) if tv>0 else 0

def fk(d):
    if isinstance(d,dict): return {str(k):fk(v) for k,v in d.items()}
    return d

payload = {'data':fk(data),'metas':fk(metas),'taxasRHL':taxas_rhl,
           'vol':fk(vol_real),'volPuxado':fk(vol_puxado),'volEntregue':volEntregue,
           'rawProd':rawProd,'rawDiario':rawDiario,
           'wqiMensal':wqiMensal,'wqiDiario':wqiDiario,'wqiMeta':wqiMeta}

# Validação
tot=sum(sum(data.get(n,{}).get('COBEB LP',{}).get(2026,{}).get(m,{}).get('brl',0) for m in range(1,13)) for n in ALL_LINHAS)
print(f"\n✅ Validação: Total COBEB LP 2026 = R$ {tot:,.2f}")
print(f"   rawProd: {len(rawProd):,} | rawDiario: {len(rawDiario):,}")
print(f"   WQI Meta: {wqiMeta}")

# Salvar JSON local
json_str = json.dumps(payload, ensure_ascii=False)
print(f"\n💾 Tamanho dos dados: {len(json_str)/1024/1024:.1f} MB")
for k in ['data','metas','taxasRHL','vol','volPuxado','volEntregue','rawProd','rawDiario','wqiMensal','wqiDiario','wqiMeta']:
    s = len(json.dumps(payload.get(k,''), ensure_ascii=False))
    print(f"   {k}: {s/1024:.0f} KB")

with open('dados_dashboard.json','w',encoding='utf-8') as f:
    f.write(json_str)
print("   Salvo em dados_dashboard.json")

# Enviar para Supabase em 2 chamadas para evitar timeout
# Chamada 1: payload principal (dados agregados, metas, volumes) — pequeno
# Chamada 2: payload_raw (rawProd + rawDiario + wqiDiario) — grande mas separado
print("\n☁️  Enviando para a nuvem (2 partes)...")
try:
    import requests

    HEADERS = {
        'Content-Type': 'application/json',
        'apikey': SUPABASE_KEY,
        'Authorization': f'Bearer {SUPABASE_KEY}',
        'Prefer': 'return=minimal'
    }

    import datetime

    def enviar(campo, valor, label):
        kb = len(json.dumps(valor, ensure_ascii=False)) / 1024
        print(f"   Enviando {label} ({kb:.0f} KB)...")
        r = requests.patch(
            f"{SUPABASE_URL}/rest/v1/dados_dashboard?id=eq.dados",
            headers=HEADERS,
            json={campo: valor},
            timeout=120
        )
        if r.status_code in [200, 204]:
            print(f"   ✅ {label} ok")
        else:
            print(f"   ❌ {label} falhou: {r.status_code} - {r.text[:150]}")
            raise RuntimeError(f"Falha em {label}")

    # Parte 1 — dados mensais agregados + metas (leve)
    enviar('payload', {
        'data': fk(data), 'metas': fk(metas), 'taxasRHL': taxas_rhl,
        'vol': fk(vol_real), 'volPuxado': fk(vol_puxado), 'volEntregue': volEntregue,
        'wqiMensal': wqiMensal, 'wqiMeta': wqiMeta
    }, 'Mensal+Metas')

    # Parte 2 — rawProd
    enviar('payload_raw', {'rawProd': rawProd, 'wqiDiario': wqiDiario}, 'rawProd+wqiDiario')

    # Parte 3 e 4 — rawDiario dividido em 2 chunks de ~3000 KB cada
    meio = len(rawDiario) // 2
    enviar('payload_diario_a', rawDiario[:meio], f'rawDiario A [{meio} reg]')
    enviar('payload_diario_b', rawDiario[meio:], f'rawDiario B [{len(rawDiario)-meio} reg]')

    # Marca updated_at
    requests.patch(
        f"{SUPABASE_URL}/rest/v1/dados_dashboard?id=eq.dados",
        headers=HEADERS,
        json={'updated_at': datetime.datetime.utcnow().isoformat()},
        timeout=30
    )

    print("\n✅ Dados enviados com sucesso!")
    print("   Todos os usuários verão os dados atualizados ao abrir o dashboard.")

except ImportError:
    print("⚠️  Instale requests: pip install requests")
    print("   Os dados foram salvos em dados_dashboard.json")
except Exception as e:
    print(f"❌ Erro: {e}")
    print("   Os dados foram salvos em dados_dashboard.json")

print("\n✅ Processamento concluído!")
