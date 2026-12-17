"""
MOTOR ENGENHARIA - substitui Radar/HH/MO/CO/Estudo de Cenários do ACP para TODAS as OIs.
Uso:  python motor.py BASE_ENGENHARIA.xlsx EXTRATO.xlsx [pasta_saida]
EXTRATO = saída do Conversor (ou aba 'Extrato de Custos' do ACP): colunas COLETOR, COMPETÊNCIA, VALOR, WBS, HH RATEADO.
Saídas: RESULTADO_ENGENHARIA.xlsx (tabelas p/ Power BI) e PAINEL_ENGENHARIA.html.
"""
import sys, os, json, datetime as dt, warnings
import pandas as pd, numpy as np
warnings.filterwarnings('ignore')

BASE, EXTRATO = sys.argv[1], sys.argv[2]
OUTDIR = sys.argv[3] if len(sys.argv) > 3 else os.path.dirname(os.path.abspath(BASE))
x = pd.ExcelFile(BASE)
P = dict(pd.read_excel(x, 'PARAMETROS')[['PARAMETRO', 'VALOR']].values)
REF = pd.Timestamp(os.environ.get('MOTOR_REF') or P['MES_REFERENCIA']).to_period('M').to_timestamp()  # site informa o mês
OI_SH = P['OI_COMPARTILHADO']; NIDX = int(P['MESES_INDICE'])
contr = pd.read_excel(x, 'CONTRATOS')
OIS = list(contr.OI)
est = pd.read_excel(x, 'ESTRUTURA', dtype={'WBS': str})
func = pd.read_excel(x, 'FUNCOES')
enc = pd.read_excel(x, 'ENCARGOS', dtype={'WBS': str})
cal = pd.read_excel(x, 'CALENDARIO'); cal['MES'] = pd.to_datetime(cal.MES)
fat = pd.read_excel(x, 'FATORES'); fat['MES'] = pd.to_datetime(fat.MES)
cen = pd.read_excel(x, 'CENARIOS').set_index('CENARIO')
meta = pd.read_excel(x, 'META', dtype={'WBS': str})
av = pd.read_excel(x, 'AVANCO_FISICO'); av['MES'] = pd.to_datetime(av.MES)
MESES = list(cal.MES)
FUT = [m for m in MESES if m > REF]
avisos = []

def wide_to_long(df, idcols):
    mc = [c for c in df.columns if c not in idcols]
    l = df.melt(id_vars=idcols, value_vars=mc, var_name='MES', value_name='VALOR')
    l['MES'] = pd.to_datetime(l.MES, errors='coerce')
    return l[l.MES.notna() & l.VALOR.notna() & (l.VALOR != 0)]

# ---------------- 1. INCORRIDO (Extrato) ----------------
xe = pd.ExcelFile(EXTRATO)
sh = next((s for s in xe.sheet_names if s.upper().startswith(('EXTRATO', 'INCORRIDO'))), xe.sheet_names[0])
ex = pd.read_excel(xe, sh, dtype={'WBS': str})
ex = ex[ex.COLETOR.isin(OIS)].copy()
_ign = [f.strip().upper() for f in str(P.get('IGNORAR_FONTES', '') or '').split(';') if f.strip() and f.strip().lower() != 'nan']
if _ign:
    _m = ex.FONTE.astype(str).str.upper().str.strip().isin(_ign)
    if _m.any(): avisos.append(f"Extrato: {_m.sum()} lançamentos ignorados por fonte ({', '.join(_ign)}), R$ {ex[_m].VALOR.sum():,.2f}.")
    ex = ex[~_m].copy()
ex['MES'] = pd.to_datetime(ex['COMPETÊNCIA']).dt.to_period('M').dt.to_timestamp()
ex = ex[ex.MES <= REF]
folhas = set(est[est.NIVEL == 4].WBS)
fora = ex[~ex.WBS.isin(folhas)]
if len(fora):
    avisos.append(f"{len(fora)} lançamentos com WBS fora da estrutura (R$ {fora.VALOR.sum():,.2f}) – entram como 'PENDENTE'.")
    ex.loc[~ex.WBS.isin(folhas), 'WBS'] = 'PENDENTE'
# ND interna de rateio = documento que sai do OI compartilhado (negativo lá) e entra nos projetos
ex['ND'] = ex['ORIGEM'].astype(str).where(ex['FONTE'].astype(str).str.upper().str.contains('ND INTERNA'), '')
nd_sh = ex[(ex.COLETOR == OI_SH) & (ex.ND != '')].groupby('ND').VALOR.sum()
nds_rateio = set(nd_sh[nd_sh < 0].index)
ex['ORIGEM_F'] = np.where(ex.ND.isin(nds_rateio), 'ND interna (rateio ' + OI_SH + ')', 'Extrato')
real = ex.groupby(['COLETOR', 'MES', 'WBS', 'ORIGEM_F'], as_index=False).VALOR.sum().rename(columns={'COLETOR': 'OI', 'ORIGEM_F': 'ORIGEM'})
real['TIPO'] = 'REAL'
hh_real = ex.groupby(['COLETOR', 'MES'], as_index=False)['HH RATEADO'].sum().rename(columns={'COLETOR': 'OI', 'HH RATEADO': 'HH'})
hh_real['TIPO'] = 'REAL'
# ND gerencial: mês a mês, o incorrido do OI compartilhado que ainda não saiu por ND oficial vai para as obras pela HH real do mês
_out_nd = ex[(ex.COLETOR == OI_SH) & ex.ND.isin(nds_rateio)]
_mes_nd = set(_out_nd.MES)
_k = hh_real[(hh_real.OI != OI_SH) & (hh_real.HH > 0)].copy()
_k['PCT'] = _k.HH / _k.groupby('MES').HH.transform('sum')
_pool = real[(real.OI == OI_SH) & (real.ORIGEM == 'Extrato')]
_s = _pool[~_pool.MES.isin(_mes_nd)] if str(P.get('RATEIO_REALIZADO_SEM_ND', 'HH_REAL')).upper() == 'HH_REAL' else _pool.iloc[0:0]
_r = _s.merge(_k[['OI', 'MES', 'PCT']].rename(columns={'OI': 'DEST'}), on='MES')
if len(_r):
    _in = _r.assign(OI=_r.DEST, VALOR=_r.VALOR * _r.PCT, ORIGEM='ND gerencial ' + OI_SH + ' (HH real)')[['OI', 'MES', 'WBS', 'VALOR', 'ORIGEM', 'TIPO']]
    # saída do OI compartilhado na rubrica de ND interna (pessoal 01.01.* -> 01.02.05.01; demais -> 01.02.05.02),
    # entrada nas obras rubrica a rubrica (igual à ND interna projetada)
    _out = _r.assign(V=-_r.VALOR * _r.PCT, WBS=np.where(_r.WBS.astype(str).str.startswith('01.01'), '01.02.05.01', '01.02.05.02'))
    _out = _out.groupby(['MES', 'WBS'], as_index=False).V.sum().rename(columns={'V': 'VALOR'})
    _out = _out.assign(OI=OI_SH, ORIGEM='ND gerencial ' + OI_SH + ' (saída)', TIPO='REAL')
    real = pd.concat([real, _in, _out], ignore_index=True)
    _ms = ', '.join(sorted({f'{m:%m/%Y}' for m in _r.MES}))
    avisos.append(f"ND gerencial: incorrido do {OI_SH} sem ND oficial ({_ms}; R$ {_r.VALOR.mul(_r.PCT).sum():,.0f}) rateado pela HH real de cada obra no mês. Exporte as NDs pelo site (Projeções > NDs do {OI_SH}).")
_sem_hh = sorted({f'{m:%m/%Y}' for m in set(_s.MES) - set(_k.MES)})
if _sem_hh:
    avisos.append(f"ND gerencial: meses sem HH real nas obras ({', '.join(_sem_hh)}): o incorrido do {OI_SH} desses meses ficou nele.")
# base das NDs para exportar (só incorrido): custo do compartilhado por mês x WBS e a chave HH real por obra
nd_base = dict(
    pool=[dict(m=f'{r.MES:%Y-%m}', w=r.WBS, v=round(float(r.VALOR), 2)) for r in _pool.groupby(['MES', 'WBS'], as_index=False).VALOR.sum().itertuples() if abs(r.VALOR) > 0.004],
    hh=[dict(m=f'{r.MES:%Y-%m}', o=r.OI, h=round(float(r.HH), 4)) for r in _k.itertuples()],
    oficiais=sorted({f'{m:%Y-%m}' for m in _mes_nd}),
    cc={o: str(c) for o, c in ex.groupby('COLETOR').CC.agg(lambda x: x.mode().iat[0] if len(x.mode()) else '').items()})
# lançamentos do incorrido (para o detalhe por fornecedor; só admin)
_nm = ex['NOME PESSOA'].where(ex['NOME PESSOA'].notna() & (ex['NOME PESSOA'].astype(str).str.strip() != ''), ex['FORNECEDOR'])
_nm = _nm.where(_nm.notna() & (_nm.astype(str).str.strip() != ''), np.where(ex['TIPO DOC'].astype(str).str.upper().eq('LB'), 'Folha de pagamento', 'Sem fornecedor'))
_doc = (ex['TIPO DOC'].fillna('').astype(str) + ' ' + ex['NF/DOC'].fillna('').astype(str).str.replace(r'\.0$', '', regex=True)).str.strip()
_or = np.where(ex.ND.isin(nds_rateio), ex.ND.astype(str), '')
lanc = [[o, f'{m:%Y-%m}', w, str(n)[:60], d[:30], str(t)[:90] if isinstance(t, str) else '', round(float(v), 2), x]
        for o, m, w, n, d, t, v, x in zip(ex.COLETOR, ex.MES, ex.WBS, _nm, _doc, ex.DETALHE, ex.VALOR, _or) if abs(v) > 0.004]

# ---------------- 2. HISTOGRAMA -> FTE previsto ----------------
h = pd.read_excel(x, 'HISTOGRAMA', header=None)
hdr_d, hdr_t = h.iloc[1], h.iloc[2]
prevcols = {}
for c in range(19, h.shape[1]):
    d = hdr_d[c]
    if isinstance(d, (dt.datetime, pd.Timestamp)) and str(hdr_t[c]).strip().upper().startswith('PREV'):
        prevcols[pd.Timestamp(d)] = c
hd = h.iloc[4:].copy()
hd = hd[hd[1].isin(OIS)]
_pvh = []  # vaga ocupada por pessoa/mês (para o incorrido por função)
_hv = []  # histograma para a tela (obra x equipe x função x mês, em pessoas; sem nomes)
for _, r in hd.iterrows():
    for m, c in prevcols.items():
        q = pd.to_numeric(r[c], errors='coerce')
        if q and q > 0: _hv.append((r[1], str(r[3]).strip().upper(), str(r[8]).strip(), m, float(q)))
        if q and q > 0: _pvh.append((r[10], r[1], str(r[3]).strip().upper(), str(r[8]).strip(), m, float(q)))
hist_tela = pd.DataFrame(_hv, columns=['OI', 'EQUIPE', 'FUNCAO', 'MES', 'FTE']).groupby(['OI', 'EQUIPE', 'FUNCAO', 'MES'], as_index=False).FTE.sum()
hd = hd[~hd[8].astype(str).str.contains('Subcontratado', case=False, na=False)]  # terceiros: custo via FORNECEDORES (MF)
regime = dict(zip(func.SIGLA, func.REGIME)); salario = dict(zip(func.SIGLA, func.SALARIO))
rows = []
for _, r in hd.iterrows():
    sig = r[7]; reg = regime.get(sig, 'ESTAG' if str(sig).upper().startswith('ESTAG') else None)
    if reg is None:
        avisos.append(f"Histograma: sigla '{sig}' ({r[0]}, {r[1]}) não está em FUNCOES – sem custo."); reg = 'A DEFINIR'
    for m, c in prevcols.items():
        q = pd.to_numeric(r[c], errors='coerce')
        if q and q > 0:
            rows.append((r[1], m, str(r[4]), sig, reg, float(q), r[0], r[10]))
fte = pd.DataFrame(rows, columns=['OI', 'MES', 'WBS', 'SIGLA', 'REGIME', 'FTE', 'VAGA', 'NOME'])
# Estagiário além da desmobilização da equipe (último mês com não-estagiário): sai da OI e precisa ser transferido
_fim = fte[fte.REGIME != 'ESTAG'].groupby('OI').MES.max()
_x = fte[(fte.REGIME == 'ESTAG') & (fte.MES > fte.OI.map(_fim))]
for (_o, _n), _d in _x.groupby(['OI', 'NOME'], dropna=False):
    avisos.append(f"{_o}: estagiário {_n} no histograma até {_d.MES.max():%m/%Y}, mas a equipe desmobiliza em {_fim[_o]:%m/%Y}. "
                  f"{_d.FTE.sum():.0f} pessoa-mês cortadas – transferir para outro projeto.")
fte = fte.drop(_x.index)
fte = fte.merge(cal, on='MES', how='left').merge(fat[['MES', 'FATOR_SALARIOS', 'FATOR_BENEFICIOS']], on='MES', how='left')
fte['HH'] = np.where(fte.REGIME.eq('ESTAG'), fte.FTE * fte.HH_ESTAG, fte.FTE * fte.HH_NORMAL)
fte['SAL'] = fte.SIGLA.map(salario).fillna(0) * fte.FATOR_SALARIOS.fillna(1) * fte.FTE

_z = fte[(fte.SAL == 0) & (fte.MES > REF)].groupby(['OI', 'SIGLA']).FTE.sum()
for (o, sg), q in _z.items():
    avisos.append(f"{o}: função '{sg}' sem salário em FUNCOES – {q:.1f} pessoa-mês futuras sem custo.")
hh_prev = fte.groupby(['OI', 'MES'], as_index=False).HH.sum(); hh_prev['TIPO'] = 'PREVISTO'

# ---------------- 3. PROJEÇÃO PESSOAL ----------------
pf = fte[fte.MES.isin(FUT)]
_fdesc = dict(zip(func.SIGLA, func.DESCRICAO))
_ps = pf.groupby(['OI', 'MES', 'WBS', 'SIGLA'], as_index=False).agg(VALOR=('SAL', 'sum'), QTD=('FTE', 'sum'))
proj = [_ps.assign(ORIGEM='Histograma x salário', ITEM=_ps.SIGLA.map(_fdesc).fillna(_ps.SIGLA), UN='pessoa-mês').drop(columns='SIGLA')]
for col, reg in (('PCT_CLT', 'CLT'), ('PCT_ESTAG', 'ESTAG'), ('PCT_PJ', 'PJ')):
    base = pf[pf.REGIME == reg].groupby(['OI', 'MES'], as_index=False).SAL.sum()
    for _, e in enc[enc[col] > 0].iterrows():
        proj.append(base.assign(WBS=e.WBS, VALOR=base.SAL * e[col], ORIGEM=f'Encargos {reg}', QTD=base.SAL, UN='R$ de salário', ITEM=f"{e.WBS} {e.get('DESCRICAO', '')} ({e[col]:.2%})".replace('  ', ' '))[['OI', 'MES', 'WBS', 'VALOR', 'ORIGEM', 'QTD', 'UN', 'ITEM']])

ult = [m for m in MESES if m <= REF][-NIDX:]
# Benefícios, exames e veículos pela memória de cálculo do ACP (abas CO/Benefícios/Efetivo), aprovado 25/11
_bx = pd.read_excel(x, 'BENEFICIOS'); _ef = pd.read_excel(x, 'EFETIVO')
_bv = {(t, str(c).strip()): v for t, c, v in zip(_bx.TIPO, _bx.CODIGO, pd.to_numeric(_bx.VALOR, errors='coerce'))}
_bm = {str(c).strip(): int(m or 0) for t, c, m in zip(_bx.TIPO, _bx.CODIGO, _bx.MES_PAGTO.fillna(0)) if t == 'BENEFICIO'}
def _ben(cod, mes):  # valor do benefício no mês (0 se em branco ou fora do mês de pagamento)
    v = _bv.get(('BENEFICIO', cod)); mp = _bm.get(cod, 0)
    return 0.0 if v is None or pd.isna(v) or (mp and mes.month != mp) else float(v)
_pl = {c: v for (t, c), v in _bv.items() if t == 'PLANO_SAUDE'}
_vt_dia = _bv.get(('FAIXA_VT', str(P.get('FAIXA_VT_PADRAO', 'VT-01')).strip()), 0) or 0
_desc_vt = float(P.get('DESC_VT', 0) or 0)
_efv = _ef.drop_duplicates('VAGA', keep='last').set_index('VAGA')
# grade vaga x mês (FTE previsto) de todas as vagas válidas da OI, como o ACP (sem REMANEJ/DESMOB, sigla em FUNCOES)
_ok = hd[~hd[9].astype(str).str.upper().str.contains('REMANEJ|DESMOB', na=False) & hd[7].isin(set(func.SIGLA) | {'ESTAG'})]
_ms = sorted(prevcols)
_g = pd.DataFrame({m: pd.to_numeric(_ok[prevcols[m]], errors='coerce').fillna(0).values for m in _ms}, index=_ok[0].values)
_goi = pd.Series(_ok[1].values, index=_ok[0].values)
_pos = (_g > 0).astype(int)
_ent = _pos.sub(_pos.shift(1, axis=1, fill_value=0)).eq(1) & _pos.eq(1)          # entrou no mês (mês anterior = 0)
_sai = _pos.eq(1) & _pos.shift(-1, axis=1, fill_value=0).eq(0)                    # último mês antes de zerar
_k = _pos.cumsum(axis=1); _per = _pos.eq(1) & (_k > 12) & ((_k - 1) % 12 == 0)    # periódico a cada 12 meses
_sem_ef = [v for v in _g.index if v not in _efv.index and _g.loc[v, [m for m in _ms if m in FUT]].sum() > 0]
for v in _sem_ef: avisos.append(f"{_goi[v]}: vaga {v} com HH previsto não está na aba EFETIVO – plano de saúde, ajuda de custo e veículo zerados.")
_pv = _efv.reindex(_g.index)
_rows = []
def _add(oi, m, wbs, val, item, qtd, un):
    if val: _rows.append((oi, m, wbs, val, 'Memória ACP', item, qtd, un))
for m in FUT:
    if m not in _g.columns: continue
    fb = fat.set_index('MES').FATOR_BENEFICIOS.get(m, 1); fb = 1 if pd.isna(fb) else fb
    du = cal.set_index('MES').DIAS_UTEIS.get(m, 0)
    fm = pf[pf.MES == m]
    for oi in OIS:
        f = fm[fm.OI == oi]
        tot = f.FTE.sum(); clt = f[f.REGIME == 'CLT'].FTE.sum(); ce = f[f.REGIME.isin(['CLT', 'ESTAG'])]
        _add(oi, m, '01.01.03.01', tot * du * _ben('VR', m) * fb, f"VR: {tot:.1f} pessoas x {du} dias x R$ {_ben('VR', m):,.2f} x fator {fb:.3f}", tot, 'pessoa-mês')
        for c in ('VA', 'CN', 'CB'):
            _add(oi, m, '01.01.03.02', clt * _ben(c, m) * fb, f"{c}: {clt:.1f} CLT x R$ {_ben(c, m):,.2f} x fator {fb:.3f}", clt, 'CLT')
        vt = ce.FTE.sum() * _vt_dia * du - _desc_vt * ce.SAL.sum()
        _add(oi, m, '01.01.03.03', vt, f"VT: {ce.FTE.sum():.1f} CLT+estag x R$ {_vt_dia:,.2f} x {du} dias − {_desc_vt:.0%} da base salarial", ce.FTE.sum(), 'CLT+estag')
        _add(oi, m, '01.01.03.06', tot * _ben('SV', m), f"Seguro de vida: {tot:.1f} pessoas x R$ {_ben('SV', m):,.2f}", tot, 'pessoa-mês')
        vg = _goi[_goi == oi].index
        cur = _g.loc[vg, m]
        ef = _pv.loc[vg]
        plano = (cur * ef.PLANO_SAUDE.map(_pl).fillna(0)).sum()
        _add(oi, m, '01.01.03.05', plano, 'Plano de saúde: vagas do histograma x plano da vaga (EFETIVO)', (cur * ef.PLANO_SAUDE.map(_pl).fillna(0).gt(0)).sum(), 'vidas')
        _add(oi, m, '01.01.03.07', (cur * pd.to_numeric(ef.AJUDA_CUSTO, errors='coerce').fillna(0)).sum(), 'Ajuda de custo: vagas do histograma x valor da vaga (EFETIVO)', cur.sum(), 'pessoa-mês')
        _add(oi, m, '01.02.02.02', (cur * pd.to_numeric(ef.LOCACAO_VEICULO, errors='coerce').fillna(0)).sum(), 'Locação de veículo: vagas x valor da vaga (EFETIVO)', cur.sum(), 'pessoa-mês')
        ne, ns, np_ = _ent.loc[vg, m].sum(), _sai.loc[vg, m].sum(), _per.loc[vg, m].sum()
        _add(oi, m, '01.02.01.01', (ne + ns + np_) * _ben('EXAM', m), f"Exames: {ne} admissionais + {ns} demissionais + {np_} periódicos x R$ {_ben('EXAM', m):,.2f}", ne + ns + np_, 'exames')
_acp = pd.DataFrame(_rows, columns=['OI', 'MES', 'WBS', 'VALOR', 'ORIGEM', 'ITEM', 'QTD', 'UN'])
proj.append(_acp)

# Custos previstos e fornecedores (entrada manual)
for aba, idc, org in (('CUSTOS_PREVISTOS', ['OI', 'WBS', 'DESCRICAO', 'ORIGEM'], None),
                      ('FORNECEDORES', ['OI', 'WBS', 'FORNECEDOR', 'PEDIDO', 'ESCOPO', 'STATUS', 'VALOR_CONTRATADO', 'MEDIDO_ATE_REF', 'ULTIMA_MEDICAO', 'SALDO_A_PREVER'], 'Fornecedores (MF)')):
    d = pd.read_excel(x, aba, dtype={'WBS': str})
    d = d[d.OI.notna()] if 'OI' in d else d
    if aba == 'FORNECEDORES' and len(d):
        med = ex[~ex.WBS.astype(str).str.startswith('01.04')].groupby(['COLETOR', 'FORNECEDOR']).VALOR.sum()  # bruto, sem créditos PIS/COFINS
        mc_ = [c for c in d.columns if c not in idc]
        fut_ = [c for c in mc_ if pd.to_datetime(c, errors='coerce') is not pd.NaT and pd.to_datetime(c) > REF]
        for _, f in d.iterrows():
            # linha de pedido (PEDIDO preenchido): faturado = MEDIDO_ATE_REF do relatório de pedidos; sem pedido: medido pelo extrato
            m_ = float(f.MEDIDO_ATE_REF) if pd.notna(f.PEDIDO) and pd.notna(f.MEDIDO_ATE_REF) else med.get((f.OI, f.FORNECEDOR), 0.0)
            pv = pd.to_numeric(f[fut_], errors='coerce').fillna(0).sum()
            if pd.notna(f.VALOR_CONTRATADO) and abs(f.VALOR_CONTRATADO - m_ - pv) > 1:
                avisos.append(f"MF {f.OI} {f.FORNECEDOR} {'' if pd.isna(f.PEDIDO) else f.PEDIDO}: contratado {f.VALOR_CONTRATADO:,.0f} − medido {m_:,.0f} − previsto {pv:,.0f} = saldo {f.VALOR_CONTRATADO - m_ - pv:,.0f}.")
    if len(d):
        l = wide_to_long(d.assign(_i=d.index), idc + ['_i']) if aba == 'FORNECEDORES' else wide_to_long(d, idc)
        l = l[l.MES > REF]
        l['ORIGEM'] = org or 'Custos previstos'
        if len(l):
            if 'FORNECEDOR' in l:
                # pedido: fornecedor, nº, total do pedido, já faturado e a faturar (o que está previsto nos meses futuros)
                _fut = pd.to_numeric(d[fut_].stack(), errors='coerce').groupby(level=0).sum() if fut_ else pd.Series(dtype=float)
                _rot = {i: (f"{r.FORNECEDOR} · pedido {int(r.PEDIDO) if isinstance(r.PEDIDO, float) else r.PEDIDO} · total R$ {float(r.VALOR_CONTRATADO):,.0f}"
                            f" · faturado R$ {float(r.MEDIDO_ATE_REF or 0):,.0f} · a faturar R$ {float(_fut.get(i, 0)):,.0f}".replace(',', '.'))
                        if pd.notna(r.PEDIDO) and pd.notna(r.VALOR_CONTRATADO) else str(r.FORNECEDOR) for i, r in d.iterrows()}
                l['ITEM'] = l['_i'].map(_rot) if '_i' in l else l.FORNECEDOR.astype(str)
            else:
                l['ITEM'] = l.DESCRICAO.astype(str)
            proj.append(l[['OI', 'MES', 'WBS', 'VALOR', 'ORIGEM', 'ITEM']])

# TI (OI compartilhado): licenças por pessoa-mês, hardware por vaga nova, nuvem fixa por mês (aba TI_PREMISSAS)
try:
    tip = pd.read_excel(x, 'TI_PREMISSAS', dtype={'WBS': str}); tip = tip[tip.REGRA.isin(['FIXO_MENSAL', 'POR_PESSOA_MES', 'POR_NOVA_VAGA', 'CONTRATO_ATUAL'])]
except ValueError:
    tip = pd.DataFrame()
if len(tip):
    _fimeng = fte[fte.FTE > 0].MES.max(); _fut = [m for m in FUT if m <= _fimeng]
    _pm_fut = pf.groupby('MES').FTE.sum()
    _ini = fte.groupby('VAGA').MES.min(); _nv = _ini.value_counts()
    ti_idx = []
    # Licenças pelo histograma de software do TI (quantidade x preço mensal), direto na OI
    try:
        tl = pd.read_excel(x, 'TI_LICENCAS'); tl['MES'] = pd.to_datetime(tl.MES)
        _tp = pd.read_excel(x, 'TI_PRECOS')
        _dv = _tp.MODELO.map({'Mensal': 1, 'Trimestral': 3, 'Anual': 12})
        _calc = pd.to_numeric(_tp.PRECO_LISTA, errors='coerce') * pd.to_numeric(_tp.CAMBIO, errors='coerce').fillna(1) / _dv
        _tp['PRECO_MES_RS'] = _calc.where(_calc.notna(), pd.to_numeric(_tp.PRECO_MES_RS, errors='coerce'))  # recalcula se mudar preço/câmbio
        _tp.loc[_tp.OBS.astype(str).str.contains('Fora da projeção', case=False), 'PRECO_MES_RS'] = 0
        tpr = _tp.set_index('SOFTWARE').PRECO_MES_RS.fillna(0)
        _jaok = set(_tp[_tp.MODELO.astype(str).str.startswith('Perp') | _tp.OBS.astype(str).str.contains('incluso', case=False)].SOFTWARE)
        tl = tl[tl.MES.isin(FUT) & tl.OI.isin(OIS)]
        tl['VALOR'] = tl.QTD * tl.SOFTWARE.map(tpr).fillna(0)
        _semp = sorted(set(tl[tl.QTD > 0].SOFTWARE) - set(tpr[tpr > 0].index) - _jaok)
        proj.append(tl.rename(columns={'SOFTWARE': 'ITEM'}).assign(QTD=tl.QTD, UN='licença-mês', WBS='01.02.04.02', ORIGEM='TI: histograma de software')[['OI', 'MES', 'WBS', 'VALOR', 'ORIGEM', 'ITEM', 'QTD', 'UN']])
        for o_, v_ in tl.groupby('OI').VALOR.sum().items():
            ti_idx.append(dict(WBS='01.02.04.02', DESCRICAO=f'Licenças {o_} (histograma de software)', REGRA='HISTOGRAMA_SOFTWARE', UNIDADE='licença-mês',
                               BASE=tl[tl.OI == o_].QTD.sum(), VALOR_UNIT=np.nan, PROJETADO=v_))
        avisos.append(f"TI licenças pelo histograma de software ({', '.join(sorted(set(tl.OI)))}): R$ {tl.VALOR.sum():,.0f}. Sem preço (fora da conta): {', '.join(_semp)}.")
        OIS_SW = set(tl.OI)
    except ValueError:
        OIS_SW = set()
    for _, t in tip.iterrows():
        nb = int(t.MESES_BASE) if pd.notna(t.MESES_BASE) else 12; jan = [m for m in MESES if m <= REF][-nb:]
        gasto = real[(real.OI == OI_SH) & (real.ORIGEM == 'Extrato') & (real.WBS == t.WBS) & real.MES.isin(jan)].VALOR.sum()
        _exc = str(t.get('EXCLUIR_FORNECEDOR', '') or '').strip()
        if _exc and _exc.lower() != 'nan':
            gasto -= ex[(ex.COLETOR == OI_SH) & (ex.ORIGEM_F == 'Extrato') & (ex.WBS == t.WBS) & ex.MES.isin(jan) & ex.FORNECEDOR.astype(str).str.contains(_exc, case=False)].VALOR.sum()
        if t.REGRA == 'CONTRATO_ATUAL':
            _oc = [o.strip() for o in str(t.OIS).split(',')]; _f = fte[fte.OI.isin(_oc)]
            _b = _f[_f.MES == REF].FTE.sum(); _po = pf[pf.OI.isin(_oc)].groupby(['OI', 'MES'], as_index=False).FTE.sum()
            _tm = _po.groupby('MES').FTE.transform('sum')
            _po['VALOR'] = float(t.VALOR) * (_tm / _b).clip(upper=1) * _po.FTE / _tm
            proj.append(_po[['OI', 'MES', 'VALOR']].assign(WBS=t.WBS, ORIGEM='TI: ' + str(t.DESCRICAO), ITEM=f'R$ {float(t.VALOR):,.0f}/mês x pessoas previstas ÷ pessoas de {REF:%m/%y}', QTD=_po.FTE, UN='pessoa-mês'))
            ti_idx.append(dict(WBS=t.WBS, DESCRICAO=f"{t.DESCRICAO} ({', '.join(_oc)})", REGRA=t.REGRA, UNIDADE='mês', VALOR_UNIT=float(t.VALOR), PROJETADO=_po.VALOR.sum()))
            avisos.append(f"TI {t.DESCRICAO}: R$ {float(t.VALOR):,.0f}/mês, caindo com as pessoas previstas de {', '.join(_oc)}; projetado R$ {_po.VALOR.sum():,.0f} até {_po.MES.max():%m/%Y}.")
            continue
        if t.REGRA == 'POR_PESSOA_MES':
            base_ = fte[fte.MES.isin(jan)].FTE.sum(); un = 'pessoa-mês'  # mesma régua do futuro: pessoas do histograma
            v = t.VALOR if pd.notna(t.VALOR) else (gasto / base_ if base_ else 0)
            if OIS_SW:  # só as OIs sem histograma de software, lançado direto em cada OI
                _po = pf[~pf.OI.isin(OIS_SW)].groupby(['OI', 'MES'], as_index=False).FTE.sum()
                _po['VALOR'] = _po.FTE * v
                proj.append(_po[['OI', 'MES', 'VALOR']].assign(WBS=t.WBS, ORIGEM='TI: licenças por pessoa', ITEM=f'Licenças (sem {_exc}) por pessoa', QTD=_po.FTE, UN='pessoa-mês'))
                ti_idx.append(dict(WBS=t.WBS, DESCRICAO=t.DESCRICAO + ' (' + ', '.join(sorted(set(_po.OI))) + ')', REGRA=t.REGRA, GASTO_BASE=gasto, BASE=base_,
                                   UNIDADE=un, VALOR_UNIT=v, PROJETADO=_po.VALOR.sum()))
                avisos.append(f"TI {t.WBS} {t.DESCRICAO} ({', '.join(sorted(set(_po.OI)))}): R$ {v:,.0f} por pessoa-mês (incorrido R$ {gasto:,.0f} ÷ {base_:,.0f} pessoa-mês do histograma); projetado R$ {_po.VALOR.sum():,.0f}.")
                continue
            q = pd.Series({m: _pm_fut.get(m, 0) for m in _fut})
        elif t.REGRA == 'POR_NOVA_VAGA':
            base_ = _nv[_nv.index.isin(jan)].sum(); un = 'vaga nova'
            v = t.VALOR if pd.notna(t.VALOR) else (gasto / base_ if base_ else 0)
            q = pd.Series({m: _nv.get(m, 0) for m in _fut})
        else:
            base_ = np.nan; un = 'mês'; v = float(t.VALOR or 0); q = pd.Series({m: 1.0 for m in _fut})
        if len(q):
            proj.append(pd.DataFrame({'OI': OI_SH, 'MES': q.index, 'WBS': t.WBS, 'VALOR': q.values * v, 'ORIGEM': 'TI (premissa)', 'ITEM': t.DESCRICAO, 'QTD': q.values, 'UN': un}))
        ti_idx.append(dict(WBS=t.WBS, DESCRICAO=t.DESCRICAO, REGRA=t.REGRA, GASTO_BASE=gasto, BASE=base_, UNIDADE=un, VALOR_UNIT=v, PROJETADO=float((q * v).sum())))
        avisos.append(f"TI {t.WBS} {t.DESCRICAO}: R$ {v:,.0f} por {un}" + (f" (incorrido R$ {gasto:,.0f} ÷ {base_:,.0f} {un} do histograma em {len(jan)} meses)" if pd.isna(t.VALOR) else '') + f"; projetado R$ {(q * v).sum():,.0f} até {_fimeng:%m/%Y}.")
    ti_idx = pd.DataFrame(ti_idx)
else:
    ti_idx = pd.DataFrame()

# Receita
rc = pd.read_excel(x, 'RECEITA')
rec = wide_to_long(rc, ['OI', 'ITEM', 'DESCRICAO', 'TIPO'])
rec = rec.groupby(['OI', 'MES', 'TIPO'], as_index=False).VALOR.sum()
rec_pr = rec.copy()
# Medição prevista do Planejamento (aba MEDICAO_PLANEJAMENTO, gerada pelo importar_planejamento.py)
comp_rec = pd.DataFrame(); EV_FORMA = []; PPU_TOT = pd.Series(dtype=float); poc_ois = []; rec_ev = pd.DataFrame(columns=['OI', 'MES', 'VALOR', 'TIPO'])
if 'MEDICAO_PLANEJAMENTO' in x.sheet_names and str(P.get('FONTE_RECEITA_FUTURA', 'PLANEJAMENTO')).upper().startswith('PLAN'):
    mp = pd.read_excel(x, 'MEDICAO_PLANEJAMENTO', header=1)
    mes_arq = pd.Timestamp(pd.read_excel(x, 'MEDICAO_PLANEJAMENTO', header=None, nrows=1).iloc[0, 1])
    # itens 'Eventual' do Planejamento que na verdade são receita base (ex.: PPU sob demanda 1054E)
    for par in [q.strip() for q in str(P.get('EVENTUAL_COMO_BASE', '') or '').split(';') if ':' in q]:
        o_, it_ = [z.strip() for z in par.split(':', 1)]
        msk = (mp.OI == o_) & (mp.ITEM.astype(str).str.strip() == it_) & (mp.TIPO == 'Eventual')
        if msk.any():
            mp.loc[msk, 'TIPO'] = 'PPU (sob demanda)'
            avisos.append(f"{o_}: item {it_} (R$ {mp[msk].VALOR_ITEM.sum():,.0f}) tratado como receita base PPU sob demanda, pela medição prevista do Planejamento (não é eventual).")
    PPU_TOT = mp[mp.TIPO == 'PPU (sob demanda)'].groupby('OI').VALOR_ITEM.sum()
    ev = mp[mp.TIPO == 'Eventual']
    mp = mp[mp.TIPO != 'Eventual']
    mc_ = [c for c in mp.columns if isinstance(c, (dt.datetime, pd.Timestamp))]
    pl = mp.melt(id_vars=['OI', 'TIPO'], value_vars=mc_, var_name='MES', value_name='VALOR')
    pl['MES'] = pd.to_datetime(pl.MES); pl = pl[(pl.MES > REF) & (pl.VALOR != 0)]
    pl = pl.groupby(['OI', 'MES', 'TIPO'], as_index=False).VALOR.sum()
    ois_pl = set(mp.OI)
    # receita eventual: fica separada; o painel liga/desliga (custo associado = só overhead + contingência)
    if len(ev):
        rec_ev = ev.melt(id_vars=['OI'], value_vars=mc_, var_name='MES', value_name='VALOR')
        rec_ev['MES'] = pd.to_datetime(rec_ev.MES); rec_ev = rec_ev[(rec_ev.MES > REF) & (rec_ev.VALOR.fillna(0) != 0)]
        rec_ev = rec_ev.groupby(['OI', 'MES'], as_index=False).VALOR.sum().assign(TIPO='Eventual')
    if 'EVENTUAL_PREVISTA' in x.sheet_names:
        evp = pd.read_excel(x, 'EVENTUAL_PREVISTA'); evp = evp[evp.RECEITA.fillna(0) > 0]
        if len(evp):
            rec_ev = rec_ev[~rec_ev.OI.isin(evp.OI)]; _l = []
            for _, e_ in evp.iterrows():
                _cu = e_.HH * e_.RS_HH_CUSTO if pd.notna(e_.HH) and pd.notna(e_.RS_HH_CUSTO) else 0
                if str(e_.get('FORMA', '') or '').upper().startswith('CONTR') or pd.isna(e_.INICIO):
                    EV_FORMA.append(dict(OI=e_.OI, RECEITA=e_.RECEITA, CUSTO=_cu, DESC=e_.DESCRICAO)); continue
                ms_ = pd.date_range(pd.Timestamp(e_.INICIO), pd.Timestamp(e_.FIM), freq='MS'); ms_ = ms_[ms_ > REF]
                if len(ms_): _l.append(pd.DataFrame({'OI': e_.OI, 'MES': ms_, 'VALOR': e_.RECEITA / len(ms_), 'TIPO': 'Eventual',
                                                     'CUSTO': _cu / len(ms_), 'DESC': e_.DESCRICAO}))
            if _l: rec_ev = pd.concat([rec_ev] + _l, ignore_index=True)
    # As Built sem mês no Planejamento: últimos 3 meses com pessoal no histograma (Matheus 18/11)
    for oi in ois_pl:
        vab = mp[(mp.OI == oi) & (mp.TIPO == 'As Built')].VALOR_ITEM.sum()
        if vab > 0 and not len(pl[(pl.OI == oi) & (pl.TIPO == 'As Built')]) and not len(rec[(rec.OI == oi) & (rec.MES > REF) & (rec.TIPO == 'As Built')]):
            ms = sorted(fte[(fte.OI == oi) & (fte.FTE > 0) & (fte.MES > REF)].MES.unique())[-3:]
            if ms:
                pl = pd.concat([pl, pd.DataFrame({'OI': oi, 'MES': ms, 'TIPO': 'As Built', 'VALOR': vab / len(ms)})], ignore_index=True)
                avisos.append(f"{oi}: As Built R$ {vab:,.0f} distribuído em {', '.join(f'{m:%m/%Y}' for m in pd.to_datetime(ms))} (últimos 3 meses com pessoal no histograma).")
    # realizado do mês do arquivo para OI sem receita realizada na PR (ex.: down payment 1054E/1055E)
    add_real = []
    for oi in ois_pl:
        if rec_pr[(rec_pr.OI == oi) & (rec_pr.MES <= REF)].VALOR.abs().sum() < 1 and mes_arq <= REF:
            v = mp[mp.OI == oi].groupby('TIPO').MES_ATUAL.sum()
            for t, vv in v.items():
                if vv: add_real.append({'OI': oi, 'MES': mes_arq, 'TIPO': t, 'VALOR': vv})
            if v.sum(): avisos.append(f"{oi}: receita de {mes_arq:%m/%Y} (R$ {v.sum():,.0f}) veio da medição do Planejamento – a PR do ACP não tinha realizado.")
    # futuro: Planejamento; As Built da PR quando o Planejamento não prevê As Built
    keep = rec[(rec.MES <= REF) | (~rec.OI.isin(ois_pl))]
    ab = rec[(rec.MES > REF) & rec.OI.isin(ois_pl) & (rec.TIPO == 'As Built')]
    ab = ab[~ab.OI.isin(pl[pl.TIPO == 'As Built'].OI)]
    rec = pd.concat([keep, pl, ab, pd.DataFrame(add_real)], ignore_index=True)
    # acerto do realizado: total medido (Planejamento + itens já medidos fora dele) x realizado da PR
    CRIT = str(P.get('CRITERIO_RECEITA', 'AVANCO_FISICO')).upper()
    if CRIT.startswith('MED') and str(P.get('AJUSTE_REALIZADO_AO_MEDIDO', 'SIM')).upper().startswith('S'):
        fora = pd.read_excel(x, 'MEDIDO_FORA_PLANEJ').groupby('OI').VALOR_MEDIDO.sum() if 'MEDIDO_FORA_PLANEJ' in x.sheet_names else pd.Series(dtype=float)
        med = (mp.ACUM_ANTERIOR.fillna(0) + mp.MES_ATUAL.fillna(0)).groupby(mp.OI).sum().add(fora, fill_value=0)
        for oi, mv in med.items():
            rr_ = rec[(rec.OI == oi) & (rec.MES <= REF)].VALOR.sum(); dif = mv - rr_
            if abs(dif) > 1:
                rec = pd.concat([rec, pd.DataFrame([{'OI': oi, 'MES': REF, 'TIPO': 'Ajuste ao medido (Planejamento)', 'VALOR': dif}])], ignore_index=True)
                avisos.append(f"{oi}: receita realizada acertada em R$ {dif:,.0f} no mês {REF:%m/%Y} (medido acumulado R$ {mv:,.0f} x realizado da PR R$ {rr_:,.0f}).")
    # Critério econômico (CPC 47, método de produto): receita = % avanço físico real x preço global.
    # Aditivos/reajustes entram à parte pelo medido. OI sem avanço real -> POC por custo (bloco abaixo).
    A_PARTE = ('Aditivos', 'Reajustes', 'PPU (sob demanda)'); poc_ois = []
    if CRIT.startswith('AVAN'):
        avr = pd.read_excel(x, 'AVANCO_FISICO'); avr['MES'] = pd.to_datetime(avr.MES); av_all = avr.copy()
        avr = avr[avr.PCT_REAL_ACUM.notna() & (avr.MES <= REF)].sort_values('MES')
        for _, c in contr[contr.Receita.fillna(0) > 0].iterrows():
            oi, PG = c.OI, float(c.Receita)
            r_oi = rec[rec.OI == oi]; a = avr[avr.OI == oi]; novos = []
            # As Built fica fora do avanço (Matheus 17/12: receita = medição por avanço x 2 = Projeto Executivo);
            # entra nos meses próprios do As Built. PG do avanço = contrato - As Built.
            AB = float(rec_pr[(rec_pr.OI == oi) & (rec_pr.TIPO == 'As Built')].VALOR.sum()) if len(a) else 0.0
            if AB > 0: PG -= AB
            PROT = A_PARTE + (('As Built',) if AB > 0 else ())
            for tp in A_PARTE:
                ap = mp[(mp.OI == oi) & (mp.TIPO == tp)]
                dif_ap = (ap.ACUM_ANTERIOR.fillna(0) + ap.MES_ATUAL.fillna(0)).sum() - r_oi[(r_oi.MES <= REF) & (r_oi.TIPO == tp)].VALOR.sum()
                if len(ap) and abs(dif_ap) > 1:
                    novos.append({'OI': oi, 'MES': REF, 'TIPO': f'{tp} (ajuste ao medido)', 'VALOR': dif_ap})
            if len(a):
                pct = float(a.PCT_REAL_ACUM.iloc[-1])
                real_pg = r_oi[(r_oi.MES <= REF) & ~r_oi.TIPO.isin(PROT)].VALOR.sum()
                forma = r_oi[(r_oi.MES > REF) & ~r_oi.TIPO.isin(PROT)].groupby('MES').VALOR.sum()
                prv = av_all[(av_all.OI == oi) & (av_all.MES > REF) & av_all.PCT_PREVISTO_ACUM.notna()].sort_values('MES')
                usa_prv = len(prv) > 0 and prv.PCT_PREVISTO_ACUM.max() > pct
                if usa_prv:  # curva prevista: saldo na proporção do avanço previsto de cada mês
                    d_ = prv.set_index('MES').PCT_PREVISTO_ACUM.clip(lower=pct).cummax().diff().fillna(prv.PCT_PREVISTO_ACUM.clip(lower=pct).iloc[0] - pct)
                    forma = d_[d_ > 0]
                saldo = (1 - pct) * PG; aj = pct * PG - real_pg
                if len(a) >= 2:  # histórico mensal de avanço (BM): receita do mês = Δ% avanço x preço global
                    s_ = a.set_index('MES').PCT_REAL_ACUM.sort_index()
                    s_ = s_.reindex(pd.date_range(s_.index.min(), REF, freq='MS')).ffill()
                    dlt = s_.diff().fillna(s_.iloc[0])
                    rec = rec[~((rec.OI == oi) & (rec.MES <= REF) & ~rec.TIPO.isin(PROT))]
                    novos += [{'OI': oi, 'MES': m_, 'TIPO': 'Contrato (avanço físico do mês)', 'VALOR': v_ * PG} for m_, v_ in dlt.items() if v_]
                    aj = None
                else:
                    novos.append({'OI': oi, 'MES': REF, 'TIPO': 'Ajuste ao avanço físico', 'VALOR': aj})
                rec = rec[~((rec.OI == oi) & (rec.MES > REF) & ~rec.TIPO.isin(PROT))]
                if forma.sum() > 0:
                    f_ = (forma / forma.sum() * saldo).rename('VALOR').reset_index().assign(OI=oi, TIPO='Preço global (saldo pelo avanço)')
                    rec = pd.concat([rec, f_], ignore_index=True)
                avisos.append((f"{oi}: As Built R$ {AB:,.0f} fora do avanço (entra nos meses do As Built). " if AB > 0 else '') + f"{oi}: receita pelo avanço físico: {pct:.1%} x preço global R$ {PG:,.0f} = R$ {pct * PG:,.0f}; PR tinha R$ {real_pg:,.0f} " + (f"-> ajuste R$ {aj:,.0f} em {REF:%m/%Y}. " if aj is not None else f"(diferença R$ {pct * PG - real_pg:,.0f}); receita realizada refeita mês a mês pelo avanço do BM. ") +
                              f"Saldo R$ {saldo:,.0f} distribuído " + ("pela curva de avanço previsto." if usa_prv else "na forma da medição prevista (falta curva de avanço previsto)."))
            elif oi in ois_pl:
                rec = rec[~((rec.OI == oi) & ~rec.TIPO.isin(A_PARTE))]; poc_ois.append(oi)
            if novos: rec = pd.concat([rec, pd.DataFrame(novos)], ignore_index=True)
        avisos[:] = [a_ for a_ in avisos if not any(a_.startswith(o + ': receita de') for o in poc_ois)]
    sem_ab = [o for o in ois_pl if not len(rec[(rec.OI == o) & (rec.TIPO == 'As Built')]) and mp[(mp.OI == o) & (mp.TIPO == 'As Built')].VALOR_ITEM.sum() > 0]
    for o in []: avisos.append(f"{o}: As Built (R$ {mp[(mp.OI == o) & (mp.TIPO == 'As Built')].VALOR_ITEM.sum():,.0f}) sem mês previsto no Planejamento – fora da receita.")
    comp_rec = pd.concat([rec_pr[rec_pr.MES > REF].groupby('OI').VALOR.sum().rename('RECEITA_FUTURA_PR_ACP'),
                          rec[rec.MES > REF].groupby('OI').VALOR.sum().rename('RECEITA_FUTURA_USADA')], axis=1).fillna(0).reset_index()
    comp_rec['DIFERENCA'] = comp_rec.RECEITA_FUTURA_USADA - comp_rec.RECEITA_FUTURA_PR_ACP
# OI sem receita na aba RECEITA: estima pela curva de custo (POC) sobre a receita do contrato
_cst = pd.concat([real, *[p for p in proj if len(p) and 'Histograma' in str(p.ORIGEM.iloc[0]) or 'Custos' in str(p.ORIGEM.iloc[0])]]) if len(proj) else real
for _, c in contr.iterrows():
    if c.Receita and c.Receita > 0 and rec[(rec.OI == c.OI) & ~rec.TIPO.isin(('Aditivos', 'Reajustes', 'PPU (sob demanda)'))].VALOR.abs().sum() < 1:
        cc = _cst[_cst.OI == c.OI].groupby('MES').VALOR.sum()
        if cc.sum() > 0:
            add = (cc / cc.sum() * c.Receita).rename('VALOR').reset_index().assign(OI=c.OI, TIPO='Estimada por POC (custo)')
            rec = pd.concat([rec, add], ignore_index=True)
            if c.OI in poc_ois: avisos.append(f"{c.OI}: sem avanço físico real em AVANCO_FISICO – receita de R$ {c.Receita:,.0f} reconhecida por POC (custo incorrido ÷ custo total previsto). Down payment medido não vira receita.")
            else: avisos.append(f"{c.OI}: sem curva na aba RECEITA – receita de R$ {c.Receita:,.0f} distribuída pela curva de custo (POC). Preencher a curva real.")
rec['STATUS'] = np.where(rec.MES <= REF, 'REAL', 'PROJ')
# eventual na forma da receita a reconhecer do contrato (mesmos % mensais) – Matheus 18/11
for e_ in EV_FORMA:
    fm = rec[(rec.OI == e_['OI']) & (rec.MES > REF) & ~rec.TIPO.isin(('Eventual',))].groupby('MES').VALOR.sum(); fm = fm[fm > 0]
    if fm.sum() > 0:
        w_ = fm / fm.sum()
        rec_ev = pd.concat([rec_ev, pd.DataFrame({'OI': e_['OI'], 'MES': w_.index, 'VALOR': w_.values * e_['RECEITA'], 'TIPO': 'Eventual',
                                                  'CUSTO': w_.values * e_['CUSTO'], 'DESC': e_['DESC']})], ignore_index=True)
        avisos.append(f"{e_['OI']}: eventual distribuída nos mesmos % mensais da receita a reconhecer do contrato ({w_.index.min():%m/%Y} a {w_.index.max():%m/%Y}).")
if len(rec_ev):
    avisos.append("Receita eventual separada (marcar no painel para incluir; custo = HH previsto x R$/HH da meta, quando informado, + overhead + contingência): " + ', '.join(f"{o} receita R$ {v:,.0f}" + (f" / custo R$ {c:,.0f}" if c else "") for o, (v, c) in rec_ev.assign(CUSTO=rec_ev.get('CUSTO', 0)).fillna({'CUSTO': 0}).groupby('OI')[['VALOR', 'CUSTO']].sum().iterrows()))

# Overhead no incorrido (Matheus 02/12): overhead = % premissa x receita incorrida do mês, igual ao projetado.
# Sem isso o incorrido fica sem overhead e aparece como economia. Calculado depois da receita (a POC usa o custo sem overhead).
_ro = rec[rec.MES <= REF].groupby(['OI', 'MES'], as_index=False).VALOR.sum()
_ro = _ro[_ro.VALOR.abs() > 0.005]
if len(_ro):
    real = pd.concat([real, _ro.assign(WBS='01.04.01.01', VALOR=_ro.VALOR * P['PCT_OVERHEAD'], ORIGEM='% Overhead x receita incorrida', TIPO='REAL')[['OI', 'MES', 'WBS', 'VALOR', 'ORIGEM', 'TIPO']]], ignore_index=True)
    avisos.append(f"Overhead no incorrido: {P['PCT_OVERHEAD']:.1%} x receita incorrida = R$ {_ro.VALOR.sum() * P['PCT_OVERHEAD']:,.0f} (" + ', '.join(f"{o_} R$ {v_ * P['PCT_OVERHEAD']:,.0f}" for o_, v_ in _ro.groupby('OI').VALOR.sum().items()) + ").")
# Overhead e contingência sobre receita futura
rf = rec[rec.MES > REF].groupby(['OI', 'MES'], as_index=False).VALOR.sum()
proj.append(rf.assign(WBS='01.04.01.01', VALOR=rf.VALOR * P['PCT_OVERHEAD'], ORIGEM='% Overhead x receita', QTD=rf.VALOR, UN='R$ de receita', ITEM=f"Overhead {P['PCT_OVERHEAD']:.1%} da receita"))
proj.append(rf.assign(WBS='01.04.01.02', VALOR=rf.VALOR * P['PCT_CONTINGENCIA'], ORIGEM='% Contingência x receita', QTD=rf.VALOR, UN='R$ de receita', ITEM=f"Contingência {P['PCT_CONTINGENCIA']:.1%} da receita"))
proj = pd.concat(proj, ignore_index=True)
proj = proj[proj.MES.isin(FUT)]
proj['TIPO'] = 'PROJ'

# Projeções feitas no site (tela "Projeções", usuário admin). O RODAR_MOTOR.bat baixa do Supabase para PROJECOES_SITE.csv.
# Cada linha SUBSTITUI a projeção do motor para aquela OI x rubrica.
_psf = os.path.join(os.path.dirname(os.path.abspath(BASE)), 'PROJECOES_SITE.csv')
PROJ_SITE = []
if os.path.exists(_psf):
    _ps_ = pd.read_csv(_psf, sep=';', decimal=',', dtype={'wbs': str, 'oi': str, 'ini': str, 'fim': str})
    _novas = []
    for _, q in _ps_.iterrows():
        o, w = str(q.oi), str(q.wbs); met = str(q.metodo).upper()
        ini = max(pd.Timestamp(str(q.ini)[:7] + '-01') if str(q.ini) not in ('', 'nan') else FUT[0], FUT[0]) if FUT else None
        fim = pd.Timestamp(str(q.fim)[:7] + '-01') if str(q.fim) not in ('', 'nan') else (FUT[-1] if FUT else None)
        ms_ = [m for m in FUT if ini <= m <= fim] if FUT else []
        if met == 'MEDIA':
            n_ = int(q.n) if q.n == q.n and q.n else 3; ult_ = [m for m in MESES if m <= REF][-n_:]
            v = real[(real.OI == o) & (real.WBS == w) & real.MES.isin(ult_)].VALOR.sum() / max(len(ult_), 1)
        elif met == 'TOTAL': v = float(q.valor) / max(len(ms_), 1)
        else: v = float(q.valor)
        proj = proj[~((proj.OI == o) & (proj.WBS == w))]
        if ms_ and abs(v) > 0.005:
            _novas.append(pd.DataFrame({'OI': o, 'MES': ms_, 'WBS': w, 'VALOR': v, 'ORIGEM': 'Projeção manual (site)', 'ITEM': (str(q.obs) if str(q.obs) != 'nan' else w), 'TIPO': 'PROJ'}))
        PROJ_SITE.append(dict(OI=o, WBS=w, METODO=met, VALOR_MES=v, MESES=len(ms_)))
    if _novas: proj = pd.concat([proj] + _novas, ignore_index=True)
    avisos.append(f"Projeções do site aplicadas: {len(PROJ_SITE)} rubricas (PROJECOES_SITE.csv).")

# ---------------- 4. RATEIO FUTURO DO OI COMPARTILHADO ----------------
sh_proj = proj[proj.OI == OI_SH]
chave = hh_prev[(hh_prev.MES.isin(FUT)) & (hh_prev.OI != OI_SH)].copy()
chave['PCT'] = chave.HH / chave.groupby('MES').HH.transform('sum')
# mês sem HH prevista nas obras: usa a chave do último mês anterior que tem HH (senão, o próximo)
_mk = sorted(chave.loc[chave.HH > 0, 'MES'].unique())
def _mes_chave(m):
    if m in _mk: return m
    ant = [k for k in _mk if k < m]; dep = [k for k in _mk if k > m]
    return ant[-1] if ant else (dep[0] if dep else pd.NaT)
sh_proj = sh_proj.assign(MES_K=sh_proj.MES.map(_mes_chave))
_emp = sh_proj[sh_proj.MES_K.notna() & (sh_proj.MES_K != sh_proj.MES)]
if len(_emp): avisos.append(f"Rateio {OI_SH}: R$ {_emp.VALOR.sum():,.0f} projetados em meses sem HH prevista nas obras ({', '.join(sorted({m.strftime('%m/%Y') for m in _emp.MES}))}) rateados pela HH do último mês com HH.")
rat = sh_proj.merge(chave[['OI', 'MES', 'PCT']].rename(columns={'OI': 'OI_DEST', 'MES': 'MES_K'}), on='MES_K')
rat_in = rat.assign(OI=rat.OI_DEST, VALOR=rat.VALOR * rat.PCT, ORIGEM='Rateio ' + OI_SH + ' (HH previsto)', ITEM=rat.ORIGEM + ': ' + rat.ITEM.fillna(rat.WBS).astype(str), QTD=np.nan, UN='')[['OI', 'MES', 'WBS', 'VALOR', 'ORIGEM', 'ITEM', 'QTD', 'UN']]
sem_chave = sh_proj[sh_proj.MES_K.isna()]
if len(sem_chave): avisos.append(f"Rateio {OI_SH}: R$ {sem_chave.VALOR.sum():,.0f} projetados em meses sem HH previsto nas outras OIs (fica no {OI_SH}).")
rat_out = rat.groupby(['MES'], as_index=False).VALOR.sum()
pes = rat[rat.WBS.str.startswith('01.01')].groupby('MES').apply(lambda d: (d.VALOR * d.PCT).sum()).rename('P')
tot = rat.groupby('MES').apply(lambda d: (d.VALOR * d.PCT).sum()).rename('T')
ro = pd.concat([pes, tot], axis=1).fillna(0).reset_index()
rat_out = pd.concat([ro.assign(OI=OI_SH, WBS='01.02.05.01', VALOR=-ro.P),
                     ro.assign(OI=OI_SH, WBS='01.02.05.02', VALOR=-(ro['T'] - ro.P))])[['OI', 'MES', 'WBS', 'VALOR']]
rat_out['ORIGEM'] = 'ND interna projetada (saída)'; rat_out['ITEM'] = np.where(rat_out.WBS == '01.02.05.01', 'Saída de pessoal para os projetos', 'Saída dos demais custos para os projetos')
rat_all = pd.concat([rat_in, rat_out]); rat_all['TIPO'] = 'PROJ'
proj = pd.concat([proj, rat_all], ignore_index=True)

# composição de cada origem da projeção (para abrir no painel): item, quantidade, preço médio, valor, período
_desc = dict(zip(est.WBS, est.DESCRICAO))
_c = proj.copy(); _c['ITEM'] = _c.ITEM.where(_c.ITEM.notna(), _c.WBS)
_c['ITEM'] = _c.ITEM.astype(str).map(lambda v: f"{v} {_desc.get(v, '')}".strip() if v in _desc else v)
_c['UN'] = _c.UN.fillna(''); _c['QTD'] = pd.to_numeric(_c.QTD, errors='coerce')
comp = _c.groupby(['ORIGEM', 'OI', 'ITEM', 'UN'], as_index=False).agg(QTD=('QTD', lambda v: v.sum(min_count=1)), VALOR=('VALOR', 'sum'), INI=('MES', 'min'), FIM=('MES', 'max'))
comp = comp[comp.VALOR.abs() > 0.5]
comp['INI'] = comp.INI.dt.strftime('%Y-%m'); comp['FIM'] = comp.FIM.dt.strftime('%Y-%m')
proj = proj[['OI', 'MES', 'WBS', 'VALOR', 'ORIGEM', 'TIPO']] if 'TIPO' in proj else proj

# ---------------- 5. FATO CUSTO ----------------
fato = pd.concat([real, proj], ignore_index=True)
fato = fato.groupby(['OI', 'MES', 'WBS', 'TIPO', 'ORIGEM'], as_index=False).VALOR.sum()
fato = fato[fato.VALOR.abs() > 0.005]
desc = dict(zip(est.WBS, est.DESCRICAO))
for n in (1, 2, 3):
    fato[f'N{n}'] = fato.WBS.map(lambda w: '.'.join(w.split('.')[:n + 1]) if w != 'PENDENTE' else 'PENDENTE')
    fato[f'N{n}_DESC'] = fato[f'N{n}'].map(desc).fillna('PENDENTE')
fato['DESCRICAO'] = fato.WBS.map(desc).fillna('PENDENTE')
fato['RATEIO'] = fato.ORIGEM.str.contains('rateio|ND interna|ND gerencial', case=False)
fato['GRUPO'] = np.select([fato.WBS.str.startswith('01.01'), fato.WBS.str.startswith('01.04')], ['PESSOAL', 'INDIRETO'], 'NAO_PESSOAL')

# ---------------- 6. ÍNDICES R$/HH ----------------
hh = pd.concat([hh_real, hh_prev[hh_prev.MES > REF].assign(TIPO='PROJ')])
pes_mes = fato[(fato.GRUPO == 'PESSOAL') & ~fato.RATEIO].groupby(['OI', 'MES', 'TIPO'], as_index=False).VALOR.sum()
ind = hh.merge(pes_mes, on=['OI', 'MES', 'TIPO'], how='outer').fillna({'HH': 0, 'VALOR': 0})
ind['RS_HH'] = np.where(ind.HH > 0, ind.VALOR / ind.HH, np.nan)
hhprev_all = hh_prev.rename(columns={'HH': 'HH_HISTOGRAMA'})[['OI', 'MES', 'HH_HISTOGRAMA']]
ind = ind.merge(hhprev_all, on=['OI', 'MES'], how='left')


# ---------------- 6a. PESSOAS: CC x HISTOGRAMA ----------------
# Quem tem custo de pessoal (01.01.01) num OI diferente do OI da vaga no histograma. Lista quem diverge no mês de referência
# e todos os meses em que a divergência aconteceu.
import unicodedata
_nm = lambda v: ' '.join(unicodedata.normalize('NFKD', str(v)).encode('ascii', 'ignore').decode().upper().split())
_pr = ex[(ex.ORIGEM_F == 'Extrato') & ex.WBS.astype(str).str.startswith('01.01.01') & ex['NOME PESSOA'].notna()].copy()
_pr['N'] = _pr['NOME PESSOA'].map(_nm)
# líquido por pessoa/OI/mês: estorno + relançamento no mesmo mês se anulam e não contam como presença no projeto
_pr = _pr.groupby(['N', 'MES', 'COLETOR'], as_index=False).agg(**{'NOME PESSOA': ('NOME PESSOA', 'first'), 'VALOR': ('VALOR', 'sum')})
_pr = _pr[_pr.VALOR > 1]
_cc = _pr.groupby(['N', 'MES']).agg(PESSOA=('NOME PESSOA', 'first'), OI_CC=('COLETOR', lambda v: ', '.join(sorted(set(v)))), CUSTO=('VALOR', 'sum')).reset_index()
_hv = fte[(fte.FTE > 0.001) & ~fte.NOME.astype(str).str.upper().str.contains('A DEFINIR|EM ANDAMENTO|CANCELAD|ENFLEX')].assign(N=lambda d: d.NOME.map(_nm)).groupby(['N', 'MES']).agg(OI_HIST=('OI', lambda v: ', '.join(sorted(set(v)))),
                                                               VAGA=('VAGA', lambda v: ', '.join(sorted(set(map(str, v)))))).reset_index()
# nome diferente entre TOTVS e histograma (acento, nome do meio, digitação): casa por semelhança e avisa para corrigir
import difflib
_hn = set(_hv.N); _alias = {}
for _n in set(_cc.N) - _hn:
    _t = set(_n.split())
    _c = [h for h in _hn if set(h.split()) <= _t and len(h.split()) >= 2] or difflib.get_close_matches(_n, list(_hn), n=1, cutoff=0.9)
    if len(_c) == 1: _alias[_n] = _c[0]
if _alias:
    avisos.append('Nomes diferentes entre TOTVS e histograma (considerados a mesma pessoa; corrigir no histograma): ' + '; '.join(f"{a} = {b}" for a, b in sorted(_alias.items())) + '.')
_cc['N'] = _cc.N.replace(_alias)
# Histograma INCORRIDO por equipe/função: pessoa-mês = HH rateado da FOPAG/PJ ÷ HH do mês (estagiário pela jornada de estágio).
# Equipe/função = a vaga que a pessoa ocupa no histograma naquele mês (senão, a última vaga dela); OI = onde o custo caiu.
_pvd = pd.DataFrame(_pvh, columns=['NOME', 'OI_V', 'EQUIPE', 'FUNCAO', 'MES', 'Q'])
_pvd = _pvd[~_pvd.NOME.astype(str).str.upper().str.contains('A DEFINIR|EM ANDAMENTO|CANCELAD|^NAN$', regex=True)]
_pvd['N'] = _pvd.NOME.map(_nm)
# soma TODOS os lançamentos da pessoa no mês (estorno/reclassificação entre contas se anula) e só depois descarta o que ficou <= 0
_rx = ex[(pd.to_numeric(ex['HH RATEADO'], errors='coerce').fillna(0) != 0) & ex['NOME PESSOA'].notna()].copy()
hist_real = pd.DataFrame(columns=['OI', 'EQUIPE', 'FUNCAO', 'MES', 'FTE'])
if len(_rx):
    _rx['N'] = _rx['NOME PESSOA'].map(_nm).replace(_alias)
    _rx = _rx.groupby(['N', 'MES', 'COLETOR'], as_index=False)['HH RATEADO'].sum()
    _rx = _rx[_rx['HH RATEADO'] > 0.005]
    _mes_v = _pvd.sort_values('Q').drop_duplicates(['N', 'MES'], keep='last')[['N', 'MES', 'EQUIPE', 'FUNCAO']]
    _ult_v = _pvd.sort_values('MES').drop_duplicates('N', keep='last')[['N', 'EQUIPE', 'FUNCAO']]
    _rx = _rx.merge(_mes_v, on=['N', 'MES'], how='left')
    _sem = _rx.EQUIPE.isna()
    _rx.loc[_sem, ['EQUIPE', 'FUNCAO']] = _rx.loc[_sem, ['N']].merge(_ult_v, on='N', how='left')[['EQUIPE', 'FUNCAO']].values
    _rx['EQUIPE'] = _rx.EQUIPE.fillna('SEM VAGA'); _rx['FUNCAO'] = _rx.FUNCAO.fillna('Sem vaga no histograma')
    _est = set(fte[fte.REGIME == 'ESTAG'].NOME.map(_nm))
    _rx = _rx.merge(cal[['MES', 'HH_NORMAL', 'HH_ESTAG']], on='MES', how='left')
    _rx['FTE'] = _rx['HH RATEADO'] / np.where(_rx.N.isin(_est), _rx.HH_ESTAG, _rx.HH_NORMAL)
    _rx['FTE'] = _rx.FTE.clip(upper=1)  # 1 pessoa conta no máximo 1 vez por mês e obra (2 NFs no mês = PLR)
    hist_real = _rx.rename(columns={'COLETOR': 'OI'}).groupby(['OI', 'EQUIPE', 'FUNCAO', 'MES'], as_index=False).FTE.sum()
    hist_real = hist_real[hist_real.FTE > 0.005]
_m = _cc.merge(_hv, on=['N', 'MES'], how='left')
_fora = [q.strip().upper() for q in str(P.get('PESSOAS_FORA_HISTOGRAMA', '') or '').split(';') if q.strip() and q.strip().lower() != 'nan']
_m = _m[~_m.N.str.upper().isin(_fora)]
_m['SITUACAO'] = np.where(_m.OI_HIST.isna(), 'Sem vaga no histograma', np.where(_m.OI_CC != _m.OI_HIST, 'Projeto do CC diferente da vaga', 'OK'))
_dv = _m[_m.SITUACAO != 'OK']
_hoje = _dv[_dv.MES == REF]
def _faixas(s):  # meses consecutivos viram faixa: 12/25 a 08/26, 10/26
    ms = sorted(set(s)); out = []; ini = ant = ms[0]
    for m in ms[1:] + [None]:
        if m is not None and (m.year * 12 + m.month) == (ant.year * 12 + ant.month) + 1:
            ant = m; continue
        out.append(f"{ini:%m/%y}" if ini == ant else f"{ini:%m/%y} a {ant:%m/%y}")
        if m is not None: ini = ant = m
    return ', '.join(out)
_meses = _dv[_dv.N.isin(_hoje.N)].groupby('N').MES.apply(_faixas)
diverg = _hoje.assign(MESES=_hoje.N.map(_meses)).sort_values(['SITUACAO', 'OI_CC', 'PESSOA'])[['PESSOA', 'OI_CC', 'OI_HIST', 'VAGA', 'SITUACAO', 'CUSTO', 'MESES']]
if len(diverg):
    avisos.append(f"{len(diverg)} pessoas com custo em {REF:%m/%Y} num projeto diferente do histograma (ou sem vaga). Ver a tabela abaixo.")

# ---------------- 6b. RATEIO 1053E: PREVISTO x REALIZADO ----------------
import glob
HIST = os.path.join(OUTDIR, 'HISTORICO'); os.makedirs(HIST, exist_ok=True)
# (a) ND real de rateio que cada OI recebeu no mês
nd_real = real[(real.OI != OI_SH) & real.ORIGEM.str.contains('rateio', case=False)].groupby(['OI', 'MES'], as_index=False).VALOR.sum().rename(columns={'VALOR': 'ND_REAL'})
# (b) custo realizado do 1053E (pela natureza, sem as NDs de saída) distribuído pela chave HH previsto do histograma
c_sh = real[(real.OI == OI_SH) & (real.ORIGEM == 'Extrato')].groupby('MES').VALOR.sum().rename('C_SH')
ch_all = hh_prev[hh_prev.OI != OI_SH].copy(); ch_all['PCT'] = ch_all.HH / ch_all.groupby('MES').HH.transform('sum')
chave_hh = ch_all.merge(c_sh.reset_index(), on='MES')
chave_hh['CHAVE_HH'] = chave_hh.PCT * chave_hh.C_SH
chave_hh = chave_hh[chave_hh.MES <= REF][['OI', 'MES', 'CHAVE_HH']]
# (c) previsão gravada na rodada anterior ao mês (último REF < mês)
snap = rat_in.groupby(['OI', 'MES'], as_index=False).VALOR.sum().rename(columns={'VALOR': 'PREVISTO'})
snap.assign(REF_PREVISAO=REF).to_csv(os.path.join(HIST, f'RATEIO_PREVISTO_{REF:%Y%m}.csv'), index=False, sep=';', decimal=',')
prev = []
for fpath in glob.glob(os.path.join(HIST, 'RATEIO_PREVISTO_*.csv')):
    d = pd.read_csv(fpath, sep=';', decimal=','); d['MES'] = pd.to_datetime(d.MES); d['REF_PREVISAO'] = pd.to_datetime(d.REF_PREVISAO); prev.append(d)
prev = pd.concat(prev) if prev else pd.DataFrame(columns=['OI', 'MES', 'PREVISTO', 'REF_PREVISAO'])
prev = prev[(prev.REF_PREVISAO < prev.MES) & (prev.MES <= REF)].sort_values('REF_PREVISAO').groupby(['OI', 'MES'], as_index=False).last()
rcomp = nd_real.merge(chave_hh, on=['OI', 'MES'], how='outer').merge(prev[['OI', 'MES', 'PREVISTO', 'REF_PREVISAO']], on=['OI', 'MES'], how='outer')
rcomp = rcomp[rcomp.OI.isin(OIS)].sort_values(['OI', 'MES'])
rcomp['DIF_ND_x_CHAVE'] = rcomp.ND_REAL.fillna(0) - rcomp.CHAVE_HH.fillna(0)
rcomp['DIF_ND_x_PREVISTO'] = np.where(rcomp.PREVISTO.notna(), rcomp.ND_REAL.fillna(0) - rcomp.PREVISTO, np.nan)


# ---------------- 6c. RUBRICAS: PREVISTO x REALIZADO ----------------
# (a) snapshot da projeção completa desta rodada
pj_snap = fato[fato.TIPO == 'PROJ'].groupby(['OI', 'MES', 'WBS', 'RATEIO'], as_index=False).VALOR.sum()
pj_snap.assign(REF_PREVISAO=REF).to_csv(os.path.join(HIST, f'PROJECAO_{REF:%Y%m}.csv'), index=False, sep=';', decimal=',')
sn = []
for fpath in glob.glob(os.path.join(HIST, 'PROJECAO_*.csv')):
    d = pd.read_csv(fpath, sep=';', decimal=',', dtype={'WBS': str}); d['MES'] = pd.to_datetime(d.MES); d['REF_PREVISAO'] = pd.to_datetime(d.REF_PREVISAO); sn.append(d)
sn = pd.concat(sn) if sn else pd.DataFrame(columns=['OI', 'MES', 'WBS', 'RATEIO', 'VALOR', 'REF_PREVISAO'])
sn = sn[(sn.REF_PREVISAO < sn.MES) & (sn.MES <= REF)]
if len(sn):
    ult_ref = sn.groupby(['OI', 'MES']).REF_PREVISAO.transform('max'); sn = sn[sn.REF_PREVISAO == ult_ref]
sn['RATEIO'] = sn.RATEIO.astype(str).str.lower().isin(['true', '1'])
prev_r = sn.groupby(['OI', 'MES', 'WBS', 'RATEIO'], as_index=False).VALOR.sum().rename(columns={'VALOR': 'PREV_ANTERIOR'})
# (b) base histograma para os meses fechados (salários + encargos, só pessoal próprio)
fp = fte[fte.MES <= REF]
hb = [fp.groupby(['OI', 'MES', 'WBS'], as_index=False).SAL.sum().rename(columns={'SAL': 'PREV_HISTOGRAMA'})]
for col, reg in (('PCT_CLT', 'CLT'), ('PCT_ESTAG', 'ESTAG'), ('PCT_PJ', 'PJ')):
    bb = fp[fp.REGIME == reg].groupby(['OI', 'MES'], as_index=False).SAL.sum()
    for _, e in enc[enc[col] > 0].iterrows():
        hb.append(bb.assign(WBS=e.WBS, PREV_HISTOGRAMA=bb.SAL * e[col])[['OI', 'MES', 'WBS', 'PREV_HISTOGRAMA']])
hb = pd.concat(hb).groupby(['OI', 'MES', 'WBS'], as_index=False).PREV_HISTOGRAMA.sum().assign(RATEIO=False)
rr = fato[fato.TIPO == 'REAL'].groupby(['OI', 'MES', 'WBS', 'RATEIO'], as_index=False).VALOR.sum().rename(columns={'VALOR': 'REAL'})
rub = rr.merge(prev_r, on=['OI', 'MES', 'WBS', 'RATEIO'], how='outer').merge(hb, on=['OI', 'MES', 'WBS', 'RATEIO'], how='outer')
rub = rub[rub.MES <= REF]
for c_ in ('REAL', 'PREV_ANTERIOR', 'PREV_HISTOGRAMA'): rub[c_] = rub[c_].astype(float)

# ---------------- 6d. FAIXAS DOS CENÁRIOS ----------------
# Regra (aprovação Matheus 24/11): a mesma do ACP – % sobre o custo projetado e sobre a receita a faturar (aba CENARIOS da BASE,
# AACE RP 18R-97, definida pela diretoria). Não usa pior/melhor R$/HH (PLR e bônus distorcem).
# Quando a OI tiver >= 3 meses com previsão anterior gravada, cada grupo (pessoal / demais custos) passa a usar o erro real de
# previsão (realizado ÷ previsto − 1): pessimista = percentil 80 e otimista = percentil 20 dos erros mensais, limitados a ±50%.
# Meses marcados em PARAMETROS.MESES_NAO_RECORRENTES (ex.: pagamento de bônus/PLR) ficam fora dessa medição.
CAP = 0.5; MIN_ERR = 3
_nr = [pd.Timestamp(str(v).strip()[:7] + '-01') for v in str(P.get('MESES_NAO_RECORRENTES', '') or '').split(';') if str(v).strip()[:4].isdigit()]
_pp = float(cen.loc['Pessimista', 'PCT_CUSTO_A_INCORRER']); _po = float(cen.loc['Otimista', 'PCT_CUSTO_A_INCORRER'])
_pr = rub[rub.PREV_ANTERIOR.notna() & ~rub.RATEIO & ~rub.MES.isin(_nr)].copy()
_pr['G'] = np.where(_pr.WBS.astype(str).str.startswith('01.01'), 'PES', 'OUT')
FX = {}
for o in OIS:
    f = {}
    for g in ('PES', 'OUT'):
        e = _pr[(_pr.OI == o) & (_pr.G == g)].groupby('MES').agg(R=('REAL', 'sum'), P=('PREV_ANTERIOR', 'sum'))
        e = e[e.P.abs() > 1]; err = (e.R.fillna(0) / e.P - 1)
        if len(err) >= MIN_ERR:
            f[g + '_P'] = min(CAP, max(0.0, float(err.quantile(0.8)))); f[g + '_O'] = max(-CAP, min(0.0, float(err.quantile(0.2))))
            f[g + '_BASE'] = f'erro de previsão ({len(err)} meses)'
        else:
            f[g + '_P'] = _pp; f[g + '_O'] = _po; f[g + '_BASE'] = 'regra do ACP (AACE 18R-97)'
    FX[o] = f
faixas = pd.DataFrame([dict(OI=o, **v) for o, v in FX.items()])

# ---------------- 7. RESUMO POR OI + CENÁRIOS ----------------
AJ = {}
def resumo(oi_list, nome):
    f = fato[fato.OI.isin(oi_list)]; r = rec[rec.OI.isin(oi_list)]
    inc = f[f.TIPO == 'REAL'].VALOR.sum(); pj = f[f.TIPO == 'PROJ'].VALOR.sum()
    rr = r[r.STATUS == 'REAL'].VALOR.sum(); rp = r[r.STATUS == 'PROJ'].VALOR.sum()
    m = meta[meta.OI.isin(oi_list)].VALOR.sum()
    rec_tot = contr[contr.OI.isin(oi_list)].Receita.sum()  # = ACP 'Receita' (preço global)
    ppu_tot = PPU_TOT.reindex(oi_list).fillna(0).sum()
    pess_inc = f[(f.TIPO == 'REAL') & (f.GRUPO == 'PESSOAL')].VALOR.sum()
    ii = ind[ind.OI.isin(oi_list)]
    hr = ii[(ii.TIPO == 'REAL') & ii.MES.isin(ult)]; hp = ii[ii.TIPO == 'PROJ']
    rs_hh_real = hr.VALOR.sum() / hr.HH.sum() if hr.HH.sum() else np.nan
    rs_hh_proj = hp.VALOR.sum() / hp.HH.sum() if hp.HH.sum() else np.nan
    co = contr[contr.OI.isin(oi_list) & (contr.get('HH_ORCADO', pd.Series(0, index=contr.index)).fillna(0) > 0)]
    hho = co.HH_ORCADO.sum() if len(co) else 0; cpo = co.CUSTO_PESSOAL_ORCADO.sum() if len(co) else 0
    pess_proj = hp.VALOR.sum(); pess_proj_idx = hp.HH.sum() * rs_hh_real if rs_hh_real == rs_hh_real else pess_proj
    d = dict(OI=nome, RECEITA_CONTRATO=rec_tot, RECEITA_PPU=ppu_tot, CUSTO_META=m, RECEITA_REAL=rr, RECEITA_PROJ=rp,
             CUSTO_INCORRIDO=inc, CUSTO_PROJ=pj, HH_REAL=ii[ii.TIPO == 'REAL'].HH.sum(), HH_PROJ=hp.HH.sum(),
             RS_HH_REAL_ULT=rs_hh_real, RS_HH_PROJ=rs_hh_proj,
             HH_ORCADO=hho, CUSTO_PESSOAL_ORCADO=cpo, RS_HH_ORCADO=(cpo / hho if hho else np.nan),
             OIS_ORCADAS=','.join(co.OI),
             AJUSTE_INDICE_HH=(0 if nome == OI_SH else (sum(AJ.values()) if nome == 'CONSOLIDADO' else pess_proj_idx - pess_proj)))
    AJ[nome] = d['AJUSTE_INDICE_HH'] if nome not in ('CONSOLIDADO',) else 0
    d['RECEITA_EAC'] = rr + rp; d['CUSTO_EAC'] = inc + pj
    for c in cen.index:
        d[f'RECEITA_{c.upper()}'] = rr + rp * (1 + cen.loc[c, 'PCT_RECEITA_A_FATURAR'])
        k = 'P' if c == 'Pessimista' else 'O'; cc = inc
        for o in oi_list:
            fo = f[(f.OI == o) & (f.TIPO == 'PROJ')]; pp = fo[(fo.GRUPO == 'PESSOAL') & ~fo.RATEIO].VALOR.sum()
            cc += pp * (1 + FX[o][f'PES_{k}']) + (fo.VALOR.sum() - pp) * (1 + FX[o][f'OUT_{k}'])
        d[f'CUSTO_{c.upper()}'] = cc
    d['RECEITA_PROVAVEL'] = (d['RECEITA_PESSIMISTA'] + 4 * d['RECEITA_EAC'] + d['RECEITA_OTIMISTA']) / 6
    d['CUSTO_PROVAVEL'] = (d['CUSTO_PESSIMISTA'] + 4 * d['CUSTO_EAC'] + d['CUSTO_OTIMISTA']) / 6
    d['CUSTO_INDICE_HH'] = d['CUSTO_EAC'] + d['AJUSTE_INDICE_HH']
    # avanço físico
    a = av[av.OI.isin(oi_list) & av.PCT_REAL_ACUM.notna() & (av.MES <= REF)]
    if len(oi_list) == 1 and len(a):
        pct = float(a.sort_values('MES').PCT_REAL_ACUM.iloc[-1]); pct = pct / 100 if pct > 1.5 else pct
        d['AVANCO_REAL'] = pct; d['CUSTO_AVANCO'] = inc / pct if pct > 0 else np.nan
    else:
        d['AVANCO_REAL'] = np.nan; d['CUSTO_AVANCO'] = np.nan
    for s in ('EAC', 'PESSIMISTA', 'OTIMISTA', 'PROVAVEL'):
        rv = d[f'RECEITA_{s}']; cv = d[f'CUSTO_{s}']
        d[f'MARGEM_{s}'] = (rv - cv) / rv if rv else np.nan
    for s in ('INDICE_HH', 'AVANCO'):
        cv = d[f'CUSTO_{s}']; d[f'MARGEM_{s}'] = (d['RECEITA_EAC'] - cv) / d['RECEITA_EAC'] if d['RECEITA_EAC'] and cv == cv else np.nan
    rb = rec_tot + ppu_tot; d['MARGEM_META'] = (rb - m) / rb if rb and m else np.nan
    return d

res = pd.DataFrame([resumo([o], o) for o in OIS] + [resumo(OIS, 'CONSOLIDADO')])
# foto do mês (margem no término por cenário) para a evolução no Estudo de Cenários
_ev_cols = ['OI', 'MARGEM_EAC', 'MARGEM_PROVAVEL', 'MARGEM_PESSIMISTA', 'MARGEM_OTIMISTA', 'MARGEM_META']
res[_ev_cols].assign(REF=f'{REF:%Y-%m}').to_csv(os.path.join(HIST, f'CENARIOS_{REF:%Y%m}.csv'), index=False, sep=';', decimal=',')
evol = pd.concat([pd.read_csv(fp, sep=';', decimal=',') for fp in sorted(glob.glob(os.path.join(HIST, 'CENARIOS_*.csv')))], ignore_index=True)

# ---------------- 8. SAÍDAS ----------------
os.makedirs(OUTDIR, exist_ok=True)
stamp = dt.datetime.now().strftime('%Y%m%d_%H%M')
out_x = os.path.join(OUTDIR, f'RESULTADO_ENGENHARIA_{REF:%Y%m}.xlsx')
avc = av.copy()
with pd.ExcelWriter(out_x, engine='openpyxl', datetime_format='mmm/yy') as xw:
    res.to_excel(xw, sheet_name='RESUMO', index=False)
    fato.to_excel(xw, sheet_name='FATO_CUSTO', index=False)
    rec.to_excel(xw, sheet_name='FATO_RECEITA', index=False)
    ind.to_excel(xw, sheet_name='FATO_HH', index=False)
    rcomp.to_excel(xw, sheet_name='RATEIO_PREV_X_REAL', index=False)
    rub.to_excel(xw, sheet_name='RUBRICA_PREV_X_REAL', index=False)
    if len(comp_rec): comp_rec.to_excel(xw, sheet_name='RECEITA_PR_X_PLANEJ', index=False)
    fte.drop(columns=['DIAS_UTEIS']).to_excel(xw, sheet_name='FTE_HISTOGRAMA', index=False)
    meta.to_excel(xw, sheet_name='META', index=False)
    est.to_excel(xw, sheet_name='ESTRUTURA', index=False)
    avc.to_excel(xw, sheet_name='AVANCO_FISICO', index=False)
    if len(rec_ev): rec_ev.to_excel(xw, sheet_name='RECEITA_EVENTUAL', index=False)
    diverg.to_excel(xw, sheet_name='PESSOAS_CC_X_HISTOGRAMA', index=False)
    faixas.to_excel(xw, sheet_name='FAIXAS_CENARIOS', index=False)
    if len(ti_idx): ti_idx.to_excel(xw, sheet_name='TI_PROJECAO', index=False)
    for _k, _v in P.items():
        if str(_k).startswith('NOTA_FECHAMENTO') and str(_v).strip() and str(_v).lower() != 'nan': avisos.insert(0, 'Nota do fechamento: ' + str(_v))
    pd.DataFrame({'AVISO': avisos or ['Sem avisos']}).to_excel(xw, sheet_name='AVISOS', index=False)

if 'CUSTO' not in rec_ev.columns: rec_ev['CUSTO'] = 0.0
rec_ev['CUSTO'] = rec_ev.CUSTO.fillna(0)
custo_ev = pd.concat([rec_ev[rec_ev.CUSTO > 0].assign(WBS='01.01.01.99', VALOR=rec_ev.CUSTO, ORIGEM='Custo dos serviços eventuais (HH x R$/HH da meta)'),
                      rec_ev.assign(WBS='01.04.01.01', VALOR=rec_ev.VALOR * P['PCT_OVERHEAD'], ORIGEM='% Overhead x receita eventual'),
                      rec_ev.assign(WBS='01.04.01.02', VALOR=rec_ev.VALOR * P['PCT_CONTINGENCIA'], ORIGEM='% Contingência x receita eventual')])
custo_ev = custo_ev.assign(TIPO='PROJ', RATEIO=False)[['OI', 'MES', 'WBS', 'TIPO', 'ORIGEM', 'RATEIO', 'VALOR']]
def j(df):
    d = df.copy()
    for c in d.columns:
        if pd.api.types.is_datetime64_any_dtype(d[c]): d[c] = d[c].dt.strftime('%Y-%m')
    return json.loads(d.replace({np.nan: None}).to_json(orient='records'))
# ---------------- Tela Projeções do site: histograma por vaga + configuração inicial (só admin) ----------------
_mm = [f'{m:%Y-%m}' for m in _ms]
_eqv = {}
for _, r in hd.iterrows(): _eqv.setdefault(r[0], str(r[3]).strip().upper())
_hvd = {}
for r in fte.itertuples():
    _hvd.setdefault((r.VAGA, r.OI, r.SIGLA, r.REGIME, str(r.WBS)), {})[f'{r.MES:%Y-%m}'] = round(float(r.FTE), 4)
hv = [dict(V=k[0], O=k[1], S=k[2], G=k[3], W=k[4], E=_eqv.get(k[0], ''), F=v) for k, v in _hvd.items()]
grade = []
for i_ in range(len(_g)):
    _row = _g.iloc[i_].values
    if _row.sum() > 0: grade.append(dict(V=_g.index[i_], O=_goi.iloc[i_], F=[round(float(q), 4) for q in _row]))
def _num(v):
    try:
        v = float(v); return None if np.isnan(v) else v
    except (TypeError, ValueError): return None
_premissa = lambda k, v, g, d, uso='calc', un='': dict(k=k, v=v, g=g, d=d, uso=uso, un=un)
_cen = cen.reset_index()
cfg0 = dict(
    versao=1, origem=f'Inicial do motor ({dt.datetime.now():%d/%m/%Y %H:%M}), copiado da BASE_ENGENHARIA / ACP 1047E',
    premissas=[
        _premissa('HORAS_DIA', 8.8, 'Jornada e HH', 'Horas por dia útil (44h ÷ 5 dias). HH normal do mês = dias úteis × este valor.', 'calc', 'h/dia'),
        _premissa('FATOR_ESTAG', _num(P.get('FATOR_ESTAG')) or 0.75, 'Jornada e HH', 'Jornada do estagiário ÷ jornada CLT (6,6h ÷ 8,8h). HH estagiário = HH normal × fator.', 'calc', 'fator'),
        _premissa('UF_OBRA', 'RJ', 'Jornada e HH', 'UF usada nos feriados estaduais do calendário.', 'calc', ''),
        _premissa('MUN_OBRA', 'Rio de Janeiro', 'Jornada e HH', 'Município usado nos feriados municipais do calendário.', 'calc', ''),
        _premissa('DESC_VT', _num(P.get('DESC_VT')) or 0.01, 'Benefícios', 'Parte do VT descontada do salário (CLT + estagiário). VT = pessoas × valor/dia × dias úteis − este % da folha.', 'calc', '%'),
        _premissa('FAIXA_VT_PADRAO', str(P.get('FAIXA_VT_PADRAO', 'VT-01')), 'Benefícios', 'Faixa de VT usada para todos os CLT + estagiários (como no ACP).', 'calc', ''),
        _premissa('PCT_OVERHEAD', float(P['PCT_OVERHEAD']), 'Indiretos', 'Overhead = % × receita do mês (01.04.01.01).', 'calc', '%'),
        _premissa('PCT_CONTINGENCIA', float(P['PCT_CONTINGENCIA']), 'Indiretos', 'Reserva de contingência = % × receita do mês (01.04.01.02).', 'calc', '%'),
        _premissa('PCT_ISS', 0.03, 'Impostos', 'ISS sobre a receita (BDI do ACP). Hoje NÃO entra na projeção (linha vazia no ACP). Marque "Projetar impostos" para usar.', 'calc', '%'),
        _premissa('PCT_PIS_COFINS', 0.0365, 'Impostos', 'PIS/COFINS sobre a receita (BDI do ACP, 3,65%). Hoje NÃO entra na projeção.', 'calc', '%'),
        _premissa('PROJETAR_IMPOSTOS', 'NAO', 'Impostos', 'SIM = projeta ISS (01.04.02.01) e PIS/COFINS como % da receita do mês. NAO = como o ACP hoje (zero).', 'calc', 'SIM/NAO'),
        _premissa('ADIC_NOTURNO', 0.2, 'Adicionais e hora extra', 'Adicional noturno sobre as horas noturnas (ACP). Ninguém tem horas noturnas no histograma hoje.', 'info', '%'),
        _premissa('ADIC_PERICUL', 0.3, 'Adicionais e hora extra', 'Periculosidade sobre o salário de quem tem direito (ACP). Ninguém marcado hoje.', 'info', '%'),
        _premissa('AD_HE060', 0.6, 'Adicionais e hora extra', 'Hora extra 60% (segunda a sábado).', 'info', '%'),
        _premissa('AD_HE100', 1.0, 'Adicionais e hora extra', 'Hora extra 100% (domingos e feriados).', 'info', '%'),
        _premissa('MARGEM_META', float(P['MARGEM_META']), 'Metas', 'Margem meta corporativa.', 'info', '%'),
        _premissa('PCT_HH_MOD', 0.075, 'Metas', 'Meta de custo de HH MOD como % da receita (ACP).', 'info', '%'),
        _premissa('IGPM_PROJ', 0.0334, 'Receita', 'IGP-M projetado ao ano para o reajuste da receita nos meses sem índice oficial. Usado pelo motor no próximo fechamento.', 'motor', '% a.a.'),
        _premissa('PRAZO_RECEB', 1, 'Fluxo de caixa', 'Meses entre a medição e o recebimento.', 'fc', 'meses'),
        _premissa('PRAZO_PESSOAL', 1, 'Fluxo de caixa', 'Meses entre a competência da folha/benefícios e o pagamento.', 'fc', 'meses'),
        _premissa('PRAZO_DESPESAS', 1, 'Fluxo de caixa', 'Meses entre a competência das despesas diretas e o pagamento.', 'fc', 'meses'),
        _premissa('PRAZO_SUBCONT', 1, 'Fluxo de caixa', 'Meses entre a medição do fornecedor e o pagamento.', 'fc', 'meses'),
        _premissa('PRAZO_IMPOSTOS', 1, 'Fluxo de caixa', 'Meses entre o faturamento e o recolhimento dos impostos.', 'fc', 'meses'),
    ] + [_premissa('CEN_' + str(r.CENARIO).upper()[:4] + '_CUSTO', float(r.PCT_CUSTO_A_INCORRER), 'Cenários', f'Cenário {r.CENARIO}: % sobre o custo projetado.', 'motor', '%') for r in _cen.itertuples()]
      + [_premissa('CEN_' + str(r.CENARIO).upper()[:4] + '_RECEITA', float(r.PCT_RECEITA_A_FATURAR), 'Cenários', f'Cenário {r.CENARIO}: % sobre a receita a faturar.', 'motor', '%') for r in _cen.itertuples()],
    feriados=[dict(n=a, t=b, d=c, m=e, p=f, ab=g, uf=h, mun=i) for a, b, c, e, f, g, h, i in [
        ('Confraternização Universal', 'Fixo', 1, 1, None, 'Nacional', None, None), ('Tiradentes', 'Fixo', 21, 4, None, 'Nacional', None, None),
        ('Dia do Trabalho', 'Fixo', 1, 5, None, 'Nacional', None, None), ('Independência do Brasil', 'Fixo', 7, 9, None, 'Nacional', None, None),
        ('Nossa Senhora Aparecida', 'Fixo', 12, 10, None, 'Nacional', None, None), ('Finados', 'Fixo', 2, 11, None, 'Nacional', None, None),
        ('Proclamação da República', 'Fixo', 15, 11, None, 'Nacional', None, None), ('Dia da Consciência Negra', 'Fixo', 20, 11, None, 'Nacional', None, None),
        ('Natal', 'Fixo', 25, 12, None, 'Nacional', None, None), ('Sexta-feira Santa', 'Móvel', None, None, -2, 'Nacional', None, None),
        ('Carnaval (terça)', 'Móvel', None, None, -47, 'Estadual', 'RJ', None), ('Dia de São Jorge', 'Fixo', 23, 4, None, 'Estadual', 'RJ', None),
        ('Dia de São Sebastião', 'Fixo', 20, 1, None, 'Municipal', 'RJ', 'Rio de Janeiro'), ('Corpus Christi', 'Móvel', None, None, 60, 'Municipal', 'RJ', 'Rio de Janeiro')]],
    cal_ajuste={},
    reajustes=[dict(tipo='SALARIOS', desc=f'CCT – data-base mai/{a}', data=f'20{a}-05', prev=0.05, ofic=None) for a in (27, 28, 29)]
             + [dict(tipo='BENEFICIOS', desc=f'CCT – data-base mai/{a}', data=f'20{a}-05', prev=0.05, ofic=None) for a in (27, 28, 29)],
    funcoes=[dict(S=r.SIGLA, D=r.DESCRICAO, G=r.REGIME, SAL=_num(r.SALARIO) or 0) for r in func.itertuples() if str(r.SIGLA) != 'A DEFINIR'],
    encargos=[dict(W=r.WBS, D=r.DESCRICAO, CLT=_num(r.PCT_CLT) or 0, ESTAG=_num(r.PCT_ESTAG) or 0, PJ=_num(r.PCT_PJ) or 0) for r in enc.itertuples()],
    beneficios=[dict(C=str(r.CODIGO).strip(), D=r.DESCRICAO, V=_num(r.VALOR), U=r.UNIDADE, MP=int(r.MES_PAGTO or 0)) for r in _bx.itertuples() if r.TIPO == 'BENEFICIO'],
    planos=[dict(C=str(r.CODIGO).strip(), D=r.DESCRICAO, V=_num(r.VALOR) or 0) for r in _bx.itertuples() if r.TIPO == 'PLANO_SAUDE'],
    faixas_vt=[dict(C=str(r.CODIGO).strip(), D=r.DESCRICAO, V=_num(r.VALOR) or 0) for r in _bx.itertuples() if r.TIPO == 'FAIXA_VT'],
    efetivo=[dict(V=r.VAGA, O=r.OI, T=None if pd.isna(r.TIPO_CONTRATACAO) else r.TIPO_CONTRATACAO, PS=None if pd.isna(r.PLANO_SAUDE) else r.PLANO_SAUDE,
                  AJ=_num(r.AJUDA_CUSTO), VE=_num(r.LOCACAO_VEICULO), VT=None if pd.isna(r.RECEBE_VT) else r.RECEBE_VT, FX=None if pd.isna(r.FAIXA_VT) else r.FAIXA_VT)
             for r in _ef.drop_duplicates('VAGA', keep='last').itertuples()],
    softwares=[dict(N=r.SOFTWARE, MOD=r.MODELO, PL=_num(r.PRECO_LISTA), MO=r.MOEDA, CB=_num(r.CAMBIO) or 1, V=_num(r.PRECO_MES_RS) or 0, OBS=None if pd.isna(r.OBS) else r.OBS)
               for r in pd.read_excel(x, 'TI_PRECOS').itertuples()],
    itens=[], rubricas={})
# Visão Alexsander (diretoria, 02/12/2026): base dos PJs no incorrido (p/ encargos de CLT) e créditos PIS/COFINS de PJ, por OI/mês,
# e a chave do incorrido do compartilhado (ND oficial do mês; sem ND, HH real do mês) para levar a parte do OI_SH às obras.
_ncc = ex['NOME CONTA CONTÁBIL'].astype(str).str.upper() if 'NOME CONTA CONTÁBIL' in ex else pd.Series('', index=ex.index)
# PJ = fornecedor 'PJ-xxx' (inclui as NFs de PJ lançadas na conta de salários em jan-mar/26)
_pjm = (ex.ND == '') & ex.WBS.astype(str).str.startswith('01.01.01') & ex.FORNECEDOR.astype(str).str.upper().str.startswith('PJ-')
_crm = (ex.ND == '') & (ex.WBS.astype(str) == '01.04.02.02') & ex.FORNECEDOR.astype(str).str.upper().str.startswith('PJ-')
alex_pj = ex[_pjm].groupby(['COLETOR', 'MES'], as_index=False).VALOR.sum().rename(columns={'COLETOR': 'OI'})
alex_cr = ex[_crm].groupby(['COLETOR', 'MES'], as_index=False).VALOR.sum().rename(columns={'COLETOR': 'OI'})
_kn = ex[(ex.COLETOR != OI_SH) & ex.ND.isin(nds_rateio)].groupby(['COLETOR', 'MES'], as_index=False).VALOR.sum().rename(columns={'COLETOR': 'OI'})
_kn = _kn[_kn.VALOR > 0].copy(); _kn['PCT'] = _kn.VALOR / _kn.groupby('MES').VALOR.transform('sum')
alex_pjp = pf[pf.REGIME == 'PJ'].groupby(['OI', 'MES'], as_index=False).SAL.sum().rename(columns={'SAL': 'VALOR'})
alex_enc = [dict(W=str(r.WBS), CLT=float(r.PCT_CLT or 0), PJ=float(r.PCT_PJ or 0)) for r in enc.itertuples() if pd.notna(r.WBS)]
_kh = hh_real[(hh_real.OI != OI_SH) & (hh_real.HH > 0)].copy(); _kh['PCT'] = _kh.HH / _kh.groupby('MES').HH.transform('sum')
alex_key = pd.concat([_kn[['OI', 'MES', 'PCT']], _kh[~_kh.MES.isin(set(_kn.MES))][['OI', 'MES', 'PCT']]], ignore_index=True)
# Histograma META (orçamento) para o comparativo Meta × Histograma × Incorrido, com o de-para de funções (abas opcionais da BASE)
hist_meta = pd.DataFrame(columns=['OI', 'EQUIPE', 'FUNCAO', 'MES', 'FTE']); func_cmp = {}
# Regra (Matheus 02/12): a meta é por disciplina x função. "Projetista" da disciplina Civil é projetista da equipe CIVIL;
# a meta de cada disciplina x família (Projetista, Engenheiro...) é distribuída entre as senioridades previstas no histograma
# daquela equipe/OI, na proporção das pessoas-mês do histograma. Sem ninguém da família no histograma: fica com o nome do de-para.
if 'HIST_META' in x.sheet_names and 'DE_PARA_FUNCAO' in x.sheet_names:
    _dp = pd.read_excel(x, 'DE_PARA_FUNCAO')
    _dp['ORIGEM'] = _dp.ORIGEM.astype(str).str.upper().str.strip()
    _fam_m, _nome_m, _fam_h, _disc = {}, {}, {}, {}
    for r in _dp.itertuples():
        f = str(r.FUNCAO).strip(); c = '' if pd.isna(r.FUNCAO_COMPARATIVO) else str(r.FUNCAO_COMPARATIVO).strip()
        fam = '' if 'FAMILIA' not in _dp or pd.isna(r.FAMILIA) else str(r.FAMILIA).strip()
        if r.ORIGEM == 'META': _fam_m[f] = fam or c; _nome_m[f] = c or f
        elif r.ORIGEM == 'HISTOGRAMA': _fam_h[f] = fam or c
        elif r.ORIGEM == 'DISCIPLINA': _disc[f] = [q.strip() for q in c.split(';') if q.strip()]
    _hm = pd.read_excel(x, 'HIST_META').dropna(subset=['OI', 'MES', 'FUNCAO_META'])
    _hm['MES'] = pd.to_datetime(_hm.MES.astype(str).str[:7] + '-01')
    _hm['FM'] = _hm.FUNCAO_META.astype(str).str.strip()
    _hm['FAM'] = _hm.FM.map(lambda f: _fam_m.get(f, f))
    _hm['EQS'] = _hm.DISCIPLINA_META.astype(str).str.strip().map(lambda d: tuple(_disc.get(d, [])))
    _w = hist_tela.copy(); _w['FAM'] = _w.FUNCAO.astype(str).str.strip().map(lambda f: _fam_h.get(f, f))
    _w = _w.groupby(['OI', 'EQUIPE', 'FAM', 'FUNCAO'], as_index=False).FTE.sum()
    _out = []
    for (o, eqs, fam, fm), g in _hm.groupby(['OI', 'EQS', 'FAM', 'FM']):
        ww = _w[(_w.OI == o) & _w.EQUIPE.isin(eqs) & (_w.FAM == fam)]
        if ww.FTE.sum() > 0:
            for q in ww.itertuples():
                _out.append(g.assign(EQUIPE=q.EQUIPE, FUNCAO=q.FUNCAO, FTE=g.PESSOAS * q.FTE / ww.FTE.sum()))
        else:
            _out.append(g.assign(EQUIPE=eqs[0] if eqs else 'SEM EQUIPE', FUNCAO=_nome_m.get(fm, fm), FTE=g.PESSOAS))
    if _out:
        hist_meta = pd.concat(_out).groupby(['OI', 'EQUIPE', 'FUNCAO', 'MES'], as_index=False).FTE.sum()
        hist_meta = hist_meta[hist_meta.FTE.abs() > 0.0005]
def _limpa(o):
    if isinstance(o, dict): return {k: _limpa(v) for k, v in o.items()}
    if isinstance(o, list): return [_limpa(v) for v in o]
    if isinstance(o, float) and (np.isnan(o) or np.isinf(o)): return None
    if isinstance(o, (np.integer,)): return int(o)
    if isinstance(o, (np.floating,)): return None if np.isnan(o) else float(o)
    return o
cfg0 = _limpa(cfg0); hv = _limpa(hv); grade = _limpa(grade)
data = dict(n_idx=NIDX, ref=f'{REF:%Y-%m}', gerado=dt.datetime.now().strftime('%d/%m/%Y %H:%M'), ois=OIS, oi_sh=OI_SH,
            contratos=j(contr), resumo=j(res),
            custo=j(fato.groupby(['OI', 'MES', 'WBS', 'TIPO', 'ORIGEM', 'RATEIO'], as_index=False).VALOR.sum()),
            receita=j(rec), hh=j(ind), meta=j(meta), estrutura=j(est), avanco=j(av[av.PCT_PREVISTO_ACUM.notna() | av.PCT_REAL_ACUM.notna()]),
            cenarios=j(cen.reset_index()), faixas=j(faixas), comp=j(comp), avisos=avisos, rateio=j(rcomp), rub=j(rub), hist=j(hist_tela), hist_real=j(hist_real), evol=json.loads(evol.replace({np.nan: None}).to_json(orient='records')),
            receita_ev=j(rec_ev.assign(STATUS='PROJ')), diverg=j(diverg), custo_ev=j(custo_ev),
            ev_on=str(P.get('INCLUIR_EVENTUAL', 'NAO')).upper() in ('SIM', 'S', 'YES'),
            hv=hv, grade=grade, hv_meses=_mm, cfg0=cfg0, nd_base=nd_base, lanc=lanc,
            alex=dict(pj=j(alex_pj), cred=j(alex_cr), key=j(alex_key), pj_proj=j(alex_pjp), enc=_limpa(alex_enc)),
            hist_meta=j(hist_meta), func_cmp=func_cmp)
tpl = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'painel_template.html'), encoding='utf-8').read()
out_h = os.path.join(OUTDIR, f'PAINEL_ENGENHARIA_{REF:%Y%m}.html')
open(out_h, 'w', encoding='utf-8').write(tpl.replace('/*__DATA__*/null', json.dumps(data, ensure_ascii=False)))
print('OK ->', out_x); print('OK ->', out_h)
for a in avisos[:15]: print('AVISO:', a)
