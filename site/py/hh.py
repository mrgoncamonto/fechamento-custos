import pandas as pd, numpy as np
CONTAS_HH = ('SERVIÇOS PRESTADOS POR TERCEIROS - PJ', 'SALÁRIOS E ORDENADOS')
def _t(v):
    s = '' if v is None or (isinstance(v, float) and np.isnan(v)) else str(v).strip()
    return s[:-2] if s.endswith('.0') else s
def hh_rateado(ex, pessoas, cal, congelado=None, ate=None):
    """Regra do ACP (aba 'HH pela FOPAG'): por pessoa x OI x mês, v = valor nas contas de salário/PJ;
    HH = min(v / valor mensal, 1) x HH do mês (estagiário: HH estag); cada lançamento recebe HH x valor / v."""
    ex = ex.copy()
    ex['XF'] = ex['FORNECEDOR'].map(_t); ex['XM'] = pd.to_datetime(ex['COMPETÊNCIA']).dt.to_period('M').dt.to_timestamp()
    ok = ex['NOME CONTA CONTÁBIL'].astype(str).str.strip().isin(CONTAS_HH)
    p = pessoas.copy(); p['MAT'] = p['MAT'].map(_t); p['NOME'] = p['NOME'].map(_t)
    def busca(f, nome, oi, col):
        for cond in ((p.MAT == f) & (p.OI == oi), p.MAT == f, (p.NOME == nome) & (p.OI == oi), p.NOME == nome):
            r = p[cond & (p[col].notna()) & (p[col].astype(str) != '')]
            if col == 'VALOR': r = r[pd.to_numeric(r[col], errors='coerce').fillna(0) > 0]
            if len(r): return r[col].iloc[-1]
        return None
    g = ex[ok].groupby(['XF', 'COLETOR', 'XM'], as_index=False).agg(v=('VALOR', 'sum'), nome=('NOME PESSOA', 'first'))
    c = cal.set_index(pd.to_datetime(cal.MES).dt.to_period('M').dt.to_timestamp())
    hs = []
    cache = {}
    for r in g.itertuples():
        k = (r.XF, r.COLETOR)
        if k not in cache:
            nm = _t(r.nome)
            reg = busca(r.XF, nm, r.COLETOR, 'REGIME') or ('PJ' if r.XF.startswith('PJ-') else 'CLT')
            cache[k] = (reg, busca(r.XF, nm, r.COLETOR, 'VALOR'))
        reg, val = cache[k]
        val = float(val) if val else 0
        hm = c.HH_ESTAG.get(r.XM, 0) if reg == 'ESTAG' else c.HH_NORMAL.get(r.XM, 0)
        hs.append(0 if (not val or not r.v) else min(r.v / val, 1) * hm)
    g['h'] = hs
    g['sem_valor'] = [cache[(f, o)][1] in (None, 0, '') for f, o in zip(g.XF, g.COLETOR)]
    if congelado is not None and len(congelado) and ate is not None:
        # meses já fechados: mantém a HH do último fechamento (pessoas que saíram não estão mais na tabela)
        k = congelado.set_index(['XF', 'COLETOR', 'XM']).h
        idx = list(zip(g.XF, g.COLETOR, g.XM))
        fz = [k.get(t) for t in idx]
        usa = [(m <= ate) and (z is not None) for m, z in zip(g.XM, fz)]
        g['h'] = [z if u else h for u, z, h in zip(usa, fz, g.h)]
        g['sem_valor'] = [sv and not u for sv, u in zip(g.sem_valor, usa)]
    hh_rateado.faltando = g[g.sem_valor & (g.v != 0)][['XF', 'nome', 'COLETOR', 'XM', 'v']].copy()
    ex = ex.merge(g[['XF', 'COLETOR', 'XM', 'v', 'h']], on=['XF', 'COLETOR', 'XM'], how='left')
    ex['HH RATEADO'] = np.where(ok.values & (ex.v.fillna(0) != 0), ex.h.fillna(0) * ex.VALOR / ex.v.replace(0, np.nan), 0)
    ex['HH RATEADO'] = ex['HH RATEADO'].fillna(0)
    return ex.drop(columns=['XF', 'XM', 'v', 'h'])
