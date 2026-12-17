# -*- coding: utf-8 -*-
"""Fechamento pelo site: arquivos brutos do TOTVS -> incorrido (conversor) -> HH (regra do ACP) -> motor.
Entradas em /in: razao/, fopag/, radar/ (opcional), regras/REGRAS_CONVERSOR.xlsx, base/BASE_ENGENHARIA.xlsx,
pessoas/PESSOAS.xlsx, fechado/ (extrato do último fechamento), historico/ (csv do motor). Saídas em /out."""
import os, sys, glob, shutil, runpy, json, warnings
import pandas as pd, numpy as np
warnings.filterwarnings('ignore')
import conversor_razao as cv, hh

RENOMEIA = {'DATA': 'DATA LANÇAMENTO', 'EMPRESA': 'COLIGADA', 'CNPJ': 'CNPJ COLIGADA'}

def _um(pasta, padrao='*.xls*'):
    a = sorted(glob.glob(os.path.join(pasta, padrao)))
    return a[-1] if a else None

def ler_pessoas(arq):
    p = pd.read_excel(arq, dtype=object)
    p.columns = [str(c).strip().upper() for c in p.columns]
    col = lambda *ks: next(c for c in p.columns if any(c.startswith(k) for k in ks))
    return pd.DataFrame(dict(MAT=p[col('MATR', 'CÓDIGO', 'CODIGO', 'CHAPA')], NOME=p[col('NOME')], OI=p[col('OI')],
                             REGIME=p[col('TIPO', 'REGIME')], VALOR=pd.to_numeric(p[col('SALÁRIO', 'SALARIO', 'VALOR')], errors='coerce')))

def run(ref, I='/in', O='/out', log=print):
    os.makedirs(O, exist_ok=True)
    base = _um(I + '/base'); regras = _um(I + '/regras'); pes = _um(I + '/pessoas'); fech = _um(I + '/fechado')
    razoes = sorted(glob.glob(I + '/razao/*.xls*')); radar = sorted(glob.glob(I + '/radar/*.xls*')) or None
    falta = [n for n, v in [('BASE_ENGENHARIA', base), ('REGRAS_CONVERSOR', regras), ('PESSOAS', pes), ('Razão contábil', razoes)] if not v]
    if falta: raise RuntimeError('Faltam arquivos: ' + ', '.join(falta))
    REF = pd.Timestamp(ref + '-01')
    # 1. conversor
    inc = cv.executar(razoes, regras, fopag_dir=I + '/fopag', radar=radar, saida_dir=O, log=log)
    ex = pd.read_excel(inc, 'EXTRATO_ACP', dtype={'WBS': str, 'FORNECEDOR': str, 'NF/DOC': str})
    pend = pd.read_excel(inc, 'PENDENCIAS')
    ex['XM'] = pd.to_datetime(ex['COMPETÊNCIA']).dt.to_period('M').dt.to_timestamp()
    ex = ex[ex.XM <= REF]
    # 2. último fechamento: meses que o Razão não cobre ficam como estavam; NDs internas vêm de lá
    ate = None; cong = None; nd = None; velho = None
    if fech:
        fx = pd.read_excel(fech, dtype={'WBS': str, 'FORNECEDOR': str, 'NF/DOC': str})
        fx['XM'] = pd.to_datetime(fx['COMPETÊNCIA']).dt.to_period('M').dt.to_timestamp()
        isnd = fx.FONTE.astype(str).str.upper().str.contains('ND INTERNA')
        nd = fx[isnd]; tv = fx[~isnd]
        if cv.ler_regras(regras).get('refazer_nd') and len(nd):
            # REGRAS > Parâmetros "Refazer ND interna do fechado" = SIM: NDs gerenciais do último fechamento não são
            # reaproveitadas; o motor refaz mês a mês o rateio do OI compartilhado pela HH real
            log(f"ND interna do fechado descartada (R$ {nd.VALOR.sum():,.2f}, {len(nd)} linhas): rateio refeito pela HH real")
            nd = nd.iloc[0:0]
        ate = tv.XM.max()
        tv = tv.assign(XF=tv.FORNECEDOR.map(hh._t))
        ok = tv['NOME CONTA CONTÁBIL'].astype(str).str.strip().isin(hh.CONTAS_HH)
        cong = tv[ok].groupby(['XF', 'COLETOR', 'XM'], as_index=False)['HH RATEADO'].sum().rename(columns={'HH RATEADO': 'h'})
        # um mês fechado só é refeito pelo Razão se o Razão já passou do dia de corte das NFs de PJ do mês seguinte
        corte = int(cv.ler_regras(regras).get('corte_pj') or 15)
        fimr = pd.to_datetime(ex['DATA']).max()
        inir = pd.to_datetime(ex['DATA']).min().to_period('M').to_timestamp()  # mês antes do início do Razão fica como estava
        cobre = {m for m in set(ex.XM) if m >= inir and (m > ate or fimr >= (m + pd.DateOffset(months=1)) + pd.Timedelta(days=corte - 1))}
        ex = ex[ex.XM.isin(cobre)]
        velho = tv[~tv.XM.isin(cobre)].drop(columns=['XF'])
        if len(velho): log(f"Meses fora do Razão mantidos do último fechamento: {', '.join(sorted({m.strftime('%m/%Y') for m in velho.XM}))}")
    # 3. HH (regra do ACP: valor ÷ valor mensal da pessoa x HH do mês, no máximo 1 pessoa-mês)
    cal = pd.read_excel(base, 'CALENDARIO')
    ex = hh.hh_rateado(ex.drop(columns=['XM']), ler_pessoas(pes), cal, congelado=cong, ate=ate)
    sem = hh.hh_rateado.faltando
    ex = ex.rename(columns=RENOMEIA)
    partes = [ex] + ([velho.drop(columns=['XM'])] if velho is not None and len(velho) else []) + ([nd.drop(columns=['XM'])] if nd is not None and len(nd) else [])
    ext = pd.concat(partes, ignore_index=True)
    ext['COMPETÊNCIA'] = pd.to_datetime(ext['COMPETÊNCIA'])
    arq_ext = os.path.join(O, f'EXTRATO_{REF:%Y%m}.xlsx')
    with pd.ExcelWriter(arq_ext, engine='openpyxl', datetime_format='dd/mm/yyyy') as xw:
        ext.to_excel(xw, sheet_name='Extrato de Custos', index=False)
        if len(sem): sem.rename(columns={'XF': 'CÓDIGO PJ/CHAPA', 'nome': 'NOME', 'XM': 'MÊS', 'v': 'VALOR LANÇADO'}).to_excel(xw, sheet_name='SEM VALOR MENSAL', index=False)
    log(f"Extrato montado: {len(ext):,} lançamentos, R$ {ext.VALOR.sum():,.2f}, HH {ext['HH RATEADO'].sum():,.1f}")
    # 4. motor
    os.makedirs(O + '/HISTORICO', exist_ok=True)
    for f in glob.glob(I + '/historico/*.csv'): shutil.copy(f, O + '/HISTORICO/')
    os.environ['MOTOR_REF'] = ref
    mot = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'motor.py')
    sys.argv = ['motor.py', base, arq_ext, O]
    runpy.run_path(mot, run_name='__main__')
    av = []
    if len(sem):
        av.append(f"HH: {sem.XF.nunique()} pessoas sem valor mensal na tabela de pessoas (R$ {sem.v.sum():,.2f} sem HH): " + ', '.join(sorted({f'{n} ({c})' for c, n in zip(sem.XF, sem.nome.fillna(''))}))[:600])
    if len(pend):
        av.append(f"Conversor: {len(pend)} lançamentos sem classificação (R$ {pend.Valor.sum():,.2f}) ficaram em PENDENTE. Ver aba PENDENCIAS do arquivo INCORRIDO.")
    return dict(incorrido=inc, extrato=arq_ext, avisos=av)
