# -*- coding: utf-8 -*-
"""
Conversor Razão Contábil (TOTVS RM) + Folha (FOPAG) -> Incorrido por WBS (ACP).

Entradas:
  1. Razão Contábil Analítico (.xlsx exportado do RM)          obrigatório
  2. REGRAS_CONVERSOR.xlsx (de-para editável)                   obrigatório
  3. Pasta com os Lotes Contábeis FOPAG (.xlsx)                 opcional (abre salário CLT por pessoa)

Saída: INCORRIDO_<data>.xlsx com RESUMO, BASE_INCORRIDO, MATRIZ_ACP, PENDENCIAS,
EXCLUIDOS e CONTROLE_FOPAG.

Radar (opcional): só as NFs de PJ que já têm partida no Radar e ainda não estão no Razão
(mês não fechado). A conciliação Razão x Radar (conciliar) está desativada.

Uso: duplo clique (abre janela) ou linha de comando:
  python conversor_razao.py --razao R.xlsx --regras REGRAS.xlsx [--fopag PASTA] [--radar A.xlsx ...] [--saida PASTA]
"""
import argparse
import datetime as dt
import glob
import os
import re
import sys
import warnings

import openpyxl
import pandas as pd

warnings.filterwarnings("ignore")
VERSAO = "1.4"
TOL = 0.05  # tolerância de centavos nas conferências


# ----------------------------------------------------------------------------- leitura
def _txt(v):
    return "" if v is None else str(v).strip()


def ler_regras(caminho):
    xl = pd.ExcelFile(caminho)

    def aba(nome):
        return pd.read_excel(xl, nome, dtype=str).fillna("")

    prj = aba("Projetos")
    prj = prj[prj.iloc[:, 4].str.upper().str.strip() != "NÃO"]
    cc_proj = dict(zip(prj.iloc[:, 2].str.strip(), prj.iloc[:, 0].str.strip()))
    proj_desc = dict(zip(prj.iloc[:, 0].str.strip(), prj.iloc[:, 1].str.strip()))
    # coluna opcional "Considerar a partir de (AAAA-MM)": lançamentos anteriores do CC ficam fora
    cc_inicio = {c.strip(): i.strip()[:7] for c, i in zip(prj.iloc[:, 2], prj.iloc[:, 5]) if i.strip()} if prj.shape[1] > 5 else {}

    contas = aba("Contas")
    conta_regra = {c.strip(): r.strip().upper() for c, r in zip(contas.iloc[:, 0], contas.iloc[:, 2]) if c.strip()}
    conta_acp = {c.strip(): w.strip() for c, w in zip(contas.iloc[:, 0], contas.iloc[:, 6]) if c.strip()} if contas.shape[1] > 6 else {}
    conta_nome = {c.strip(): n.strip() for c, n in zip(contas.iloc[:, 0], contas.iloc[:, 1])}
    acp_desc = {}
    if "WBS ACP" in xl.sheet_names:
        a = aba("WBS ACP")
        acp_desc = dict(zip(a.iloc[:, 0].str.strip(), a.iloc[:, 1].str.strip()))

    wbs = aba("WBS")
    wbs_desc = dict(zip(wbs.iloc[:, 0].str.strip(), wbs.iloc[:, 1].str.strip()))

    def pessoal(nome):
        df = aba(nome)
        return {(c.strip(), p.strip()): w.strip() for c, p, w in zip(df.iloc[:, 0], df.iloc[:, 2], df.iloc[:, 3]) if c.strip()}, \
               {c.strip(): n.strip() for c, n in zip(df.iloc[:, 0], df.iloc[:, 1])}

    clt, clt_nome = pessoal("Pessoal CLT")
    pj, pj_nome = pessoal("Pessoal PJ")

    exc = aba("Exceções por mês")
    excecoes = {(t.strip().upper(), c.strip(), p.strip(), m.strip()[:7]): w.strip()
                for t, c, p, m, w in zip(exc.iloc[:, 0], exc.iloc[:, 1], exc.iloc[:, 3], exc.iloc[:, 4], exc.iloc[:, 5]) if c.strip()}

    f = aba("Fornecedores")
    fornecedores = [(t.strip().upper(), c.strip(), w.strip()) for t, c, w in zip(f.iloc[:, 0], f.iloc[:, 1], f.iloc[:, 3]) if t.strip()]
    fornecedores.sort(key=lambda x: (-len(x[0]), x[1] == ""))  # mais específico primeiro

    exh = aba("Excluir por histórico")
    excluir_hist = [t.strip().upper() for t in exh.iloc[:, 0] if t.strip()]

    # aba opcional Parâmetros: NF de PJ lançada até o dia de corte = serviço do mês anterior (competência)
    corte_pj = 0
    refazer_nd = False
    if "Parâmetros" in xl.sheet_names:
        par = dict(zip(aba("Parâmetros").iloc[:, 0].str.strip().str.upper(), aba("Parâmetros").iloc[:, 1].str.strip()))
        corte_pj = int(float(par.get("DIA DE CORTE COMPETÊNCIA PJ", "0") or 0))
        refazer_nd = str(par.get("REFAZER ND INTERNA DO FECHADO", "")).upper().startswith("S")

    return dict(cc_proj=cc_proj, proj_desc=proj_desc, cc_inicio=cc_inicio, conta_regra=conta_regra, wbs_desc=wbs_desc,
                conta_acp=conta_acp, conta_nome=conta_nome, acp_desc=acp_desc,
                clt=clt, clt_nome=clt_nome, pj=pj, pj_nome=pj_nome, excecoes=excecoes,
                fornecedores=fornecedores, excluir_hist=excluir_hist, corte_pj=corte_pj, refazer_nd=refazer_nd)


def ler_razao(caminho, log):
    """Lê o Razão Analítico do RM (blocos 'Conta:' seguidos de lançamentos).
    Aceita também a planilha da Controladoria (aba 'Razão Contábil' com a coluna 'Nome da Origem' na frente)."""
    wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
    if "Razão Contábil" in wb.sheetnames:
        return _ler_razao_controladoria(wb["Razão Contábil"], log)
    ws = wb.active
    linhas, conta, nome = [], None, None
    empresa, cnpj = "", ""
    for r in ws.iter_rows(values_only=True):
        if not r:
            continue
        if not conta:  # cabeçalho: 1ª linha = empresa, CNPJ em linha própria
            if not empresa and _txt(r[0]):
                empresa = _txt(r[0])
            if not cnpj and re.fullmatch(r"\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}", _txt(r[0])):
                cnpj = _txt(r[0])
        if _txt(r[0]) == "Conta:":
            conta, nome = _txt(r[1]), _txt(r[3])
            continue
        if isinstance(r[0], (dt.datetime, dt.date)) and conta:
            deb = float(r[8] or 0)
            cred = float(r[9] or 0)
            linhas.append(dict(conta=conta, nome_conta=nome, data=pd.Timestamp(r[0]), partida=r[1],
                               historico=_txt(r[2]), doc=_txt(r[3]), cc=_txt(r[4]), cc_red=_txt(r[5]),
                               lote=_txt(r[7]), debito=deb, credito=abs(cred), valor=deb - abs(cred),
                               empresa=empresa, cnpj=cnpj))
    df = pd.DataFrame(linhas)
    if df.empty:
        raise ValueError("Não encontrei lançamentos no Razão. Confira se é o 'Razão Contábil Analítico' do RM.")
    log(f"Razão: {len(df):,} lançamentos de {df.data.min():%d/%m/%Y} a {df.data.max():%d/%m/%Y}")
    return df


def _ler_razao_controladoria(ws, log):
    """Mesmo Razão do RM colado numa tabela com 'Nome da Origem' na coluna A (colunas deslocadas 1 à direita);
    a linha da conta traz o código na coluna C e o nome na E."""
    linhas, conta, nome = [], None, None
    for r in ws.iter_rows(max_col=12, values_only=True):
        r = list(r) + [None] * 12
        c2 = _txt(r[2])
        if re.fullmatch(r"\d\.\d\.\d\.\d{2}\.\d{6}", c2):
            conta, nome = c2, _txt(r[4])
            continue
        if isinstance(r[1], (dt.datetime, dt.date)) and conta:
            deb = float(r[9] or 0)
            cred = float(r[10] or 0)
            linhas.append(dict(conta=conta, nome_conta=nome, data=pd.Timestamp(r[1]), partida=r[2],
                               historico=_txt(r[3]), doc=_txt(r[4]), cc=_txt(r[5]), cc_red=_txt(r[6]),
                               lote=_txt(r[8]), debito=deb, credito=abs(cred), valor=deb - abs(cred),
                               empresa="MONTO INDUSTRIAL LTDA", cnpj="29.626.366/0001-52"))
    df = pd.DataFrame(linhas)
    if df.empty:
        raise ValueError("Não encontrei lançamentos na aba 'Razão Contábil'.")
    log(f"Razão (planilha da Controladoria): {len(df):,} lançamentos de {df.data.min():%d/%m/%Y} a {df.data.max():%d/%m/%Y}")
    return df


def _mes_do_nome(arq):
    m = re.search(r"(\d{2})[-_.](\d{4})", os.path.basename(arq))
    return f"{m.group(2)}-{m.group(1)}" if m else None


def ler_fopag(pasta, ccs, meses, log):
    """Lê Lotes Contábeis FOPAG; devolve valores por chapa/conta/CC/mês (débito +, crédito -)."""
    arqs = [a for a in glob.glob(os.path.join(pasta, "*.xlsx")) if "LOTE" in os.path.basename(a).upper()]
    partes = []
    for a in sorted(arqs):
        mes = _mes_do_nome(a)
        if mes and mes not in meses:
            continue
        raw = pd.read_excel(a, header=None, dtype=object)
        hdr = next(i for i in range(min(30, len(raw))) if "CHAPA" in [_txt(x).upper() for x in raw.iloc[i]])
        df = raw.iloc[hdr + 1:].copy()
        df.columns = [_txt(x).upper() for x in raw.iloc[hdr]]
        df = df[df["CENTRO DE CUSTO"].astype(str).str.strip().isin(ccs)]
        if df.empty:
            continue
        df["VALOR"] = pd.to_numeric(df["VALOR"], errors="coerce").fillna(0)
        df["MES"] = pd.to_datetime(df["DATA"]).dt.strftime("%Y-%m")
        base = dict(chapa=df["CHAPA"].astype(str).str.replace(r"\.0$", "", regex=True), nome=df["NOME"],
                    cc=df["CENTRO DE CUSTO"].astype(str).str.strip(), mes=df["MES"], verba=df["COMPLEMENTO"])
        d = pd.DataFrame(dict(base, conta=df["CONTA DEBITO"].astype(str).str.strip(), valor=df["VALOR"]))
        c = pd.DataFrame(dict(base, conta=df["CONTA CREDITO"].astype(str).str.strip(), valor=-df["VALOR"]))
        partes += [d, c]
        log(f"FOPAG: {os.path.basename(a)} ({df['MES'].iloc[0]})")
    if not partes:
        return pd.DataFrame(columns=["chapa", "nome", "cc", "mes", "verba", "conta", "valor"])
    return pd.concat(partes, ignore_index=True)


def _ler_radar_tabela(a):
    """Export tabular do Radar (uma linha por lançamento; aba 'Lancamentos' com Partida, Débito, Crédito...)."""
    wb = openpyxl.load_workbook(a, read_only=True, data_only=True)
    ws = wb["Lancamentos"] if "Lancamentos" in wb.sheetnames else wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    cab = [_txt(c) for c in next(it, [])]
    if not {"Partida", "Débito", "Crédito", "Centro_Custo", "Conta"} <= set(cab):
        return None
    i = {c: n for n, c in enumerate(cab)}
    linhas = []
    for r in it:
        if r[i["Partida"]] is None:
            continue
        rub = _txt(r[i["Rubrica"]]) + " - " + _txt(r[i.get("Rubrica_Nome", i["Rubrica"])]) if "Rubrica" in i else ""
        d = r[i["Data"]] if "Data" in i else None
        deb, cred = float(r[i["Débito"]] or 0), float(r[i["Crédito"]] or 0)
        linhas.append(dict(rubrica_radar=rub, cc=_txt(r[i["Centro_Custo"]]).split(" - ")[0], conta=_txt(r[i["Conta"]]).split(" ")[0],
                           origem=_txt(r[i.get("Origem", 0)]), lancamento=r[i["Lançamento"]] if "Lançamento" in i else None,
                           partida=r[i["Partida"]], doc=_txt(r[i["Documento"]]) if "Documento" in i else "",
                           data=pd.Timestamp(d) if d else pd.NaT, valor_radar=deb - cred,
                           historico_radar=_txt(r[i["Histórico"]]) if "Histórico" in i else "", arquivo=os.path.basename(a)))
    return linhas


def ler_radar(arquivos, log):
    """Lê 'Detalhamento do Radar' (rubrica > empresa > CC > conta > lançamentos) ou o export tabular por CC."""
    linhas = []
    for a in arquivos:
        tab = _ler_radar_tabela(a)
        if tab is not None:
            linhas += tab
            continue
        ws = openpyxl.load_workbook(a, read_only=True, data_only=True).active
        rub = cc = conta = None
        for r in ws.iter_rows(values_only=True):
            r = list(r) + [None] * 14
            c0, c2, c3, c4 = _txt(r[0]), _txt(r[2]), _txt(r[3]), _txt(r[4])
            if re.match(r"^\d+(\.\d+)+ - ", c0):
                rub = c0
            elif re.match(r"^\d{2}\.\d{2}\.\d{2}\.\d{4} - ", c2):
                cc = c2.split(" - ")[0]
            elif re.match(r"^\d\.\d\.\d\.\d{2}\.\d{6}", c3):
                conta = c3.split(" ")[0]
            elif c4 and c4 != "Origem" and isinstance(r[5], (int, float)):
                deb, cred = float(r[9] or 0), float(r[10] or 0)
                linhas.append(dict(rubrica_radar=rub, cc=cc, conta=conta, origem=c4, lancamento=r[5], partida=r[6],
                                   doc=_txt(r[7]), data=pd.Timestamp(r[8]) if r[8] else pd.NaT,
                                   valor_radar=deb - cred, historico_radar=_txt(r[13]), arquivo=os.path.basename(a)))
    df = pd.DataFrame(linhas)
    if not df.empty:
        n0 = len(df)
        df = df.drop_duplicates(subset=["partida", "cc", "conta", "valor_radar"])  # mesmo export baixado 2x
        log(f"Radar: {len(df):,} lançamentos ({n0 - len(df)} duplicados ignorados) em {len(arquivos)} arquivo(s)")
    return df


# ----------------------------------------------------------------------------- regras
def _wbs_pessoa(R, tipo, codigo, projeto, mes):
    exc = R["excecoes"].get((tipo, codigo, projeto, mes))
    if exc:
        return exc, "Exceção por mês"
    tab = R["clt"] if tipo == "CLT" else R["pj"]
    w = tab.get((codigo, projeto))
    if w:
        return w, "Tabela " + tipo
    outros = [p for (c, p) in tab if c == codigo]
    return None, (f"{tipo} {codigo} sem linha no projeto {projeto}" +
                  (f" (existe em: {', '.join(outros)} - transferência?)" if outros else " (não cadastrado)"))


def processar(razao, R, fopag, log):
    ccs = set(R["cc_proj"])
    d = razao[razao.cc.isin(ccs)].copy()
    d["projeto"] = d.cc.map(R["cc_proj"])
    d["mes"] = d.data.dt.strftime("%Y-%m")
    hist_up = d.historico.str.upper()
    # competência PJ: NF (e PIS/COFINS) de PJ lançada até o dia de corte vai para o mês anterior
    if R.get("corte_pj"):
        nf_pj = hist_up.str.contains(r"\bNF\b.*\bPJ-\d+", na=False) & (d.data.dt.day <= R["corte_pj"])
        d.loc[nf_pj, "mes"] = (d.loc[nf_pj, "data"].dt.to_period("M") - 1).dt.strftime("%Y-%m")
        d["obs_comp"] = ""
        d.loc[nf_pj, "obs_comp"] = f"Competência PJ: lançada até dia {R['corte_pj']}, considerada no mês anterior"
        log(f"Competência PJ: {nf_pj.sum():,} lançamentos de NF de PJ até o dia {R['corte_pj']} movidos para o mês anterior")
    exc_hist = pd.Series(False, index=d.index)
    for t in R["excluir_hist"]:
        exc_hist |= hist_up.str.contains(re.escape(t), na=False)
    d["regra"] = d.conta.map(R["conta_regra"]).fillna("")

    antes = d.mes < d.cc.map(R.get("cc_inicio", {})).fillna("")
    fora = exc_hist | (d.regra == "EXCLUIR") | antes
    excl = d[fora].copy()
    excl["motivo"] = ["Antes do início do CC no projeto (aba Projetos)" if a else
                      ("Histórico em 'Excluir por histórico'" if e else "Conta = EXCLUIR")
                      for a, e in zip(antes[excl.index], exc_hist[excl.index])]
    d = d[~fora]

    base, pend = [], []

    def add(row, wbs, chave="", nome="", origem="", status="OK", obs="", valor=None):
        base.append(dict(Projeto=row.projeto, CC=row.cc, Competência=row.mes, WBS=wbs or "PENDENTE",
                         Conta=row.conta, NomeConta=row.nome_conta, Data=row.data, Partida=row.partida,
                         Documento=row.doc, Histórico=row.historico, Chave=chave, NomeChave=nome,
                         Valor=row.valor if valor is None else valor, Regra=origem,
                         Status="PENDENTE" if not wbs else status,
                         Observação="; ".join(x for x in (obs, getattr(row, "obs_extra", "")) if x),
                         Empresa=getattr(row, "empresa", ""), CNPJ=getattr(row, "cnpj", ""),
                         Fonte=getattr(row, "fonte", "") if isinstance(getattr(row, "fonte", ""), str) and getattr(row, "fonte", "") else "Razão"))

    controle = []
    # Conta de salário com lançamento que não veio da folha (NF de PJ ou de prestador lançada na conta errada):
    # trata linha a linha como PJ (se tiver PJ-###) ou FORNECEDOR, e sinaliza.
    fora_folha = (d.regra == "CLT") & ~d.doc.str.upper().str.startswith("LB")
    d = d.copy()
    d["obs_extra"] = d.get("obs_comp", "")
    d.loc[fora_folha, "obs_extra"] = (d.loc[fora_folha, "obs_extra"] + "; NF lançada em conta de salário (fora da folha)").str.strip("; ")
    d.loc[fora_folha, "regra"] = ["PJ" if re.search(r"PJ-\d+", h.upper()) else "FORNECEDOR" for h in d.loc[fora_folha, "historico"]]
    # CLT: Razão agregado por CC/mês/conta, aberto por pessoa via FOPAG
    clt = d[d.regra == "CLT"]
    for (cc, mes, conta), g in clt.groupby(["cc", "mes", "conta"]):
        tot = round(g.valor.sum(), 2)
        f = fopag[(fopag.cc == cc) & (fopag.mes == mes) & (fopag.conta == conta)] if len(fopag) else fopag
        fp = f.groupby(["chapa", "nome"], as_index=False).valor.sum() if len(f) else f
        totf = round(fp.valor.sum(), 2) if len(fp) else 0.0
        controle.append(dict(CC=cc, Projeto=R["cc_proj"][cc], Competência=mes, Conta=conta,
                             Razão=tot, FOPAG=totf, Diferença=round(tot - totf, 2),
                             Situação="OK" if abs(tot - totf) <= TOL else ("FOPAG do mês não informado" if not len(fp) else "DIFERENÇA")))
        r0 = g.iloc[0]
        partidas = ", ".join(str(p) for p in g.partida)
        if not len(fp):
            for _, row in g.iterrows():
                add(row, None, origem="CLT", obs="Sem Lote FOPAG deste mês para abrir por pessoa")
            pend.append(dict(Tipo="FOPAG ausente", Projeto=r0.projeto, Chave=f"{cc} {mes}", Nome="",
                             Conta=conta, Competência=mes, Valor=tot,
                             Ação="Coloque o Lote Contábil FOPAG deste mês na pasta FOPAG e rode de novo"))
            continue
        for _, p in fp.iterrows():
            if abs(p.valor) < 0.005:
                continue
            w, origem = _wbs_pessoa(R, "CLT", p.chapa, r0.projeto, mes)
            row = r0.copy()
            row["partida"], row["historico"] = partidas, f"FOPAG chapa {p.chapa} - {p.nome}"
            add(row, w, p.chapa, p.nome, origem if w else "CLT", obs="" if w else origem, valor=round(p.valor, 2))
            if not w:
                pend.append(dict(Tipo="CLT sem disciplina", Projeto=r0.projeto, Chave=p.chapa, Nome=p.nome,
                                 Conta=conta, Competência=mes, Valor=p.valor,
                                 Ação=f"Aba Pessoal CLT: {origem}"))
        if abs(tot - totf) > TOL:
            row = r0.copy()
            row["partida"], row["historico"] = partidas, "Diferença Razão x FOPAG"
            add(row, None, origem="CLT", obs="Diferença Razão x FOPAG", valor=round(tot - totf, 2))
            pend.append(dict(Tipo="Diferença Razão x FOPAG", Projeto=r0.projeto, Chave=f"{cc} {mes}", Nome="",
                             Conta=conta, Competência=mes, Valor=tot - totf,
                             Ação="Ver aba CONTROLE_FOPAG; conferir se o lote é o definitivo do mês"))

    # demais regras, linha a linha
    for _, row in d[d.regra != "CLT"].iterrows():
        rg = row.regra
        if rg == "PJ":
            m = re.search(r"PJ-\d+", row.historico.upper())
            # NF na conta de PJ sem código PJ-### (ex. empresa do prestador): vale a aba Fornecedores
            hit = None if m else next((x for x in R["fornecedores"] if x[2] and x[0] in row.historico.upper()
                                       and x[1] in ("", row.conta)), None)
            if hit:
                add(row, hit[2], hit[0], "", "Tabela Fornecedor")
                continue
            if not m:
                add(row, None, origem="PJ", obs="Histórico sem código PJ-###")
                pend.append(dict(Tipo="PJ sem código", Projeto=row.projeto, Chave=row.partida, Nome=row.historico,
                                 Conta=row.conta, Competência=row.mes, Valor=row.valor,
                                 Ação="Histórico sem PJ-###: conferir lançamento"))
                continue
            cod = m.group(0)
            w, origem = _wbs_pessoa(R, "PJ", cod, row.projeto, row.mes)
            nome = R["pj_nome"].get(cod, "")
            add(row, w, cod, nome, origem if w else "PJ", obs="" if w else origem)
            if not w:
                pend.append(dict(Tipo="PJ sem disciplina", Projeto=row.projeto, Chave=cod, Nome=nome,
                                 Conta=row.conta, Competência=row.mes, Valor=row.valor, Ação=f"Aba Pessoal PJ: {origem}"))
        elif rg == "FORNECEDOR":
            h = row.historico.upper()
            hit = next((x for x in R["fornecedores"] if x[0] in h and (x[1] in ("", row.conta))), None)
            if hit and hit[2]:
                add(row, hit[2], hit[0], "", "Tabela Fornecedor")
            else:
                add(row, None, hit[0] if hit else "", "", "FORNECEDOR",
                    obs="Fornecedor sem WBS" if hit else "Fornecedor não cadastrado")
                pend.append(dict(Tipo="Fornecedor sem WBS" if hit else "Fornecedor não cadastrado", Projeto=row.projeto,
                                 Chave=hit[0] if hit else "", Nome=row.historico, Conta=row.conta, Competência=row.mes,
                                 Valor=row.valor, Ação="Aba Fornecedores: preencher WBS" if hit else
                                 "Aba Fornecedores: adicionar o nome como aparece no histórico"))
        elif rg and rg in R["wbs_desc"]:
            add(row, rg, origem="Conta")
        else:
            add(row, None, origem="", obs="Conta sem regra" if not rg else f"WBS '{rg}' não existe na aba WBS")
            pend.append(dict(Tipo="Conta sem regra" if not rg else "WBS inválida", Projeto=row.projeto, Chave=row.conta,
                             Nome=row.nome_conta, Conta=row.conta, Competência=row.mes, Valor=row.valor,
                             Ação="Aba Contas: informar WBS ou REGRA"))

    base = pd.DataFrame(base)
    base["DescriçãoWBS"] = base.WBS.map(R["wbs_desc"]).fillna("")
    base["Grupo"] = base.WBS.str[:8].map(R["wbs_desc"]).fillna("")
    base["WBS_ACP"] = base.Conta.map(R["conta_acp"]).fillna("")
    pend = pd.DataFrame(pend, columns=["Tipo", "Projeto", "Chave", "Nome", "Conta", "Competência", "Valor", "Ação"])
    controle = pd.DataFrame(controle)

    # verificação de integridade: nada pode sumir
    tot_razao = round(razao[razao.cc.isin(ccs)].valor.sum(), 2)
    tot_saida = round(base.Valor.sum() + excl.valor.sum(), 2)
    if abs(tot_razao - tot_saida) > TOL:
        raise RuntimeError(f"Integridade: Razão {tot_razao:,.2f} <> saída {tot_saida:,.2f}")
    log(f"Integridade OK: entrada dos CCs (Razão + Radar) = incorrido + excluídos = {tot_razao:,.2f}")
    return base, excl, pend, controle, d


def conciliar(razao_cc, radar, R, razao_full=None):
    """Concilia por Partida, só no período coberto pelos dois arquivos."""
    rz = razao_cc.copy()
    hist = rz.historico.str.upper()
    for t in R["excluir_hist"]:
        rz = rz[~hist.loc[rz.index].str.contains(re.escape(t), na=False)]
    # contas EXCLUIR (receita, apropriação) não são incorrido: fora da conciliação
    rz = rz[rz.conta.map(R["conta_regra"]).fillna("") != "EXCLUIR"]
    rd = radar[radar.cc.isin(set(R["cc_proj"]))].copy()
    # contas patrimoniais (1.x bancos / 2.x) = fluxo de caixa do Radar, não é custo: fora da conciliação
    rd = rd[~rd.conta.fillna("").str.match(r"^[12]\.")]
    ini = max(rz.data.min(), rd.data.min())
    fim = min(rz.data.max(), rd.data.max())
    fora_rd = rd[(rd.data < ini) | (rd.data > fim)]
    rz = rz[(rz.data >= ini) & (rz.data <= fim)]
    rd = rd[(rd.data >= ini) & (rd.data <= fim)]
    a = rz.groupby(["partida", "cc", "conta"], as_index=False).agg(data=("data", "first"), historico=("historico", "first"), valor_razao=("valor", "sum"))
    b = rd.groupby(["partida", "cc", "conta"], as_index=False).agg(data_radar=("data", "first"), rubrica_radar=("rubrica_radar", "first"),
                                                                   historico_radar=("historico_radar", "first"), valor_radar=("valor_radar", "sum"))
    m = a.merge(b, on=["partida", "cc", "conta"], how="outer")
    m["valor_razao"] = m.valor_razao.fillna(0)
    m["valor_radar"] = m.valor_radar.fillna(0)
    m["diferença"] = (m.valor_razao - m.valor_radar).round(2)
    m["situação"] = "OK"
    m.loc[m.data_radar.isna(), "situação"] = "SÓ NO RAZÃO"
    m.loc[m.data.isna(), "situação"] = "SÓ NO RADAR"
    m.loc[m.data.notna() & m.data_radar.notna() & (m["diferença"].abs() > TOL), "situação"] = "VALOR DIFERENTE"
    # mesma partida+conta em outro CC: o Radar repete o lançamento em mais de um CC, ou trocou o CC
    chave = m.partida.astype(str) + "|" + m.conta.astype(str)
    ok_chaves = set(chave[m["situação"] == "OK"])
    rz_chaves = set(chave[m.data.notna()])
    so_rd = m["situação"] == "SÓ NO RADAR"
    m.loc[so_rd & chave.isin(ok_chaves), "situação"] = "RADAR REPETE EM OUTRO CC"
    m.loc[(m["situação"] == "SÓ NO RADAR") & chave.isin(rz_chaves), "situação"] = "CC DIFERENTE"
    m.loc[(m["situação"] == "SÓ NO RAZÃO") & chave.isin(set(chave[m["situação"] == "CC DIFERENTE"])), "situação"] = "CC DIFERENTE"
    # conta que não veio em nenhum arquivo do Radar: a rubrica não foi exportada (ex. receita, apropriação)
    # partida do Radar que no Razão está em CC fora da aba Projetos (o Radar agrupa outro CC no projeto)
    m["cc_no_razão"] = ""
    if razao_full is not None:
        idx = razao_full.assign(k=razao_full.partida.astype(str) + "|" + razao_full.conta.astype(str)).drop_duplicates("k").set_index("k").cc
        so = m["situação"] == "SÓ NO RADAR"
        achou = chave[so].map(idx)
        m.loc[achou.dropna().index, "cc_no_razão"] = achou.dropna()
        m.loc[achou.dropna().index, "situação"] = "NO RAZÃO EM OUTRO CC"
    contas_radar = set(rd.conta.dropna())
    m.loc[(m["situação"] == "SÓ NO RAZÃO") & ~m.conta.isin(contas_radar), "situação"] = "CONTA FORA DO EXPORT DO RADAR"
    m["projeto"] = m.cc.map(R["cc_proj"])
    m["competência"] = m.data.fillna(m.data_radar).dt.strftime("%Y-%m")
    periodo = (ini, fim) if pd.notna(ini) and ini <= fim else (None, None)
    return m, fora_rd, periodo


# ----------------------------------------------------------------------------- saída
COLS_ACP = ["FONTE", "COLETOR", "ANO", "COMPETÊNCIA", "DATA", "ORIGEM", "VALOR", "CC", "WBS", "NOME RÚBRICA", "EMPRESA", "CNPJ",
            "FORNECEDOR", "TIPO DOC", "NF/DOC", "NOME PESSOA", "DETALHE", "TOTAL NF", "CONTA CONTÁBIL",
            "NOME CONTA CONTÁBIL", "PARTIDA"]

# Histórico do Razão: "Valor Ref. NF 000000020 FORNECEDOR", "Valor PIS NF 000001871 - FORNECEDOR",
# "Valor Ref. NC FORNECEDOR - 000000008", "Valor Ref. Pagto Despesas NOME - 000000085801" etc.
_RX_DOC = re.compile(r"\b(?:ESTORNO\s+)?(NF|DOC|NC)\s+(\d[\d/]*)\s*-?\s*(.*)$", re.I)
_RX_DOC_FIM = re.compile(r"\b(NF|DOC|NC)\s+(.+?)\s+-\s+(\d[\d/]*)\s*$", re.I)
_RX_TITULO = re.compile(r"(?:Pgto Fornecedor|Pagto Despesas(?: Juros)?|Pgto Tributos|Descon)\s+(?:(\d[\d/]*)\s+-?\s*)?(.+?)(?:\s+-\s+(\d[\d/]*))?\s*$", re.I)


def _doc_fornecedor(hist, doc):
    """Separa tipo do documento, número e fornecedor do histórico do Razão."""
    h = _txt(hist)
    m = _RX_DOC_FIM.search(h)
    if m and not m.group(2)[0].isdigit():
        return m.group(1).upper(), m.group(3).lstrip("0") or "0", m.group(2).strip(" -")
    m = _RX_DOC.search(h)
    if m:
        return m.group(1).upper(), m.group(2).lstrip("0") or "0", m.group(3).strip(" -")
    m = _RX_TITULO.search(h)
    if m and not re.fullmatch(r"[\d/]+", m.group(2).strip()):
        num = m.group(1) or m.group(3) or doc
        return "", _txt(num).lstrip("0"), m.group(2).strip(" -")
    return ("LB" if _txt(doc).upper().startswith("LB") else ""), _txt(doc), ""


def extrato_acp(base, R):
    """Extrato do incorrido (projetos de engenharia), uma linha por lançamento, com a WBS nova."""
    b = base
    sep = [_doc_fornecedor(h, d) for h, d in zip(b.Histórico, b.Documento)]
    df = pd.DataFrame(index=b.index, columns=COLS_ACP)
    df["FONTE"], df["COLETOR"], df["DATA"], df["ORIGEM"] = "TOTVS", b.Projeto, pd.to_datetime(b.Data), b.get("Fonte", "Razão")
    df["COMPETÊNCIA"] = pd.to_datetime(b.Competência + "-01")
    df["ANO"] = df["COMPETÊNCIA"].dt.year
    df["VALOR"], df["TOTAL NF"], df["CC"], df["WBS"] = b.Valor, b.Valor, b.CC, b.WBS
    df["NOME RÚBRICA"] = b.WBS.map(R["wbs_desc"]).fillna("")
    df["EMPRESA"], df["CNPJ"] = b.get("Empresa", ""), b.get("CNPJ", "")
    df["TIPO DOC"] = [t for t, _, _ in sep]
    df["NF/DOC"] = [n for _, n, _ in sep]
    # fornecedor: chave cadastrada (PJ-###, chapa CLT, fornecedor das REGRAS); senão o nome lido do histórico
    df["FORNECEDOR"] = [c if _txt(c) else f for c, (_, _, f) in zip(b.Chave, sep)]
    # PIS/COFINS da NF de PJ não trazem o nome: completa pela tabela Pessoal PJ/CLT
    nomes = {**R["clt_nome"], **R["pj_nome"]}
    df["NOME PESSOA"] = [n if _txt(n) else nomes.get(_txt(f), "") for n, f in zip(b.NomeChave, df["FORNECEDOR"])]
    df["DETALHE"] = b.Histórico
    df["CONTA CONTÁBIL"], df["NOME CONTA CONTÁBIL"], df["PARTIDA"] = b.Conta, b.NomeConta, b.Partida
    return df.sort_values(["COLETOR", "DATA", "WBS"])


def escrever(saida, base, excl, pend, controle, R, arquivos, conc=None, log=print):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    meses = sorted(base.Competência.unique())
    # matriz WBS x mês por projeto + consolidado (todas as WBS folha, layout estável)
    folhas = [c for c in R["wbs_desc"] if c.count(".") == 3]
    linhas = folhas + (["PENDENTE"] if (base.WBS == "PENDENTE").any() else [])
    mats = []
    for proj, g in list(base.groupby("Projeto")) + [("CONSOLIDADO", base)]:
        pv = g.pivot_table(index="WBS", columns="Competência", values="Valor", aggfunc="sum").reindex(index=linhas, columns=meses).fillna(0)
        pv["Total"] = pv.sum(axis=1)
        pv.insert(0, "Descrição", [R["wbs_desc"].get(w, "Sem regra - ver PENDENCIAS") for w in pv.index])
        pv.insert(0, "Projeto", proj)
        mats.append(pv.reset_index())
    matriz = pd.concat(mats, ignore_index=True)

    res_proj = base.pivot_table(index="Projeto", columns="Status", values="Valor", aggfunc="sum").fillna(0)
    res_proj["Total incorrido"] = res_proj.sum(axis=1)
    res_proj = res_proj.reset_index()

    cols_base = ["Projeto", "CC", "Competência", "WBS", "DescriçãoWBS", "Grupo", "WBS_ACP", "Conta", "NomeConta", "Data", "Partida",
                 "Documento", "Histórico", "Chave", "NomeChave", "Valor", "Regra", "Status", "Observação", "Fonte"]
    with pd.ExcelWriter(saida, engine="openpyxl") as xw:
        pd.DataFrame().to_excel(xw, sheet_name="RESUMO", index=False)
        base[cols_base].sort_values(["Projeto", "Competência", "WBS"]).to_excel(xw, sheet_name="BASE_INCORRIDO", index=False)
        matriz.to_excel(xw, sheet_name="MATRIZ_WBS_NOVA", index=False)
        extrato_acp(base, R).to_excel(xw, sheet_name="EXTRATO_ACP", index=False)
        pend_g = pend.groupby(["Tipo", "Projeto", "Chave", "Nome", "Conta", "Ação"], as_index=False).agg(
            Competências=("Competência", lambda s: ", ".join(sorted(set(s)))), Lançamentos=("Valor", "size"), Valor=("Valor", "sum")
        ).sort_values("Valor", key=abs, ascending=False) if len(pend) else pend
        pend_g.to_excel(xw, sheet_name="PENDENCIAS", index=False)
        excl.rename(columns=str.capitalize)[["Projeto", "Cc", "Mes", "Conta", "Nome_conta", "Data", "Partida", "Historico", "Valor", "Motivo"]] \
            .to_excel(xw, sheet_name="EXCLUIDOS", index=False)
        (controle if len(controle) else pd.DataFrame(columns=["CC"])).to_excel(xw, sheet_name="CONTROLE_FOPAG", index=False)
        if conc is not None:
            m, fora, periodo = conc
            rs = m.groupby(["projeto", "competência", "situação"], as_index=False).agg(
                lançamentos=("partida", "size"), razão=("valor_razao", "sum"), radar=("valor_radar", "sum"), diferença=("diferença", "sum"))
            rs.to_excel(xw, sheet_name="CONCILIACAO_RADAR", index=False)
            m.sort_values(["situação", "projeto", "competência"]).to_excel(xw, sheet_name="CONCILIACAO_DETALHE", index=False)

        wb = xw.book
        hdr, wh = PatternFill("solid", fgColor="1F3864"), Font(bold=True, color="FFFFFF")
        moeda = '#,##0.00;[Red]-#,##0.00'
        for ws in wb.worksheets[1:]:
            ws.freeze_panes = "A2"
            if ws.max_row > 1:
                ws.auto_filter.ref = ws.dimensions
            for c in ws[1]:
                c.fill, c.font = hdr, wh
                c.alignment = Alignment(wrap_text=True, vertical="center")
            for j, c in enumerate(ws[1], 1):
                nome = _txt(c.value).lower()
                larg = 50 if nome in ("histórico", "historico", "ação", "historico_radar", "observação") else (36 if "nome" in nome or "descri" in nome else 14)
                ws.column_dimensions[get_column_letter(j)].width = larg
                monet = nome in ("valor", "total nf", "razão", "fopag", "diferença", "radar", "valor_razao", "valor_radar", "total") or re.match(r"\d{4}-\d{2}$", nome) \
                    or nome in ("ok", "pendente", "total incorrido")
                if monet or nome in ("data", "data_radar", "competência"):
                    for (cell,) in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                        cell.number_format = moeda if monet else ("mm/yyyy" if nome == "competência" else "dd/mm/yyyy")

        ws = wb["RESUMO"]
        ws.column_dimensions["A"].width = 42
        for col in "BCDEFG":
            ws.column_dimensions[col].width = 18
        tot_inc = base.Valor.sum()
        tot_pend = base.loc[base.Status == "PENDENTE", "Valor"].sum()
        L = [("CONVERSOR RAZÃO -> INCORRIDO POR WBS", None), (f"Versão {VERSAO} | gerado em {dt.datetime.now():%d/%m/%Y %H:%M}", None), ("", None),
             ("INCORRIDO TOTAL (sem excluídos)", tot_inc), ("  dos quais PENDENTE de classificação", tot_pend),
             ("  % classificado", (1 - tot_pend / tot_inc) if tot_inc else 1), ("Excluídos (receita, apropriação, zeramento)", excl.valor.sum()),
             ("Pendências (lançamentos)", len(pend)), ("Competências", f"{meses[0]} a {meses[-1]}" if meses else "-"), ("", None), ("ARQUIVOS", None)]
        L += [(f"  {k}", v) for k, v in arquivos.items()]
        if conc is not None:
            m, fora, periodo = conc
            L += [("", None), ("CONCILIAÇÃO COM RADAR", None)]
            if periodo[0] is None:
                L += [("  Sem período em comum entre Razão e Radar", "Exporte o Radar do mesmo período do Razão")]
            else:
                L += [("  Período comparado", f"{periodo[0]:%d/%m/%Y} a {periodo[1]:%d/%m/%Y}")]
                for s, g in m.groupby("situação"):
                    L += [(f"  {s}: {len(g)} lançamentos", g["diferença"].sum())]
            if len(fora):
                L += [("  Lançamentos do Radar fora do período do Razão (ignorados)", f"{len(fora)} | R$ {fora.valor_radar.sum():,.2f}")]
        for i, (a, b) in enumerate(L, 1):
            ws.cell(i, 1, a)
            if b is not None:
                c = ws.cell(i, 2, b)
                if isinstance(b, float):
                    c.number_format = "0.0%" if "%" in a else moeda
        ws["A1"].font = Font(bold=True, size=14)
        r0 = len(L) + 2
        ws.cell(r0, 1, "POR PROJETO").font = Font(bold=True)
        for j, h in enumerate(res_proj.columns, 1):
            ws.cell(r0 + 1, j, h).font = Font(bold=True)
        for i, row in enumerate(res_proj.itertuples(index=False), r0 + 2):
            for j, v in enumerate(row, 1):
                c = ws.cell(i, j, v)
                if j > 1:
                    c.number_format = moeda
    log(f"Arquivo gerado: {saida}")


# ----------------------------------------------------------------------------- execução
def radar_pj_mes(rd, rz, R, log):
    """NFs de PJ (e PIS/COFINS) que já têm partida no Radar mas ainda não estão no Razão (mês não fechado)."""
    vazio = rz.iloc[0:0]
    if rd.empty:
        return vazio
    fim = rz.data.max()
    # o export por CC do Radar escreve o fornecedor como "PJ000378"; o Razão usa "PJ-378"
    rd = rd.assign(historico_radar=rd.historico_radar.str.replace(r"\bPJ0*(\d{2,})\b", r"PJ-\1", regex=True))
    x = rd[(rd.data > fim) & rd.cc.isin(set(R["cc_proj"])) & rd.historico_radar.str.contains(r"\bNF\b.*\bPJ-\d+", case=False, na=False)]
    if R.get("corte_pj"):
        x = x[x.data.dt.day <= R["corte_pj"]]  # depois do corte é serviço do próprio mês, que ainda não fechou
    # o export do Radar repete lançamento em mais de um CC: mesma partida+conta conta uma vez (menor CC)
    n0 = len(x)
    x = x.sort_values("cc").drop_duplicates(subset=["partida", "conta", "valor_radar"], keep="first")
    out = pd.DataFrame(dict(conta=x.conta, nome_conta=x.conta.map(R["conta_nome"]).fillna(""), data=x.data, partida=x.partida,
                            historico="Valor Ref. " + x.historico_radar, doc=x.doc.astype(str), cc=x.cc, cc_red="", lote="",
                            debito=x.valor_radar.clip(lower=0), credito=(-x.valor_radar).clip(lower=0), valor=x.valor_radar,
                            empresa=rz.empresa.iloc[0] if "empresa" in rz else "", cnpj=rz.cnpj.iloc[0] if "cnpj" in rz else "",
                            fonte="Radar"))
    log(f"Radar: {len(out):,} lançamentos de NF de PJ após {fim:%d/%m/%Y} incluídos (R$ {out.valor.sum():,.2f}); "
        f"{n0 - len(out)} repetidos em outro CC ignorados")
    return out


def executar(razao, regras, fopag_dir=None, radar=None, saida_dir=None, log=print):
    R = ler_regras(regras)
    log(f"Regras: {len(R['cc_proj'])} centros de custo, {len(R['conta_regra'])} contas, "
        f"{len(R['clt'])} CLT, {len(R['pj'])} PJ, {len(R['fornecedores'])} fornecedores")
    razoes = razao if isinstance(razao, (list, tuple)) else [razao]
    rz = pd.concat([ler_razao(r, log) for r in razoes], ignore_index=True)
    if len(razoes) > 1:
        # vários Razões (ex. emissões em datas diferentes): mesma partida+conta+CC conta uma vez só
        n0 = len(rz)
        rz = rz.drop_duplicates(subset=["partida", "conta", "cc", "valor"], keep="last")
        log(f"Razões combinados: {n0 - len(rz):,} lançamentos repetidos entre arquivos ignorados; base com {len(rz):,}")
    rz_cc = rz[rz.cc.isin(set(R["cc_proj"]))]
    meses_clt = set(rz_cc[rz_cc.conta.map(R["conta_regra"]).eq("CLT")].data.dt.strftime("%Y-%m"))
    fp = ler_fopag(fopag_dir, set(R["cc_proj"]), meses_clt, log) if fopag_dir else pd.DataFrame(columns=["chapa", "nome", "cc", "mes", "verba", "conta", "valor"])
    conc = None  # conciliação Razão x Radar desativada (out/26); ver conciliar()
    if radar:
        rz = pd.concat([rz, radar_pj_mes(ler_radar(radar, log), rz, R, log)], ignore_index=True)
    base, excl, pend, controle, _ = processar(rz, R, fp, log)
    saida_dir = saida_dir or os.path.dirname(os.path.abspath(razoes[0]))
    saida = os.path.join(saida_dir, f"INCORRIDO_{dt.datetime.now():%Y%m%d_%H%M}.xlsx")
    arqs = {"Razão": ", ".join(os.path.basename(r) for r in razoes), "Regras": os.path.basename(regras),
            "FOPAG (pasta)": fopag_dir or "-", "Radar": ", ".join(os.path.basename(a) for a in radar) if radar else "-"}
    escrever(saida, base, excl, pend, controle, R, arqs, conc, log)
    log(f"Pendências: {len(pend)} lançamentos | R$ {pend.Valor.sum():,.2f}" if len(pend) else "Sem pendências.")
    return saida


def janela():
    import threading
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext

    root = tk.Tk()
    root.title(f"Conversor Razão -> ACP  v{VERSAO}")
    v = {k: tk.StringVar() for k in ("razao", "regras", "fopag", "radar", "saida")}
    aqui = os.path.dirname(os.path.abspath(sys.argv[0]))
    if os.path.exists(os.path.join(aqui, "REGRAS_CONVERSOR.xlsx")):
        v["regras"].set(os.path.join(aqui, "REGRAS_CONVERSOR.xlsx"))
    campos = [("Razão Contábil (1 ou mais .xlsx) *", "razao", "multi"), ("Regras (REGRAS_CONVERSOR.xlsx) *", "regras", "arq"),
              ("Pasta dos Lotes FOPAG", "fopag", "pasta"), ("Export do Radar (PJs do mês ainda fora do Razão)", "radar", "multi"),
              ("Pasta de saída (vazio = pasta do Razão)", "saida", "pasta")]
    for i, (rot, k, tipo) in enumerate(campos):
        tk.Label(root, text=rot, anchor="w").grid(row=i, column=0, sticky="w", padx=6, pady=3)
        tk.Entry(root, textvariable=v[k], width=70).grid(row=i, column=1, padx=4)

        def esc(k=k, tipo=tipo):
            if tipo == "arq":
                p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
            elif tipo == "multi":
                p = ";".join(filedialog.askopenfilenames(filetypes=[("Excel", "*.xlsx")]))
            else:
                p = filedialog.askdirectory()
            if p:
                v[k].set(p)
        tk.Button(root, text="...", command=esc).grid(row=i, column=2, padx=4)
    txt = scrolledtext.ScrolledText(root, width=110, height=18)
    txt.grid(row=len(campos) + 1, column=0, columnspan=3, padx=6, pady=6)

    def log(m):
        txt.insert("end", m + "\n")
        txt.see("end")
        root.update_idletasks()

    def rodar():
        if not v["razao"].get() or not v["regras"].get():
            messagebox.showwarning("Faltou arquivo", "Informe o Razão e o arquivo de Regras.")
            return

        def job():
            try:
                s = executar([x for x in v["razao"].get().split(";") if x], v["regras"].get(), v["fopag"].get() or None,
                             [x for x in v["radar"].get().split(";") if x] or None, v["saida"].get() or None, log)
                log("CONCLUÍDO.")
                if messagebox.askyesno("Pronto", f"Arquivo gerado:\n{s}\n\nAbrir agora?"):
                    os.startfile(s) if hasattr(os, "startfile") else None
            except Exception as e:
                log(f"ERRO: {e}")
                messagebox.showerror("Erro", str(e))
        threading.Thread(target=job, daemon=True).start()
    tk.Button(root, text="GERAR INCORRIDO", command=rodar, bg="#1F3864", fg="white", height=2) \
        .grid(row=len(campos), column=0, columnspan=3, sticky="we", padx=6, pady=6)
    root.mainloop()


if __name__ == "__main__":
    if len(sys.argv) == 1:
        janela()
    else:
        ap = argparse.ArgumentParser()
        ap.add_argument("--razao", required=True, nargs="+")
        ap.add_argument("--regras", required=True)
        ap.add_argument("--fopag")
        ap.add_argument("--radar", nargs="*")
        ap.add_argument("--saida")
        a = ap.parse_args()
        executar(a.razao, a.regras, a.fopag, a.radar, a.saida)
