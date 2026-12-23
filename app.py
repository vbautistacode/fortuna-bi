# app.py
from flask import Flask, render_template, request
import pandas as pd
import openpyxl
import io
import math
import datetime
import unicodedata

app = Flask(__name__)

MESES_MAP = {
    1: 'Jan', 2: 'Fev', 3: 'Mar', 4: 'Abr', 5: 'Mai', 6: 'Jun',
    7: 'Jul', 8: 'Ago', 9: 'Set', 10: 'Out', 11: 'Nov', 12: 'Dez'
}

FINANCIAL_ALIASES = {
    'despesas financeiras', 'financeiro', 'financial expenses',
    'juros', 'mdr', 'taxas financeiras'
}

COMERCIAL_DEFAULTS = {
    'churn_rate': 2.6,
    'ltv_medio': 1850.0,
    'inadimplencia': 1.8,
    'clientes_ativos': 950
}


def _safe_float(v, default=0.0):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return default
    if isinstance(v, (int, float)):
        if math.isnan(v) or math.isinf(v):
            return default
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace('R$', '').replace(' ', '')
        if not s:
            return default
        has_pct = '%' in s
        s = s.replace('%', '')
        if ',' in s and '.' in s:
            s = s.replace('.', '').replace(',', '.')
        elif ',' in s:
            s = s.replace(',', '.')
        try:
            f = float(s)
            if math.isnan(f) or math.isinf(f):
                return default
            return f / 100.0 if has_pct else f
        except ValueError:
            return default
    return default


def _parse_pct_metric(v):
    """Converte taxas percentuais (ex.: '2,6%', 0.026 ou 2.6) para pontos percentuais (2.6)."""
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return None
    if isinstance(v, str) and '%' in v:
        s = v.strip().replace('%', '').replace(' ', '')
        if ',' in s and '.' in s:
            s = s.replace('.', '').replace(',', '.')
        elif ',' in s:
            s = s.replace(',', '.')
        try:
            f = float(s)
            return None if (math.isnan(f) or math.isinf(f)) else round(f, 2)
        except ValueError:
            return None
    f = _safe_float(v, None)
    if f is None:
        return None
    if 0 < abs(f) < 1:
        return round(f * 100.0, 2)
    return round(f, 2)


def _normalizar_texto(s):
    txt = unicodedata.normalize('NFKD', str(s or '').strip().lower())
    return ''.join(ch for ch in txt if not unicodedata.combining(ch))


def _normalizar_setor(val):
    """Padroniza o nome de Setor / Unidade de Negócio entre M1 e Budget Planning."""
    s = ' '.join(str(val or '').strip().split())
    return s if s else 'Não Classificado'


def _normalizar_categoria_dre(series):
    cat_norm = series.fillna('').astype(str).str.strip()
    mask_fin = cat_norm.str.lower().isin(FINANCIAL_ALIASES)
    return cat_norm.where(~mask_fin, 'Financial')


def _parse_datas(series):
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(series, errors='coerce')
    parsed = pd.to_datetime(series, errors='coerce')
    if parsed.isna().sum() > len(series) * 0.5:
        parsed_br = pd.to_datetime(series, dayfirst=True, errors='coerce')
        if parsed_br.notna().sum() > parsed.notna().sum():
            return parsed_br
    return parsed


def _formatar_mes_ano(dt_series, meses_map=MESES_MAP):
    mes_abrev = dt_series.dt.month.map(meses_map)
    ano_2d = dt_series.dt.year.astype('Int64').astype(str).str[-2:]
    return mes_abrev + '/' + ano_2d


def _extrair_metricas_comerciais(df_comercial):
    """Lê a aba Comercial_SaaS em formato tabular/mensal ou chave-valor, com fallback seguro."""
    metrics = dict(COMERCIAL_DEFAULTS)
    if df_comercial is None or df_comercial.empty:
        return metrics

    cols_norm = {c: _normalizar_texto(c) for c in df_comercial.columns}

    def _match_campo(texto_norm):
        if 'churn' in texto_norm:
            return 'churn_rate'
        if 'ltv' in texto_norm:
            return 'ltv_medio'
        if 'inadimp' in texto_norm or 'default' in texto_norm:
            return 'inadimplencia'
        if (
            ('cliente' in texto_norm and 'ativo' in texto_norm)
            or 'base_cliente' in texto_norm
            or 'clientes ativos' in texto_norm
            or texto_norm in ('clientes', 'base')
        ):
            return 'clientes_ativos'
        return None

    def _aplicar_valor(campo, raw_val):
        if campo in ('churn_rate', 'inadimplencia'):
            return _parse_pct_metric(raw_val)
        f = _safe_float(raw_val, None)
        if f is None:
            return None
        if campo == 'clientes_ativos':
            return int(round(f))
        return round(f, 2)

    col_map = {}
    for orig_c, norm_c in cols_norm.items():
        campo = _match_campo(norm_c)
        if campo and campo not in col_map:
            col_map[campo] = orig_c

    if col_map:
        df_c = df_comercial.copy()
        col_tempo = next(
            (c for c in df_c.columns if cols_norm[c] in ('data', 'mes', 'periodo', 'competencia')),
            None
        )
        if col_tempo:
            df_c['_dt'] = _parse_datas(df_c[col_tempo])
            df_c = df_c.sort_values('_dt', na_position='first')

        for campo, orig_c in col_map.items():
            vals = [_aplicar_valor(campo, v) for v in df_c[orig_c].tolist()]
            vals = [v for v in vals if v is not None]
            if not vals:
                continue
            if campo == 'clientes_ativos':
                metrics[campo] = int(vals[-1])
            else:
                metrics[campo] = round(sum(vals) / len(vals), 2)
        return metrics

    col_chave = next(
        (c for c in df_comercial.columns if any(k in cols_norm[c] for k in ('indicador', 'metrica', 'kpi', 'parametro', 'descricao', 'nome'))),
        None
    )
    col_valor = next(
        (c for c in df_comercial.columns if any(k in cols_norm[c] for k in ('valor', 'value', 'resultado', 'atual'))),
        None
    )
    if col_chave is None and len(df_comercial.columns) >= 2:
        col_chave, col_valor = df_comercial.columns[0], df_comercial.columns[1]

    if col_chave is not None and col_valor is not None:
        for _, row in df_comercial.iterrows():
            campo = _match_campo(_normalizar_texto(row[col_chave]))
            if not campo:
                continue
            val = _aplicar_valor(campo, row[col_valor])
            if val is not None:
                metrics[campo] = val

    return metrics


def _encontrar_aba_budget(sheet_names):
    for sn in sheet_names:
        low = sn.lower()
        if 'budget' in low or 'orçam' in low or 'orcam' in low:
            return sn
    return None


def gerar_budget_automatico(df_dre, meses_presentes, meses_map=MESES_MAP):
    num_meses = len(meses_presentes) if meses_presentes else 1
    cat_config = [
        ('Income', 'Receitas', 'receita', 1.00),
        ('Tax', '1. TAXES', 'despesa', -0.08),
        ('COGS', '2. COGS', 'despesa', -0.37),
        ('SG&A', '3. SG&A', 'despesa', -0.40),
        ('Investments', '4. Investments', 'despesa', -0.02),
        ('Financial', '5. Despesas Financeiras', 'despesa', -0.03),
    ]

    df_b = df_dre.copy()
    if 'Serviço' not in df_b.columns:
        df_b['Serviço'] = df_b['Categoria']
    df_b['Serviço'] = df_b['Serviço'].fillna('Outros').astype(str).str.strip()
    df_b['Categoria_Norm'] = _normalizar_categoria_dre(df_b['Categoria'])
    if 'Setor' in df_b.columns:
        df_b['Setor'] = df_b['Setor'].apply(_normalizar_setor)
    else:
        df_b['Setor'] = 'Geral'

    grupos = []
    totais_mensais = {m: {'receita': 0.0, 'despesa': 0.0, 'lucro': 0.0} for m in meses_presentes}

    for cat_key, cat_label, tipo, ideal_pct in cat_config:
        df_cat = df_b[df_b['Categoria_Norm'] == cat_key]
        itens = []
        if not df_cat.empty:
            mapa_setor = (
                df_cat.groupby('Serviço')['Setor']
                .agg(lambda s: s.mode().iloc[0] if not s.mode().empty else 'Geral')
                .to_dict()
            )
            piv = pd.pivot_table(df_cat, values='Valor', index='Serviço', columns='Mes', aggfunc='sum', fill_value=0.0)
            piv = piv.reindex(columns=meses_presentes, fill_value=0.0)
            piv['_mag'] = piv.abs().sum(axis=1)
            piv = piv.sort_values('_mag', ascending=False).drop(columns=['_mag'])

            for servico, row in piv.iterrows():
                mensal = {m: round(float(row[m]), 2) for m in meses_presentes}
                acum = round(sum(mensal.values()), 2)
                media = round(acum / num_meses, 2)
                prev_base = round(media * 1.15, 2) if tipo == 'receita' else media
                itens.append({
                    'nome': servico,
                    'setor': mapa_setor.get(servico, 'Geral'),
                    'media_mensal': media,
                    'acumulado': acum,
                    'mensal': mensal,
                    'previsto_padrao': prev_base
                })
                for m in meses_presentes:
                    if tipo == 'receita':
                        totais_mensais[m]['receita'] += mensal[m]
                    else:
                        totais_mensais[m]['despesa'] += mensal[m]

        grupos.append({
            'key': cat_key,
            'label': cat_label,
            'tipo': tipo,
            'ideal_pct': ideal_pct,
            'tem_dados': len(itens) > 0,
            'itens': itens
        })

    for m in meses_presentes:
        totais_mensais[m]['receita'] = round(totais_mensais[m]['receita'], 2)
        totais_mensais[m]['despesa'] = round(totais_mensais[m]['despesa'], 2)
        totais_mensais[m]['lucro'] = round(totais_mensais[m]['receita'] + totais_mensais[m]['despesa'], 2)

    ultima_data = df_b['Data'].max()
    ult_ano = int(ultima_data.year) if pd.notna(ultima_data) else datetime.date.today().year
    ult_mes = int(ultima_data.month) if pd.notna(ultima_data) else 1
    meses_proj = []
    a, m_num = ult_ano, ult_mes
    for _ in range(6):
        m_num += 1
        if m_num > 12:
            m_num = 1
            a += 1
        meses_proj.append(f"{meses_map[m_num]}/{str(a)[-2:]}")

    return {
        'modo': 'automatico',
        'titulo': 'Planejamento Orçamentário & Simulador FP&A',
        'meses_disponiveis': list(meses_presentes),
        'ultimo_mes': meses_presentes[-1] if meses_presentes else '',
        'meses_projecao': meses_proj,
        'meta_crescimento_default': 15.0,
        'grupos': grupos,
        'totais_mensais': totais_mensais,
        'importado': None,
        'aviso_importacao': None
    }


def processar_budget_importado(file_bytes, preferred_sheet=None):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    sheet_name = preferred_sheet or _encontrar_aba_budget(wb.sheetnames) or wb.sheetnames[0]
    ws = wb[sheet_name]

    header_row = None
    for r in range(1, min(15, ws.max_row + 1)):
        b_val = str(ws.cell(r, 2).value or '').strip().lower()
        if 'dre' in b_val or 'receita' in b_val:
            header_row = r
            break
    if header_row is None:
        return None

    col_setor = None
    for c in range(1, ws.max_column + 1):
        txt = _normalizar_texto(ws.cell(header_row, c).value)
        if 'setor' in txt or 'unidade' in txt:
            col_setor = c
            break

    meses_cols = []
    for c in range(3, min(ws.max_column + 1, 30)):
        val = ws.cell(header_row, c).value
        if isinstance(val, (datetime.datetime, datetime.date)):
            label = f"{MESES_MAP.get(val.month, val.month)}/{str(val.year)[-2:]}"
            meses_cols.append({'label': label, 'col_p': c, 'col_r': c + 1})
    if not meses_cols:
        return None

    col_map = {'total_p': None, 'total_r': None, 'av': None, 'ideal': None, 'dif': None, 'ajust': None, 'delta': None}
    for r in range(1, min(25, ws.max_row + 1)):
        for c in range(1, ws.max_column + 1):
            txt = str(ws.cell(r, c).value or '').strip().lower()
            if txt == 'total p' and not col_map['total_p']:
                col_map['total_p'] = c
            elif txt == 'total r' and not col_map['total_r']:
                col_map['total_r'] = c
            elif txt == '%av' and not col_map['av']:
                col_map['av'] = c
            elif txt == 'ideal' and not col_map['ideal']:
                col_map['ideal'] = c
            elif txt in ('dif.', 'dif') and not col_map['dif']:
                col_map['dif'] = c
            elif 'ajustado' in txt and not col_map['ajust']:
                col_map['ajust'] = c
            elif txt in ('+ / -', '+/-') and not col_map['delta']:
                col_map['delta'] = c

    kpis_imp = []
    for r in range(header_row + 2, min(header_row + 15, ws.max_row + 1)):
        k_nome = ws.cell(r, 13).value
        if k_nome and str(k_nome).strip():
            raw_p = ws.cell(r, 16).value
            raw_v = ws.cell(r, 17).value
            p_val = _safe_float(raw_p, None) if raw_p is not None else None
            v_val = _safe_float(raw_v, None) if raw_v is not None else None
            kpis_imp.append({
                'label': str(k_nome).strip(),
                'pct': round(p_val * 100, 2) if p_val is not None else None,
                'valor': round(v_val, 2) if v_val is not None else None
            })

    despesas_row_start = None
    for r in range(header_row + 1, ws.max_row + 1):
        v = str(ws.cell(r, 2).value or '').strip().lower()
        if v == 'despesas':
            despesas_row_start = r
            break

    linhas = []
    for r in range(header_row + 1, ws.max_row + 1):
        nome = ws.cell(r, 2).value
        if nome is None or str(nome).strip() == '':
            continue
        nome_s = str(nome).strip()
        if nome_s.lower().startswith('comentários') or nome_s.lower().startswith('comentarios'):
            break

        is_pct_row = '%' in nome_s and 'atingido' in nome_s.lower()
        is_grupo = (
            nome_s.lower().startswith('receitas') or
            nome_s.lower() == 'despesas' or
            nome_s.lower() == 'lucro' or
            any(nome_s.startswith(p) for p in ('1. TAXES', '2. COGS', '3. SG&A', '4. Invest', '5. Despesas'))
        )
        em_bloco_despesas = (despesas_row_start is not None and r >= despesas_row_start)

        setor_val = ''
        if col_setor and not is_grupo and not is_pct_row:
            raw_setor = ws.cell(r, col_setor).value
            if raw_setor is not None and str(raw_setor).strip():
                setor_val = _normalizar_setor(raw_setor)

        valores_meses = []
        for mc in meses_cols:
            p = _safe_float(ws.cell(r, mc['col_p']).value, 0.0)
            rl = _safe_float(ws.cell(r, mc['col_r']).value, 0.0) if not is_pct_row else None
            var_pct = ((rl / p - 1) * 100) if (not is_pct_row and rl is not None and p != 0) else None
            valores_meses.append({
                'prev': round(p * 100, 1) if is_pct_row else round(p, 2),
                'real': round(rl, 2) if rl is not None else None,
                'var_pct': round(var_pct, 1) if var_pct is not None else None
            })

        tp = _safe_float(ws.cell(r, col_map['total_p']).value, 0.0) if col_map['total_p'] else 0.0
        tr = _safe_float(ws.cell(r, col_map['total_r']).value, 0.0) if (col_map['total_r'] and not is_pct_row) else None
        raw_av = ws.cell(r, col_map['av']).value if (col_map['av'] and not is_pct_row) else None
        raw_ideal = ws.cell(r, col_map['ideal']).value if (col_map['ideal'] and em_bloco_despesas) else None
        raw_dif = ws.cell(r, col_map['dif']).value if (col_map['dif'] and em_bloco_despesas) else None
        raw_ajust = ws.cell(r, col_map['ajust']).value if (col_map['ajust'] and em_bloco_despesas) else None
        raw_delta = ws.cell(r, col_map['delta']).value if (col_map['delta'] and em_bloco_despesas) else None

        linhas.append({
            'nome': nome_s,
            'setor': setor_val,
            'is_pct_row': is_pct_row,
            'is_grupo': is_grupo,
            'meses': valores_meses,
            'total_p': round(tp * 100, 1) if is_pct_row else round(tp, 2),
            'total_r': round(tr, 2) if tr is not None else None,
            'av_pct': round(_safe_float(raw_av, 0.0) * 100, 1) if raw_av is not None else None,
            'ideal_pct': round(_safe_float(raw_ideal, 0.0) * 100, 1) if raw_ideal is not None else None,
            'dif_pct': round(_safe_float(raw_dif, 0.0) * 100, 1) if raw_dif is not None else None,
            'gasto_ajust': round(_safe_float(raw_ajust, 0.0), 2) if raw_ajust is not None else None,
            'delta_val': round(_safe_float(raw_delta, 0.0), 2) if raw_delta is not None else None
        })

    return {
        'aba': sheet_name,
        'titulo': str(ws.cell(2, 2).value or sheet_name).strip(),
        'meses_headers': [mc['label'] for mc in meses_cols],
        'linhas': linhas,
        'kpis': kpis_imp
    }


def gerar_insights_cfo(kpis, dre_dict):
    insights = []
    runway = kpis['runway']
    if runway < 3:
        insights.append({
            'tipo': 'danger',
            'titulo': 'Alerta Crítico de Caixa (Runway Baixo)',
            'descricao': f'Sua autonomia de caixa atual é de apenas {runway:.1f} meses. O ideal para o setor veterinário é manter pelo menos 3 a 6 meses de faturamento guardados.'
        })
    else:
        insights.append({
            'tipo': 'success',
            'titulo': 'Autonomia de Caixa Saudável',
            'descricao': f'Sua autonomia de caixa está em {runway:.1f} meses, indicando boa resiliência financeira.'
        })

    margem = kpis['margem_ebitda']
    if margem < 15:
        insights.append({
            'tipo': 'warning',
            'titulo': 'Margem EBITDA Abaixo do Benchmark',
            'descricao': f'Sua margem média está em {margem:.1f}% (Benchmark ideal: acima de 15%). Revise precificação ou custos fixos.'
        })
    else:
        insights.append({
            'tipo': 'success',
            'titulo': 'Margem Operacional Robusta',
            'descricao': f'Sua margem EBITDA de {margem:.1f}% está dentro dos padrões de eficiência de mercado.'
        })

    cogs_ineficiencia = kpis['ineficiencia_cogs']
    if cogs_ineficiencia > 40:
        insights.append({
            'tipo': 'danger',
            'titulo': 'Custo de Insumos (COGS) Elevado',
            'descricao': f'Os custos variáveis estão consumindo {cogs_ineficiencia:.1f}% da receita (teto recomendado: 40%).'
        })
    else:
        insights.append({
            'tipo': 'success',
            'titulo': 'Eficiência nos Custos Variáveis',
            'descricao': f'O comprometimento com COGS está controlado em {cogs_ineficiencia:.1f}%.'
        })

    insights.append({
        'tipo': 'info',
        'titulo': 'Monitoramento de Custos Fixos (SG&A)',
        'descricao': f'Seu Burn Rate operacional está em R$ {kpis["burn_rate"]:,.2f}. Assegure cobertura pela receita recorrente.'
    })

    return insights


def processar_dados_transacionais(file, budget_file=None):
    file_bytes = file.read()
    xls = pd.ExcelFile(io.BytesIO(file_bytes))

    df_dre = pd.read_excel(io.BytesIO(file_bytes), sheet_name='DRE')
    df_fc = pd.read_excel(io.BytesIO(file_bytes), sheet_name='Fluxo_Caixa')

    try:
        df_setores = pd.read_excel(io.BytesIO(file_bytes), sheet_name='Setores_Servicos')
    except Exception:
        df_setores = None

    try:
        df_comercial = pd.read_excel(io.BytesIO(file_bytes), sheet_name='Comercial_SaaS')
    except Exception:
        df_comercial = None

    try:
        df_vets = pd.read_excel(io.BytesIO(file_bytes), sheet_name='Produtividade_Vets')
    except Exception:
        df_vets = None

    # --- M1: COMERCIAL SaaS ---
    comercial_metrics = _extrair_metricas_comerciais(df_comercial)

    # --- DRE ---
    df_dre = df_dre.copy()
    df_dre['Data'] = _parse_datas(df_dre['Data'])
    df_dre = df_dre.dropna(subset=['Data']).copy()
    df_dre['Valor'] = df_dre['Valor'].apply(_safe_float)
    df_dre['Categoria'] = _normalizar_categoria_dre(df_dre['Categoria'])
    df_dre['Periodo_Ordem'] = df_dre['Data'].dt.year * 100 + df_dre['Data'].dt.month
    df_dre['Mes'] = _formatar_mes_ano(df_dre['Data'], MESES_MAP)

    meses_presentes = (
        df_dre.sort_values('Periodo_Ordem')['Mes']
        .drop_duplicates()
        .tolist()
    )
    dre_pivot = pd.pivot_table(df_dre, values='Valor', index='Categoria', columns='Mes', aggfunc='sum', fill_value=0.0)
    dre_pivot = dre_pivot.reindex(columns=meses_presentes, fill_value=0.0)

    def get_linha(categoria):
        return dre_pivot.loc[categoria].tolist() if categoria in dre_pivot.index else [0.0] * len(meses_presentes)

    income = get_linha('Income')
    tax = get_linha('Tax')
    cogs = get_linha('COGS')
    sga = get_linha('SG&A')
    investments = get_linha('Investments')
    financial = get_linha('Financial')

    receita_liquida = [i + t for i, t in zip(income, tax)]
    lucro_bruto = [rl + c for rl, c in zip(receita_liquida, cogs)]
    ebitda = [lb + s + inv for lb, s, inv in zip(lucro_bruto, sga, investments)]
    lair = [e + f for e, f in zip(ebitda, financial)]

    imposto_lucro = [-(lr * 0.15) if lr > 0 else 0.0 for lr in lair]
    lucro_liquido = [lr + imp for lr, imp in zip(lair, imposto_lucro)]

    tax_pct = [(abs(t) / rl * 100) if rl > 0 else 0.0 for t, rl in zip(tax, receita_liquida)]
    cogs_pct = [(abs(c) / rl * 100) if rl > 0 else 0.0 for c, rl in zip(cogs, receita_liquida)]
    sga_pct = [(abs(s) / rl * 100) if rl > 0 else 0.0 for s, rl in zip(sga, receita_liquida)]
    financial_pct = [(abs(f) / rl * 100) if rl > 0 else 0.0 for f, rl in zip(financial, receita_liquida)]

    margem_bruta = [(lb / rl * 100) if rl > 0 else 0.0 for lb, rl in zip(lucro_bruto, receita_liquida)]
    margem_ebitda = [(e / rl * 100) if rl > 0 else 0.0 for e, rl in zip(ebitda, receita_liquida)]
    margem_liquida = [(ll / rl * 100) if rl > 0 else 0.0 for ll, rl in zip(lucro_liquido, receita_liquida)]

    total_receita_liq_acum = sum(receita_liquida)

    def acumular(lista):
        return lista + [sum(lista)]

    def acumular_pct(lista_pct, lista_absoluta_numerador):
        total_num = sum(lista_absoluta_numerador)
        acc_pct = (total_num / total_receita_liq_acum * 100) if total_receita_liq_acum != 0 else 0.0
        return lista_pct + [acc_pct]

    colunas_meses_com_acumulado = list(meses_presentes) + ['ACUMULADO']

    dre_dict = {
        'Receita Bruta (Income)': acumular(income),
        'Deduções e Impostos (Tax)': acumular(tax),
        'Tax (% da Receita)': acumular_pct(tax_pct, [abs(x) for x in tax]),
        'RECEITA LÍQUIDA': acumular(receita_liquida),
        'Custos Variáveis (COGS)': acumular(cogs),
        'COGS (% da Receita)': acumular_pct(cogs_pct, [abs(x) for x in cogs]),
        'LUCRO BRUTO': acumular(lucro_bruto),
        'Margem Bruta (%)': acumular_pct(margem_bruta, lucro_bruto),
        'Despesas Operacionais (SG&A)': acumular(sga),
        'SG&A (% da Receita)': acumular_pct(sga_pct, [abs(x) for x in sga]),
        'Investimentos (Investments)': acumular(investments),
        'EBITDA': acumular(ebitda),
        'Margem EBITDA (%)': acumular_pct(margem_ebitda, ebitda),
        'Despesas Financeiras (Financial)': acumular(financial),
        'Financial (% da Receita)': acumular_pct(financial_pct, [abs(x) for x in financial]),
        'RESULTADO ANTES DO IR (LAIR)': acumular(lair),
        'Imposto sobre o Lucro (IR/CSLL)': acumular(imposto_lucro),
        'LUCRO LÍQUIDO': acumular(lucro_liquido),
        'Margem Líquida (%)': acumular_pct(margem_liquida, lucro_liquido)
    }

    num_meses = len(meses_presentes) if meses_presentes else 1

    # --- FLUXO DE CAIXA ---
    df_fc = df_fc.copy()
    df_fc['Data'] = _parse_datas(df_fc['Data'])
    df_fc = df_fc.dropna(subset=['Data']).copy()
    df_fc['Entradas'] = df_fc['Entradas'].apply(_safe_float)
    df_fc['Saídas'] = df_fc['Saídas'].apply(_safe_float)
    df_fc['Mes'] = _formatar_mes_ano(df_fc['Data'], MESES_MAP)

    fc_pivot = pd.pivot_table(df_fc, values=['Entradas', 'Saídas'], index='Mes', aggfunc='sum', fill_value=0.0)
    fc_pivot = fc_pivot.reindex(meses_presentes).fillna(0.0)

    entradas = fc_pivot['Entradas'].tolist()
    saidas = fc_pivot['Saídas'].tolist()

    saldo_inicial = 0.0
    saldos_iniciais = []
    saldos_finais = []
    saldo_atual = saldo_inicial

    for e, s in zip(entradas, saidas):
        saldos_iniciais.append(saldo_atual)
        saldo_atual = saldo_atual + e + s
        saldos_finais.append(saldo_atual)

    fc_dict = {
        'Saldo Inicial': saldos_iniciais + [saldos_iniciais[0] if saldos_iniciais else 0.0],
        'Entradas': acumular(entradas),
        'Saídas': acumular(saidas),
        'SALDO FINAL': saldos_finais + [saldos_finais[-1] if saldos_finais else 0.0]
    }

    # --- BUDGET PLANNING ---
    budget_data = gerar_budget_automatico(df_dre, meses_presentes, MESES_MAP)
    budget_importado = None
    try:
        if budget_file is not None and getattr(budget_file, 'filename', ''):
            budget_bytes = budget_file.read()
            if budget_bytes:
                budget_importado = processar_budget_importado(budget_bytes)
                if not budget_importado:
                    budget_data['aviso_importacao'] = (
                        'A planilha de Budget opcional não está no formato matricial esperado '
                        '(coluna B com "DRE Projetado", meses Previsto/Realizado). Exibindo o simulador automático.'
                    )
        else:
            aba_budget = _encontrar_aba_budget(xls.sheet_names)
            if aba_budget:
                budget_importado = processar_budget_importado(file_bytes, preferred_sheet=aba_budget)
    except Exception as eb:
        budget_data['aviso_importacao'] = f'Não foi possível ler a planilha de Budget opcional ({eb}). Exibindo o simulador automático.'

    if budget_importado:
        budget_data['modo'] = 'importado'
        budget_data['importado'] = budget_importado

    # --- KPIs ---
    kpi_receita = sum(receita_liquida)
    kpi_ebitda = sum(ebitda)
    kpi_lucroliq = sum(lucro_liquido)
    kpi_lucro_bruto_total = sum(lucro_bruto)

    kpi_margem_ebitda = (kpi_ebitda / kpi_receita * 100) if kpi_receita > 0 else 0.0
    kpi_margem_liquida = (kpi_lucroliq / kpi_receita * 100) if kpi_receita > 0 else 0.0
    kpi_margem_bruta = (kpi_lucro_bruto_total / kpi_receita * 100) if kpi_receita > 0 else 0.0

    kpi_caixa = saldos_finais[-1] if saldos_finais else 0.0
    media_saidas_mensais = abs(sum(saidas) / num_meses) if num_meses > 0 else 0.0
    runway_meses = (kpi_caixa / media_saidas_mensais) if media_saidas_mensais > 0 else 0.0

    burn_rate_operacional = abs(sum(sga)) / num_meses
    media_cogs_pct = sum(cogs_pct) / num_meses if num_meses > 0 else 0.0

    receitas_mensais_validas = [r for r in receita_liquida if r > 0]
    if len(receitas_mensais_validas) >= 2 and receitas_mensais_validas[0] > 0:
        primeiro_valor = receitas_mensais_validas[0]
        ultimo_valor = receitas_mensais_validas[-1]
        anos_decorridos = num_meses / 12.0
        if anos_decorridos > 0:
            kpi_cagr = (((ultimo_valor / primeiro_valor) ** (1 / max(anos_decorridos, 0.25))) - 1) * 100
        else:
            kpi_cagr = 0.0
    else:
        kpi_cagr = 0.0

    total_investimentos = abs(sum(investments)) if sum(investments) != 0 else abs(sum(cogs)) * 0.1
    kpi_roi = (kpi_lucroliq / total_investimentos * 100) if total_investimentos > 0 else 0.0

    divida_proxy = abs(min(saldos_finais)) if any(s < 0 for s in saldos_finais) else (abs(sum(saidas)) * 0.2)
    kpi_divida_ebitda = (divida_proxy / abs(kpi_ebitda)) if kpi_ebitda != 0 else 0.0

    total_clientes_base = comercial_metrics['clientes_ativos']
    visitas_estimadas = total_clientes_base * num_meses
    kpi_receita_visita = (kpi_receita / visitas_estimadas) if visitas_estimadas > 0 else 0.0

    total_servicos_prestados = len(df_dre)
    kpi_margem_servico = (kpi_lucro_bruto_total / total_servicos_prestados) if total_servicos_prestados > 0 else 0.0

    kpis_dict = {
        'receita_total': kpi_receita,
        'ebitda_total': kpi_ebitda,
        'margem_ebitda': kpi_margem_ebitda,
        'lucro_liquido_total': kpi_lucroliq,
        'margem_liquida': kpi_margem_liquida,
        'margem_bruta': kpi_margem_bruta,
        'saldo_caixa': kpi_caixa,
        'runway': runway_meses,
        'burn_rate': burn_rate_operacional,
        'ineficiencia_cogs': media_cogs_pct,
        'cagr': kpi_cagr,
        'roi': kpi_roi,
        'divida_ebitda': kpi_divida_ebitda,
        'receita_visita': kpi_receita_visita,
        'margem_servico': kpi_margem_servico
    }

    insights_list = gerar_insights_cfo(kpis_dict, dre_dict)

    # --- M1: SETORES (Visão Matricial Mmm/AA + Média Mensal + Setor Normalizado) ---
    setores_resumo = []
    total_setores_receita = 0.0
    if df_setores is not None and not df_setores.empty:
        df_setores = df_setores.copy()
        df_setores['Setor'] = df_setores['Setor'].apply(_normalizar_setor)
        df_setores['Receita'] = df_setores['Receita'].apply(_safe_float)
        setores_group = df_setores.groupby('Setor')['Receita'].sum().reset_index()
        total_setores_receita = float(setores_group['Receita'].sum())

        setores_group['Media'] = setores_group['Receita'] / num_meses
        setores_group['Percentual'] = (setores_group['Receita'] / total_setores_receita * 100) if total_setores_receita > 0 else 0.0
        setores_group['Percentual_CSS'] = setores_group['Percentual'].apply(lambda x: f"{x:.1f}".replace(',', '.'))

        valores_mensais_lista = []
        col_tempo = next((c for c in ('Data', 'Mês', 'Mes') if c in df_setores.columns), None)

        if col_tempo:
            dt_set = _parse_datas(df_setores[col_tempo])
            df_setores = df_setores.assign(_dt=dt_set)
            valid_dt = df_setores['_dt'].notna()
            df_setores['Mes_Nome'] = None
            df_setores.loc[valid_dt, 'Mes_Nome'] = _formatar_mes_ano(df_setores.loc[valid_dt, '_dt'], MESES_MAP)

            for setor in setores_group['Setor']:
                df_filtrado = df_setores[df_setores['Setor'] == setor]
                valores_setor = []
                for m in colunas_meses_com_acumulado:
                    if m == 'ACUMULADO':
                        valores_setor.append(float(df_filtrado['Receita'].sum()))
                    else:
                        val = df_filtrado[df_filtrado['Mes_Nome'] == m]['Receita'].sum()
                        valores_setor.append(float(val))
                valores_mensais_lista.append(valores_setor)
        else:
            for _ in range(len(setores_group)):
                valores_mensais_lista.append([0.0] * len(colunas_meses_com_acumulado))

        setores_group['valores_mensais'] = valores_mensais_lista
        setores_resumo = setores_group.sort_values(by='Receita', ascending=False).to_dict(orient='records')

    # --- M4: PRODUTIVIDADE VETS ---
    vets_resumo = []
    vets_mensal = []
    if df_vets is not None and not df_vets.empty:
        df_vets = df_vets.copy()
        for col_num in ('Meta_Faturamento', 'Realizado', 'Comissao'):
            if col_num in df_vets.columns:
                df_vets[col_num] = df_vets[col_num].apply(_safe_float)

        vets_group = df_vets.groupby('Veterinario')[['Meta_Faturamento', 'Realizado', 'Comissao']].sum().reset_index()
        vets_group['Custo_Pct'] = (vets_group['Comissao'] / vets_group['Realizado'].replace(0, float('nan')) * 100).fillna(0.0)
        vets_resumo = vets_group.sort_values(by='Realizado', ascending=False).to_dict(orient='records')

        col_tempo_v = next((c for c in ('Mês', 'Mes', 'Data') if c in df_vets.columns), None)
        if col_tempo_v:
            dt_v = _parse_datas(df_vets[col_tempo_v])
            df_vets = df_vets.assign(_dt=dt_v)
            valid_v = df_vets['_dt'].notna()
            df_vets['Mes_Nome'] = None
            df_vets.loc[valid_v, 'Mes_Nome'] = _formatar_mes_ano(df_vets.loc[valid_v, '_dt'], MESES_MAP)

            for vet_nome, grupo_v in df_vets.groupby('Veterinario'):
                metas_m = []
                realizados_m = []
                for m in colunas_meses_com_acumulado:
                    if m == 'ACUMULADO':
                        metas_m.append(float(grupo_v['Meta_Faturamento'].sum()))
                        realizados_m.append(float(grupo_v['Realizado'].sum()))
                    else:
                        dados_mes = grupo_v[grupo_v['Mes_Nome'] == m]
                        metas_m.append(float(dados_mes['Meta_Faturamento'].sum()) if not dados_mes.empty else 0.0)
                        realizados_m.append(float(dados_mes['Realizado'].sum()) if not dados_mes.empty else 0.0)

                vets_mensal.append({
                    'Veterinario': vet_nome,
                    'Metas_Mes': metas_m,
                    'Realizados_Mes': realizados_m
                })
        else:
            for vet_nome, _ in df_vets.groupby('Veterinario'):
                vets_mensal.append({
                    'Veterinario': vet_nome,
                    'Metas_Mes': [0.0] * len(colunas_meses_com_acumulado),
                    'Realizados_Mes': [0.0] * len(colunas_meses_com_acumulado)
                })

    return {
        'meses': colunas_meses_com_acumulado,
        'meses_originais': list(meses_presentes),
        'dre': dre_dict,
        'fc': fc_dict,
        'budget': budget_data,
        'kpis': kpis_dict,
        'insights': insights_list,
        'setores': setores_resumo,
        'total_setores_receita': total_setores_receita,
        'comercial': comercial_metrics,
        'vets': vets_resumo,
        'vets_mensal': vets_mensal,
        'grafico_receita': income,
        'grafico_ebitda': ebitda
    }


@app.route('/', methods=['GET', 'POST'])
def home():
    resultados = None
    erro = None

    if request.method == 'POST':
        file = request.files.get('arquivo_dados')
        budget_file = request.files.get('arquivo_budget')
        if file and file.filename != '':
            try:
                resultados = processar_dados_transacionais(file, budget_file=budget_file)
            except Exception as e:
                erro = f"Erro ao processar arquivo: Verifique se as abas ('DRE', 'Fluxo_Caixa') estão corretas. Detalhe: {e}"
        else:
            erro = "Por favor, selecione um arquivo Excel (.xlsx) antes de processar."

    return render_template('index.html', resultados=resultados, erro=erro)


if __name__ == '__main__':
    app.run(debug=True, port=5000)