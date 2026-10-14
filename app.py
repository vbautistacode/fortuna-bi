from flask import Flask, render_template, request
import pandas as pd

app = Flask(__name__)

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

def processar_dados_transacionais(file):
    meses_map = {1: 'Jan', 2: 'Fev', 3: 'Mar', 4: 'Abr', 5: 'Mai', 6: 'Jun', 
                 7: 'Jul', 8: 'Ago', 9: 'Set', 10: 'Out', 11: 'Nov', 12: 'Dez'}
    
    df_dre = pd.read_excel(file, sheet_name='DRE')
    df_fc = pd.read_excel(file, sheet_name='Fluxo_Caixa')
    
    try:
        df_setores = pd.read_excel(file, sheet_name='Setores_Servicos')
    except:
        df_setores = None

    try:
        df_comercial = pd.read_excel(file, sheet_name='Comercial_SaaS')
    except:
        df_comercial = None

    try:
        df_vets = pd.read_excel(file, sheet_name='Produtividade_Vets')
    except:
        df_vets = None

    # --- DRE ---
    df_dre['Data'] = pd.to_datetime(df_dre['Data'])
    df_dre['Mes'] = df_dre['Data'].dt.month.map(meses_map)
    df_dre['Mes_Num'] = df_dre['Data'].dt.month
    
    dre_pivot = pd.pivot_table(df_dre, values='Valor', index='Categoria', columns='Mes', aggfunc='sum', fill_value=0)
    meses_presentes = df_dre.sort_values('Mes_Num')['Mes'].unique()
    dre_pivot = dre_pivot.reindex(columns=meses_presentes, fill_value=0)
    
    def get_linha(categoria):
        return dre_pivot.loc[categoria].tolist() if categoria in dre_pivot.index else [0] * len(meses_presentes)
    
    income = get_linha('Income')
    tax = get_linha('Tax')
    cogs = get_linha('COGS')
    sga = get_linha('SG&A')
    investments = get_linha('Investments')
    
    receita_liquida = [i + t for i, t in zip(income, tax)]
    lucro_bruto = [rl + c for rl, c in zip(receita_liquida, cogs)]
    ebitda = [lb + s + inv for lb, s, inv in zip(lucro_bruto, sga, investments)]
    
    imposto_lucro = [- (e * 0.15) if e > 0 else 0 for e in ebitda]
    lucro_liquido = [e + imp for e, imp in zip(ebitda, imposto_lucro)]
    
    tax_pct = [(abs(t) / rl * 100) if rl > 0 else 0 for t, rl in zip(tax, receita_liquida)]
    cogs_pct = [(abs(c) / rl * 100) if rl > 0 else 0 for c, rl in zip(cogs, receita_liquida)]
    sga_pct = [(abs(s) / rl * 100) if rl > 0 else 0 for s, rl in zip(sga, receita_liquida)]
    
    margem_bruta = [(lb / rl * 100) if rl > 0 else 0 for lb, rl in zip(lucro_bruto, receita_liquida)]
    margem_ebitda = [(e / rl * 100) if rl > 0 else 0 for e, rl in zip(ebitda, receita_liquida)]
    margem_liquida = [(ll / rl * 100) if rl > 0 else 0 for ll, rl in zip(lucro_liquido, receita_liquida)]
    
    total_receita_liq_acum = sum(receita_liquida)

    def acumular(lista):
        return lista + [sum(lista)]

    def acumular_pct(lista_pct, lista_absoluta_numerador):
        total_num = sum(lista_absoluta_numerador)
        acc_pct = (total_num / total_receita_liq_acum * 100) if total_receita_liq_acum != 0 else 0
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
        'Imposto sobre o Lucro (IR/CSLL)': acumular(imposto_lucro),
        'LUCRO LÍQUIDO': acumular(lucro_liquido),
        'Margem Líquida (%)': acumular_pct(margem_liquida, lucro_liquido)
    }

    num_meses = len(meses_presentes) if len(meses_presentes) > 0 else 1

    # --- FLUXO DE CAIXA ---
    df_fc['Data'] = pd.to_datetime(df_fc['Data'])
    df_fc['Mes'] = df_fc['Data'].dt.month.map(meses_map)
    fc_pivot = pd.pivot_table(df_fc, values=['Entradas', 'Saídas'], index='Mes', aggfunc='sum', fill_value=0)
    fc_pivot = fc_pivot.reindex(meses_presentes).fillna(0)
    
    entradas = fc_pivot['Entradas'].tolist()
    saidas = fc_pivot['Saídas'].tolist()
    
    saldo_inicial = 0
    saldos_iniciais = []
    saldos_finais = []
    saldo_atual = saldo_inicial
    
    for e, s in zip(entradas, saidas):
        saldos_iniciais.append(saldo_atual)
        saldo_atual = saldo_atual + e + s
        saldos_finais.append(saldo_atual)

    fc_dict = {
        'Saldo Inicial': saldos_iniciais + [saldos_iniciais[0] if saldos_iniciais else 0],
        'Entradas': acumular(entradas),
        'Saídas': acumular(saidas),
        'SALDO FINAL': saldos_finais + [saldos_finais[-1] if saldos_finais else 0]
    }

    # --- KPIs ---
    kpi_receita = sum(receita_liquida)
    kpi_ebitda = sum(ebitda)
    kpi_lucroliq = sum(lucro_liquido)
    kpi_lucro_bruto_total = sum(lucro_bruto)
    
    kpi_margem_ebitda = (kpi_ebitda / kpi_receita * 100) if kpi_receita > 0 else 0
    kpi_margem_liquida = (kpi_lucroliq / kpi_receita * 100) if kpi_receita > 0 else 0
    kpi_margem_bruta = (kpi_lucro_bruto_total / kpi_receita * 100) if kpi_receita > 0 else 0
    
    kpi_caixa = saldos_finais[-1] if saldos_finais else 0
    media_saidas_mensais = abs(sum(saidas) / num_meses) if num_meses > 0 else 0
    runway_meses = (kpi_caixa / media_saidas_mensais) if media_saidas_mensais > 0 else 0
    
    burn_rate_operacional = abs(sum(sga)) / num_meses
    media_cogs_pct = sum(cogs_pct) / num_meses if num_meses > 0 else 0

    receitas_mensais_validas = [r for r in receita_liquida if r > 0]
    if len(receitas_mensais_validas) >= 2 and receitas_mensais_validas[0] > 0:
        primeiro_valor = receitas_mensais_validas[0]
        ultimo_valor = receitas_mensais_validas[-1]
        anos_decorridos = num_meses / 12 if num_meses >= 12 else (num_meses / 12)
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

    total_clientes_base = comercial_metrics['clientes_ativos'] if 'comercial_metrics' in locals() else 950
    visitas_estimadas = total_clientes_base * num_meses
    kpi_receita_visita = (kpi_receita / visitas_estimadas) if visitas_estimadas > 0 else 0.0

    total_servicos_prestados = len(df_dre) if 'df_dre' in locals() else 100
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

    # --- M1: SETORES (Visão Matricial Refatorada) ---
    setores_resumo = []
    total_setores_receita = 0
    if df_setores is not None and not df_setores.empty:
        setores_group = df_setores.groupby('Setor')['Receita'].sum().reset_index()
        total_setores_receita = setores_group['Receita'].sum()
        
        setores_group['Percentual'] = (setores_group['Receita'] / total_setores_receita * 100) if total_setores_receita > 0 else 0
        setores_group['Percentual_CSS'] = setores_group['Percentual'].apply(lambda x: f"{x:.1f}".replace(',', '.'))
        
        valores_mensais_lista = []
        
        # Identifica dinamicamente se a coluna de tempo se chama 'Data', 'Mês' ou 'Mes'
        col_tempo = 'Data' if 'Data' in df_setores.columns else ('Mês' if 'Mês' in df_setores.columns else 'Mes' if 'Mes' in df_setores.columns else None)
        
        if col_tempo:
            # Converte a coluna para datetime e extrai 'Jan', 'Fev', etc. perfeitamente alinhado com a DRE
            df_setores[col_tempo] = pd.to_datetime(df_setores[col_tempo])
            df_setores['Mes_Nome'] = df_setores[col_tempo].dt.month.map(meses_map)
            
            for setor in setores_group['Setor']:
                df_filtrado = df_setores[df_setores['Setor'] == setor]
                valores_setor = []
                for m in colunas_meses_com_acumulado:
                    if m == 'ACUMULADO':
                        valores_setor.append(df_filtrado['Receita'].sum())
                    else:
                        val = df_filtrado[df_filtrado['Mes_Nome'] == m]['Receita'].sum()
                        valores_setor.append(val)
                valores_mensais_lista.append(valores_setor)
        else:
            # Fallback seguro caso a coluna não exista
            for _ in range(len(setores_group)):
                valores_mensais_lista.append([0.0] * len(colunas_meses_com_acumulado))
                
        setores_group['valores_mensais'] = valores_mensais_lista
        setores_resumo = setores_group.sort_values(by='Receita', ascending=False).to_dict(orient='records')

    # --- M1: COMERCIAL SaaS ---
    comercial_metrics = {'churn_rate': 2.6, 'ltv_medio': 1850.0, 'inadimplencia': 1.8, 'clientes_ativos': 950}

    # --- M4: PRODUTIVIDADE VETS (Visão Matricial Refatorada) ---
    vets_resumo = []
    vets_mensal = []
    if df_vets is not None and not df_vets.empty:
        # Fechamento Acumulado (Tabela 2)
        vets_group = df_vets.groupby('Veterinario')[['Meta_Faturamento', 'Realizado', 'Comissao']].sum().reset_index()
        vets_group['Custo_Pct'] = (vets_group['Comissao'] / vets_group['Realizado'] * 100).fillna(0)
        vets_resumo = vets_group.sort_values(by='Realizado', ascending=False).to_dict(orient='records')

        # Visão Mensal (Tabela 1)
        if 'Mês' in df_vets.columns:
            # Converte '2026-01' para datetime e extrai 'Jan'
            df_vets['Mês'] = pd.to_datetime(df_vets['Mês'])
            df_vets['Mes_Nome'] = df_vets['Mês'].dt.month.map(meses_map)
            
            for vet_nome, grupo_v in df_vets.groupby('Veterinario'):
                metas_m = []
                realizados_m = []
                
                for m in colunas_meses_com_acumulado:
                    if m == 'ACUMULADO':
                        metas_m.append(grupo_v['Meta_Faturamento'].sum())
                        realizados_m.append(grupo_v['Realizado'].sum())
                    else:
                        dados_mes = grupo_v[grupo_v['Mes_Nome'] == m]
                        metas_m.append(dados_mes['Meta_Faturamento'].sum() if not dados_mes.empty else 0.0)
                        realizados_m.append(dados_mes['Realizado'].sum() if not dados_mes.empty else 0.0)
                        
                vets_mensal.append({
                    'Veterinario': vet_nome,
                    'Metas_Mes': metas_m,
                    'Realizados_Mes': realizados_m
                })
        else:
            # Fallback seguro
            for vet_nome, grupo_v in df_vets.groupby('Veterinario'):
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
        if file and file.filename != '':
            try:
                resultados = processar_dados_transacionais(file)
            except Exception as e:
                erro = f"Erro ao processar arquivo: Verifique se as abas ('DRE', 'Fluxo_Caixa') estão corretas. Detalhe: {e}"
        else:
            erro = "Por favor, selecione um arquivo Excel (.xlsx) antes de processar."
            
    return render_template('index.html', resultados=resultados, erro=erro)

if __name__ == '__main__':
    app.run(debug=True, port=5000)