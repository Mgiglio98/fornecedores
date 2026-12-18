from pathlib import Path
import re
from io import BytesIO
import pandas as pd
import streamlit as st
from st_aggrid import AgGrid, GridOptionsBuilder, JsCode
import plotly.express as px
import plotly.graph_objects as go

st.set_page_config(page_title='Gestão de Fornecedores | Osborne', page_icon='📦', layout='wide')
ARQUIVO = Path(__file__).parent / 'PainelFornecedores.xlsx'
MATERIAL = {'MATHEUS.ALMEIDA', 'ANTONIO.MACEDO', 'VANDERLEI.SOUZA'}
ADMIN = {8888, 8889, 9988, 9989, 9990, 9999}
STATUS_VALIDOS = {4, 5, 7}
COR = '#1769aa'

@st.cache_data(ttl=900)
def carregar(caminho, versao):
    d = pd.read_excel(caminho, dtype={'CDG_FORNECEDOR':str, 'CPF_CNPJ':str})
    d.columns = d.columns.str.strip().str.upper()
    obrig = {'CDG_FORNECEDOR','CPF_CNPJ','RAZAO_SOCIAL','NOME_FANTASIA','STATUS_FORNECEDOR','UF_FORNECEDOR','DATA_CADASTRO','CATEGORIAS_FORNECEDOR','CDG_OF','DATA_OF','USUARIO_OF','CDG_OBRA','EMPREENDIMENTO'}
    if obrig - set(d):
        raise ValueError('Campos ausentes: ' + ', '.join(sorted(obrig-set(d))))
    d = d[pd.to_numeric(d.STATUS_FORNECEDOR, errors='coerce').eq(0)].copy()
    for c in ['DATA_OF','DATA_CADASTRO']:
        d[c] = pd.to_datetime(d[c], errors='coerce').dt.normalize()
    for c in ['RAZAO_SOCIAL','NOME_FANTASIA','UF_FORNECEDOR','CPF_CNPJ','CATEGORIAS_FORNECEDOR','USUARIO_OF','EMPREENDIMENTO']:
        d[c] = d[c].fillna('').astype(str).str.strip()
    d['CPF_CNPJ'] = d.CPF_CNPJ.str.replace(r'\.0$', '', regex=True)
    d['UF_FORNECEDOR'] = d.UF_FORNECEDOR.str.upper()
    d['CATEGORIAS_FORNECEDOR'] = d.CATEGORIAS_FORNECEDOR.str.upper()
    d['CDG_OBRA'] = pd.to_numeric(d.CDG_OBRA, errors='coerce').astype('Int64')
    d['CDG_OF'] = pd.to_numeric(d.CDG_OF, errors='coerce').astype('Int64')
    cadastro = d.drop_duplicates('CDG_FORNECEDOR').copy()
    compras = d[d.CDG_OF.notna() & d.DATA_OF.notna() & d.CDG_OBRA.notna() & ~d.CDG_OBRA.isin(ADMIN)].copy()
    if 'STATUS_OF' in compras:
        compras = compras[pd.to_numeric(compras.STATUS_OF, errors='coerce').isin(STATUS_VALIDOS)]
    compras = compras.drop_duplicates(['CDG_OF','CDG_OBRA','CDG_FORNECEDOR']).copy()
    u = compras.USUARIO_OF.str.upper()
    compras['TIPO_COMPRA'] = 'Serviço'
    compras.loc[u.isin(MATERIAL),'TIPO_COMPRA'] = 'Material'
    compras.loc[u.eq(''),'TIPO_COMPRA'] = 'Não classificado'
    compras['OBRA'] = compras.CDG_OBRA.astype(str) + ' — ' + compras.EMPREENDIMENTO
    return cadastro, compras, 'STATUS_OF' in d.columns

if not ARQUIVO.exists():
    st.error('Coloque PainelFornecedores.xlsx na mesma pasta do app.py.'); st.stop()
try:
    cadastro, compras, tem_status = carregar(str(ARQUIVO), ARQUIVO.stat().st_mtime_ns)
except Exception as e:
    st.error(f'Não foi possível carregar a base: {e}'); st.stop()
if compras.empty:
    st.warning('Nenhuma OF elegível encontrada na base.'); st.stop()
ref = compras.DATA_OF.max()
minimo = compras.DATA_OF.min()

st.markdown("""<style>
.block-container {max-width: 1450px; padding-top: 2.4rem; padding-bottom: 1rem;}
[data-testid=stVerticalBlock] {gap: .7rem;}
[data-testid=stDialog] [role=dialog] {width: min(1000px, 95vw); max-width: 95vw;}
</style>""", unsafe_allow_html=True)
st.caption('OSBORNE  /  SUPRIMENTOS')
st.title('Painel de fornecedores')
st.caption(f'Base ativa · Histórico de OFs: {minimo:%d/%m/%Y} a {ref:%d/%m/%Y}')
if not tem_status:
    st.warning('Base sem STATUS_OF: não foi possível validar os status das OFs.')

def limpar_filtros():
    st.session_state['busca'] = ''
    st.session_state.pop('ultima_selecao_modal', None)
    st.session_state['situacao_av'] = 'Todos'
    st.session_state['faixas_av'] = []
    st.session_state['utilizacao'] = 'Todos'
    st.session_state['geracao_tabela'] = st.session_state.get('geracao_tabela', 0) + 1
    for k in ['uf', 'cat', 'tipo', 'obra', 'mes_av', 'obra_av']:
        st.session_state[k] = []
    st.session_state['periodo'] = (
        max(minimo, ref - pd.DateOffset(months=12)).date(), ref.date()
    )

busca_col, reset_col = st.columns([5,1], vertical_alignment='bottom')
with busca_col:
    busca = st.text_input('Buscar fornecedor', key='busca', placeholder='Razão social, fantasia ou CPF/CNPJ')
with reset_col:
    st.button('Limpar filtros', use_container_width=True, on_click=limpar_filtros)
a,b,c,d = st.columns([1,2,1.5,2])
with a:
    uf = st.multiselect('UF', sorted(cadastro.UF_FORNECEDOR.unique()), key='uf', placeholder='Todas')
with b:
    categorias = sorted({x.strip() for s in cadastro.CATEGORIAS_FORNECEDOR for x in s.split(',') if x.strip()})
    cat = st.multiselect('Categoria', categorias, key='cat', placeholder='Todas')
with c:
    tipo = st.multiselect('Tipo de compra', ['Material','Serviço','Não classificado'], key='tipo', placeholder='Todos', help='Classificação preliminar pelo usuário emissor da OF.')
with d:
    periodo = st.date_input('Período das OFs', value=(max(minimo,ref-pd.DateOffset(months=12)).date(),ref.date()), min_value=minimo.date(), max_value=ref.date(), key='periodo', format='DD/MM/YYYY')
with st.expander('Mais filtros', expanded=False):
    obra = st.multiselect('Empreendimento', sorted(compras.OBRA.unique()), key='obra', placeholder='Todos')
    situacao = st.radio('Utilização', ['Todos','Utilizado','Sem OF no período'],horizontal=True,key='utilizacao')
    filtros_av = st.container()
if len(periodo)!=2:
    st.info('Selecione a data final do período.'); st.stop()
ini,fim = map(pd.Timestamp,periodo)
base = cadastro.copy()
if busca.strip():
    q=busca.strip(); dig=''.join(filter(str.isdigit,q))
    mask=base.RAZAO_SOCIAL.str.contains(q,case=False,regex=False)|base.NOME_FANTASIA.str.contains(q,case=False,regex=False)|base.CPF_CNPJ.str.contains(q,case=False,regex=False)
    if dig and not any(c.isalpha() for c in q):
        mask |= base.CPF_CNPJ.str.replace(r'\D','',regex=True).str.contains(dig,regex=False)
    base=base[mask]
if uf: base=base[base.UF_FORNECEDOR.isin(uf)]
if cat: base=base[base.CATEGORIAS_FORNECEDOR.map(lambda s: bool(set(cat)&{x.strip() for x in s.split(',')}))]
mov=compras[compras.CDG_FORNECEDOR.isin(base.CDG_FORNECEDOR)].copy()
if tipo: mov=mov[mov.TIPO_COMPRA.isin(tipo)]
if obra: mov=mov[mov.OBRA.isin(obra)]
# Obra/tipo restringem o universo ao histórico observado, não apenas ao período.
if tipo or obra: base=base[base.CDG_FORNECEDOR.isin(mov.CDG_FORNECEDOR)]
sel=mov[mov.DATA_OF.between(ini,fim)].copy()
# OFs distintas: uma OF pode aparecer em mais de uma obra.
qtd=sel.groupby('CDG_FORNECEDOR').CDG_OF.nunique()
ultima=mov[mov.DATA_OF.le(fim)].groupby('CDG_FORNECEDOR').DATA_OF.max()
base['OFS_PERIODO']=base.CDG_FORNECEDOR.map(qtd).fillna(0).astype(int)
base['ULTIMA_OF']=base.CDG_FORNECEDOR.map(ultima)
base['DIAS_SEM_OF']=(fim-base.ULTIMA_OF).dt.days.astype('Int64')
base['SITUACAO']=base.OFS_PERIODO.gt(0).map({True:'Utilizado',False:'Sem OF no período'})
base['RECENCIA']=pd.cut(base.DIAS_SEM_OF.astype(float),[-1,30,90,180,365,float('inf')],labels=['Até 30 dias','31–90 dias','91–180 dias','181–365 dias','Mais de 365 dias']).astype(object).fillna('Sem histórico')
n=len(base); usados=int(base.OFS_PERIODO.gt(0).sum()); total=sel.CDG_OF.nunique()
novos=int(base.DATA_CADASTRO.between(ini,fim).sum())
sem_cat=int(base.CATEGORIAS_FORNECEDOR.eq('').sum())
rank=qtd.sort_values(ascending=False)
pareto=int((rank.cumsum()/rank.sum()<.8).sum()+1) if len(rank) else 0

def barras(d,x,y,titulo,h=False):
    if d.empty: st.info('Sem dados para esta seleção.'); return
    fig=px.bar(d,x=x,y=y,orientation='h' if h else 'v',text=x if h else y,color_discrete_sequence=[COR],title=titulo)
    fig.update_traces(textposition='auto')
    fig.update_layout(showlegend=False,margin=dict(l=10,r=10,t=55,b=15),height=350,xaxis_title=None,yaxis_title=None)
    if h: fig.update_yaxes(autorange='reversed')
    st.plotly_chart(fig,use_container_width=True)

def exportar(d,nome):
    out=BytesIO(); d.to_excel(out,index=False,engine='openpyxl')
    st.download_button('Baixar Excel',out.getvalue(),nome,mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key=nome)

# Classificação por compras no período, respeitando os filtros ativos.
contagens = sel.groupby(['CDG_FORNECEDOR','TIPO_COMPRA']).CDG_OF.nunique().unstack(fill_value=0)
for tipo_nome, campo in [('Material','OFS_MATERIAL'),('Serviço','OFS_SERVICO'),('Não classificado','OFS_NAO_CLASSIFICADAS')]:
    serie = contagens[tipo_nome] if tipo_nome in contagens else pd.Series(dtype=int)
    base[campo] = base.CDG_FORNECEDOR.map(serie).fillna(0).astype(int)
m = base.OFS_MATERIAL.gt(0)
s = base.OFS_SERVICO.gt(0)
base['CLASSIFICACAO'] = 'Sem OF no período'
base.loc[base.OFS_PERIODO.gt(0),'CLASSIFICACAO'] = 'Não classificado'
base.loc[m,'CLASSIFICACAO'] = 'Material'
base.loc[s,'CLASSIFICACAO'] = 'Serviço'
base.loc[m & s,'CLASSIFICACAO'] = 'Material e Serviço'
CRITERIOS = ['PRAZO','SEGURANCA','QUALIDADE','CONFORMIDADE','ATENDIMENTO']
ARQ_AV = Path(__file__).parent / 'AvaliacoesFornecedores.xlsx'
@st.cache_data(ttl=900)
def carregar_av(path, versao):
    a = pd.read_excel(path, sheet_name='Avaliacoes', dtype={'CDG_FORNECEDOR':str,'CDG_OBRA':str,'MES_REFERENCIA':str})
    for c in CRITERIOS:
        a[c] = pd.to_numeric(a[c], errors='coerce').where(lambda x:x.between(1,4)) * 3 - 2
    a['NOTA'] = a[CRITERIOS].mean(axis=1)
    return a
av = pd.DataFrame(columns=['CDG_FORNECEDOR','CDG_OBRA','MES_REFERENCIA','NOTA',*CRITERIOS,'OBSERVACOES'])
if ARQ_AV.exists():
    try:
        av = carregar_av(str(ARQ_AV), ARQ_AV.stat().st_mtime_ns)
        if av.CDG_FORNECEDOR.isna().any(): st.warning('Existem avaliações sem código cadastral; consulte a aba Pendencias.')
        av = av[av.CDG_FORNECEDOR.notna()]
    except Exception as e: st.warning(f'Não foi possível carregar avaliações: {e}')
with filtros_av:
    a,b,c,d = st.columns(4)
    with a:
        meses_av = st.multiselect('Mês da avaliação', sorted(av.MES_REFERENCIA.dropna().unique()), key='mes_av', placeholder='Todos')
    with b:
        obras_av = st.multiselect('Obra avaliadora', sorted(av.CDG_OBRA.dropna().unique()), key='obra_av', placeholder='Todas')
    with c:
        situacao_av = st.selectbox('Situação da avaliação', ['Todos','Avaliados','Não avaliados'], key='situacao_av')
    with d:
        faixas_av = st.multiselect('Classificação da avaliação', ['Muito bom','Bom','Regular','Ruim'], key='faixas_av', placeholder='Todas')
    st.caption('Período de avaliação independente das datas das OFs.')
if meses_av: av = av[av.MES_REFERENCIA.isin(meses_av)]
if obras_av: av = av[av.CDG_OBRA.isin(obras_av)]
av = av[av.CDG_FORNECEDOR.isin(base.CDG_FORNECEDOR)].copy()
validas = av[av.NOTA.notna()]
base['AVALIACAO'] = base.CDG_FORNECEDOR.map(validas.groupby('CDG_FORNECEDOR').NOTA.mean()).round(2)
base['QTD_AVALIACOES'] = base.CDG_FORNECEDOR.map(validas.groupby('CDG_FORNECEDOR').size()).fillna(0).astype(int)
base['OBRAS_AVALIADORAS'] = base.CDG_FORNECEDOR.map(validas.groupby('CDG_FORNECEDOR').CDG_OBRA.nunique()).fillna(0).astype(int)

def numero(v):
    return f'{v:,}'.replace(',', '.')

def faixa(v):
    if pd.isna(v): return 'Sem avaliação'
    if v < 2.5: return 'Ruim'
    if v < 5.5: return 'Regular'
    if v < 8.5: return 'Bom'
    return 'Muito bom'

def cor_nota(v):
    return {'Ruim':'#c65353','Regular':'#d97706','Bom':'#397bb5','Muito bom':'#16865b','Sem avaliação':'#94a3b8'}[faixa(v)]

def estilo_nota(v):
    return f'color: {cor_nota(v)}; font-weight: bold'

def fmt_nota(v):
    return '—' if pd.isna(v) else f'{v:.2f}'.replace('.', ',')

base['FAIXA_AV'] = base.AVALIACAO.map(faixa)
if situacao_av == 'Avaliados': base = base[base.AVALIACAO.notna()]
if situacao_av == 'Não avaliados': base = base[base.AVALIACAO.isna()]
if faixas_av: base = base[base.FAIXA_AV.isin(faixas_av)]
sel = sel[sel.CDG_FORNECEDOR.isin(base.CDG_FORNECEDOR)]
validas = validas[validas.CDG_FORNECEDOR.isin(base.CDG_FORNECEDOR)]
tab = (base if situacao == 'Todos' else base[base.SITUACAO.eq(situacao)]).sort_values(['AVALIACAO', 'OFS_PERIODO', 'RAZAO_SOCIAL'], ascending=[False, False, True], na_position='last').reset_index(drop=True)
campos = ['RAZAO_SOCIAL','UF_FORNECEDOR','CLASSIFICACAO','OFS_PERIODO','AVALIACAO']
rotulos = dict(zip(campos,['Fornecedor','UF','Tipo','OFs','Nota (1–10)']))
visual = tab[campos].rename(columns=rotulos).copy()
# Nota numérica para permitir ordenação correta; código oculto identifica a linha.
visual['ID_FORNECEDOR'] = tab.CDG_FORNECEDOR.astype(str)
visual = visual.astype(object).where(pd.notna(visual), None)
import hashlib
assinatura = hashlib.sha256(pd.util.hash_pandas_object(tab[['CDG_FORNECEDOR',*campos]],index=False).values.tobytes()).hexdigest()[:16]
chave = f"lista_{assinatura}_{st.session_state.get('geracao_tabela',0)}"
extras = ['CDG_FORNECEDOR','NOME_FANTASIA','CPF_CNPJ','CIDADE','MUNICIPIO','CATEGORIAS_FORNECEDOR','OFS_MATERIAL','OFS_SERVICO','OFS_NAO_CLASSIFICADAS','DATA_CADASTRO','ULTIMA_OF','QTD_AVALIACOES','OBRAS_AVALIADORAS','FAIXA_AV']
a,b = st.columns([5,1],vertical_alignment='center')
with a:
    st.subheader('Fornecedores')
    st.caption(f'{numero(len(tab))} encontrados · Clique duas vezes sobre um fornecedor para abrir os detalhes.')
with b:
    exportar(tab[[c for c in campos+extras if c in tab]].rename(columns=rotulos),'consulta_fornecedores.xlsx')

def fechar_ficha():
    st.session_state['geracao_tabela'] = st.session_state.get('geracao_tabela', 0) + 1
    st.session_state.pop('ultima_selecao_modal', None)

@st.dialog('Detalhes do fornecedor', width='large', on_dismiss=fechar_ficha)
def abrir_ficha(registro, ficha):
    def dado(campo):
        v=registro.get(campo)
        return '—' if pd.isna(v) or v=='' else str(v)
    st.subheader(dado('RAZAO_SOCIAL'))
    st.caption(f"{dado('UF_FORNECEDOR')} · {dado('CLASSIFICACAO')} · Código {dado('CDG_FORNECEDOR').lstrip('0')}")
    a,b,c=st.columns(3)
    a.metric('OFs no período',numero(registro.OFS_PERIODO))
    b.metric('Nota consolidada',fmt_nota(registro.AVALIACAO)+' / 10' if pd.notna(registro.AVALIACAO) else '—')
    c.metric('Avaliações',numero(registro.QTD_AVALIACOES))
    a,b=st.columns([1,1.6])
    with a:
        st.markdown('**Histórico de compras**')
        for nome,campo in [('Material','OFS_MATERIAL'),('Serviço','OFS_SERVICO'),('Não classificado','OFS_NAO_CLASSIFICADAS')]:
            q=int(registro[campo])
            if nome=='Não classificado' and not q: continue
            st.caption(f'{nome} · {numero(q)} OFs')
            st.progress(min(1,q/max(1,int(registro.OFS_PERIODO))))
        st.caption('Última OF: '+(registro.ULTIMA_OF.strftime('%d/%m/%Y') if pd.notna(registro.ULTIMA_OF) else '—'))
    with b:
        st.markdown('**Desempenho qualitativo**')
        if ficha.empty:
            st.info('Sem avaliação válida para os filtros selecionados.')
        else:
            st.caption(f'{faixa(registro.AVALIACAO)} · {ficha.CDG_OBRA.nunique()} obra(s) avaliadora(s)')
            medias=ficha[CRITERIOS].mean().reindex(CRITERIOS)
            nomes=['Prazo','Segurança','Qualidade','Conformidade','Atendimento']
            fig=go.Figure()
            fig.add_bar(y=nomes,x=[10]*5,orientation='h',marker_color='#e9edf2',hoverinfo='skip',showlegend=False)
            fig.add_bar(y=nomes,x=medias.fillna(0),orientation='h',marker_color=[cor_nota(v) for v in medias],text=[fmt_nota(v) if pd.notna(v) else '' for v in medias],textposition='inside',insidetextfont=dict(color='white'),hovertemplate='%{y}: %{text}<extra></extra>',showlegend=False)
            for nome,v in zip(nomes,medias):
                if pd.isna(v): fig.add_annotation(x=.08,y=nome,text='Sem avaliação',showarrow=False,xanchor='left',font=dict(color='#64748b'))
            fig.update_layout(barmode='overlay',height=225,margin=dict(l=0,r=5,t=5,b=10),xaxis=dict(range=[0,10],dtick=2),yaxis=dict(autorange='reversed'))
            st.plotly_chart(fig,use_container_width=True,config={'displayModeBar':False})
    with st.expander('Dados cadastrais'):
        st.write('**Nome fantasia:**',dado('NOME_FANTASIA'))
        st.write('**CPF/CNPJ:**',dado('CPF_CNPJ'))
        st.write('**Cidade:**',dado('CIDADE'))
        st.write('**Categorias:**',dado('CATEGORIAS_FORNECEDOR'))
    if not ficha.empty:
        with st.expander('Histórico das avaliações e observações'):
            hist=ficha[['CDG_OBRA','MES_REFERENCIA',*CRITERIOS,'NOTA','OBSERVACOES']].sort_values('MES_REFERENCIA',ascending=False).copy()
            for c in [*CRITERIOS,'NOTA']: hist[c]=hist[c].map(fmt_nota)
            hist['OBSERVACOES']=hist.OBSERVACOES.fillna('—').replace('', '—')
            hist=hist.rename(columns={'CDG_OBRA':'Obra','MES_REFERENCIA':'Referência','NOTA':'Nota','OBSERVACOES':'Observações',**dict(zip(CRITERIOS,['Prazo','Segurança','Qualidade','Conformidade','Atendimento']))})
            st.dataframe(hist,hide_index=True,use_container_width=True)
            st.caption('Média das avaliações individuais, com pesos iguais. Respostas vazias ou não aplicáveis não entram na média.')
    if st.button('Fechar',use_container_width=True):
        fechar_ficha()
        st.rerun()

if tab.empty:
    st.info('Nenhum fornecedor encontrado.')
else:
    gb = GridOptionsBuilder.from_dataframe(visual)
    gb.configure_default_column(sortable=True, resizable=True, filter=False, suppressMovable=True)
    gb.configure_column('Fornecedor', flex=4, minWidth=260)
    gb.configure_column('UF', flex=1, minWidth=65, maxWidth=100)
    gb.configure_column('Tipo', flex=2, minWidth=155)
    gb.configure_column('OFs', flex=1, minWidth=80, type=['numericColumn'])
    gb.configure_column('ID_FORNECEDOR', hide=True, suppressColumnsToolPanel=True)
    gb.configure_column('Nota (1–10)', flex=1, minWidth=115, type=['numericColumn'],
        valueFormatter=JsCode("""function(p) { return p.value == null ? '—' : Number(p.value).toLocaleString('pt-BR', {minimumFractionDigits:2, maximumFractionDigits:2}); }"""),
        cellStyle=JsCode("""function(p) { const v=p.value; return {fontWeight:'bold', color:v==null?'#94a3b8':v<2.5?'#c65353':v<5.5?'#d97706':v<8.5?'#397bb5':'#16865b'}; }"""))
    gb.configure_grid_options(
        rowSelection={'mode':'singleRow','checkboxes':False,'enableClickSelection':False},
        getRowId=JsCode("function(p) { return String(p.data.ID_FORNECEDOR); }"),
        onRowDoubleClicked=JsCode("function(e) { e.node.setSelected(true, true); }"),
        suppressCellFocus=True, rowHeight=35, headerHeight=38,
        localeText={'noRowsToShow':'Nenhum fornecedor encontrado'})
    evento = AgGrid(visual, gridOptions=gb.build(),
        height=min(650, 40+35*len(tab)), theme='streamlit',
        update_on=['selectionChanged'], allow_unsafe_jscode=True,
        key=chave)
    linhas = evento.selected_rows
    if linhas is not None and len(linhas):
        linha = linhas.iloc[0] if isinstance(linhas, pd.DataFrame) else linhas[0]
        codigo = str(linha['ID_FORNECEDOR'])
        selecao = (chave, codigo)
        if selecao != st.session_state.get('ultima_selecao_modal'):
            st.session_state['ultima_selecao_modal'] = selecao
            registros = tab[tab.CDG_FORNECEDOR.astype(str).eq(codigo)]
            if not registros.empty:
                registro = registros.iloc[0]
                abrir_ficha(registro, validas[validas.CDG_FORNECEDOR.eq(registro.CDG_FORNECEDOR)])
st.caption('Osborne · Suprimentos | Histórico limitado à base extraída.')
