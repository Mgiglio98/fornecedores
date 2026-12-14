from pathlib import Path
from io import BytesIO
import pandas as pd
import streamlit as st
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

st.markdown('### OSBORNE  /  SUPRIMENTOS')
st.title('Consulta de fornecedores')
st.caption(f'Base ativa • Histórico de OFs de {minimo:%d/%m/%Y} a {ref:%d/%m/%Y} • Referência: última OF disponível')
if not tem_status:
    st.warning('Base anterior sem STATUS_OF: os indicadores podem incluir OFs não confirmadas ou canceladas. Substitua pelo relatório da nova query para aplicar os status 4, 5 e 7.')

def limpar_filtros():
    st.session_state['busca'] = ''
    for k in ['uf', 'cat', 'tipo', 'obra', 'mes_av', 'obra_av']:
        st.session_state[k] = []
    st.session_state['periodo'] = (
        max(minimo, ref - pd.DateOffset(months=12)).date(), ref.date()
    )

with st.sidebar:
    st.header('Filtros')
    st.button('Limpar filtros', use_container_width=True, on_click=limpar_filtros)
    busca = st.text_input('Fornecedor — razão social, fantasia ou CPF/CNPJ', key='busca')
    uf = st.multiselect('UF do fornecedor', sorted(cadastro.UF_FORNECEDOR.unique()), key='uf')
    categorias = sorted({x.strip() for s in cadastro.CATEGORIAS_FORNECEDOR for x in s.split(',') if x.strip()})
    cat = st.multiselect('Categoria cadastrada', categorias, key='cat')
    periodo = st.date_input('Período das OFs', value=(max(minimo,ref-pd.DateOffset(months=12)).date(),ref.date()), min_value=minimo.date(), max_value=ref.date(), key='periodo')
    tipo = st.multiselect('Tipo de compra', ['Material','Serviço','Não classificado'], key='tipo')
    obra = st.multiselect('Empreendimento', sorted(compras.OBRA.unique()), key='obra')
    st.caption('Tipo de compra inferido pelo login gerador da OF. A classificação é preliminar.')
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
        a[c] = pd.to_numeric(a[c], errors='coerce').where(lambda x:x.between(1,4))
    a['NOTA'] = a[CRITERIOS].mean(axis=1)
    return a
av = pd.DataFrame(columns=['CDG_FORNECEDOR','CDG_OBRA','MES_REFERENCIA','NOTA',*CRITERIOS,'OBSERVACOES'])
if ARQ_AV.exists():
    try:
        av = carregar_av(str(ARQ_AV), ARQ_AV.stat().st_mtime_ns)
        if av.CDG_FORNECEDOR.isna().any(): st.warning('Existem avaliações sem código cadastral; consulte a aba Pendencias.')
        av = av[av.CDG_FORNECEDOR.notna()]
    except Exception as e: st.warning(f'Não foi possível carregar avaliações: {e}')
with st.sidebar:
    st.subheader('Avaliações')
    meses_av = st.multiselect('Mês da avaliação', sorted(av.MES_REFERENCIA.dropna().unique()), key='mes_av')
    obras_av = st.multiselect('Obra avaliadora', sorted(av.CDG_OBRA.dropna().unique()), key='obra_av')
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

for col,(label,val) in zip(st.columns(5), [('Fornecedores na base',n),('Utilizados',usados),('Material',int(m.sum())),('Serviço',int(s.sum())),('OFs distintas',total)]):
    col.metric(label,numero(val))
st.caption('Material e serviço podem incluir o mesmo fornecedor. Classificação baseada no usuário emissor das OFs do período selecionado.')
st.divider()
st.subheader('Lista de fornecedores')
situacao = st.radio('Utilização', ['Todos','Utilizado','Sem OF no período'],horizontal=True)
tab = base if situacao == 'Todos' else base[base.SITUACAO.eq(situacao)]
campos = ['RAZAO_SOCIAL','UF_FORNECEDOR','CLASSIFICACAO','OFS_PERIODO','AVALIACAO','QTD_AVALIACOES','OBRAS_AVALIADORAS','CDG_FORNECEDOR','NOME_FANTASIA','CPF_CNPJ','CIDADE','CATEGORIAS_FORNECEDOR','OFS_MATERIAL','OFS_SERVICO','OFS_NAO_CLASSIFICADAS','ULTIMA_OF']
rotulos = {'CDG_FORNECEDOR':'Código','RAZAO_SOCIAL':'Razão social','NOME_FANTASIA':'Nome fantasia','CPF_CNPJ':'CPF/CNPJ','UF_FORNECEDOR':'UF','CIDADE':'Cidade','CATEGORIAS_FORNECEDOR':'Categorias','CLASSIFICACAO':'Classificação','OFS_PERIODO':'Total de OFs','OFS_MATERIAL':'OFs material','OFS_SERVICO':'OFs serviço','OFS_NAO_CLASSIFICADAS':'OFs não classificadas','ULTIMA_OF':'Última OF','AVALIACAO':'Nota (1–4)','QTD_AVALIACOES':'Avaliações','OBRAS_AVALIADORAS':'Obras avaliadoras'}
tab = tab[[c for c in campos if c in tab]].sort_values(['OFS_PERIODO','RAZAO_SOCIAL'],ascending=[False,True]).rename(columns=rotulos)
st.caption(f'{numero(len(tab))} fornecedores encontrados')
def cor_nota(v):
    if pd.isna(v): return '#94a3b8'
    if v < 1.5: return '#c65353'
    if v < 2.5: return '#d97706'
    if v < 3.5: return '#397bb5'
    return '#16865b'

def estilo_nota(v):
    return f'color: {cor_nota(v)}; font-weight: bold'

visual = tab.copy()
visual['Código'] = visual['Código'].astype(str).str.lstrip('0').replace('', '0')
estilizado = visual.style.map(estilo_nota, subset=['Nota (1–4)'])
st.dataframe(estilizado,hide_index=True,use_container_width=True,
    height=min(570, 38 + 35 * max(1,len(visual))),
    column_config={'Última OF':st.column_config.DateColumn('Última OF',format='DD/MM/YYYY'),
    'Razão social':st.column_config.TextColumn('Razão social',width='large'),
    'Categorias':st.column_config.TextColumn('Categorias',width='medium'),
    'Nota (1–4)':st.column_config.NumberColumn('Nota (1–4)',format='%.2f')})
exportar(tab,'consulta_fornecedores.xlsx')
st.divider()
st.subheader('Avaliação de fornecedores')
if validas.empty:
    st.info('Nenhuma avaliação válida para os filtros selecionados.')
else:
    nomes=base.set_index('CDG_FORNECEDOR').RAZAO_SOCIAL.to_dict()
    ids=sorted(validas.CDG_FORNECEDOR.unique(),key=lambda x:nomes.get(x,x))
    if len(ids)>1:
        a,b,c=st.columns(3)
        a.metric('Fornecedores avaliados',len(ids))
        b.metric('Avaliações recebidas',len(validas))
        c.metric('Nota média das avaliações',f'{validas.NOTA.mean():.2f} / 4'.replace('.',','))
        escolhido=st.selectbox('Fornecedor avaliado',ids,format_func=lambda x:f'{nomes.get(x,x)} ({str(x).lstrip("0")})')
    else:
        escolhido=ids[0]
        st.markdown(f'**{nomes.get(escolhido,escolhido)}**')
    ficha=validas[validas.CDG_FORNECEDOR.eq(escolhido)]
    a,b,c=st.columns(3)
    nota = ficha.NOTA.mean()
    a.caption('Nota consolidada')
    a.markdown(f'<span style="font-size: 2rem; color: {cor_nota(nota)}">{nota:.2f} / 4</span>'.replace(f'{nota:.2f}',f'{nota:.2f}'.replace('.',',')), unsafe_allow_html=True)
    b.metric('Avaliações',len(ficha)); c.metric('Obras avaliadoras',ficha.CDG_OBRA.nunique())
    medias=ficha[CRITERIOS].mean().reindex(CRITERIOS)
    nomes_criterios=['Prazo','Segurança','Qualidade','Conformidade','Atendimento']
    fig=go.Figure()
    fig.add_trace(go.Bar(y=nomes_criterios,x=[4]*5,orientation='h',marker_color='rgba(148,163,184,0.18)',hoverinfo='skip',showlegend=False))
    fig.add_trace(go.Bar(y=nomes_criterios,x=medias.fillna(0).tolist(),orientation='h',marker_color=[cor_nota(v) for v in medias],text=[f'{v:.2f}'.replace('.',',') if pd.notna(v) else '' for v in medias],textposition='inside',hovertemplate='%{y}: %{text}<extra></extra>',showlegend=False))
    for nome,v in zip(nomes_criterios,medias):
        if pd.isna(v): fig.add_annotation(x=0.08,y=nome,text='Sem avaliação',showarrow=False,xanchor='left',font=dict(color='#94a3b8'))
    fig.update_layout(barmode='overlay',height=290,margin=dict(l=10,r=10,t=10,b=10),xaxis=dict(range=[0,4],dtick=1,title='Nota'),yaxis=dict(autorange='reversed',title=None))
    st.plotly_chart(fig,use_container_width=True)
    st.caption('Escala de cores: 1–1,49 Ruim · 1,50–2,49 Regular · 2,50–3,49 Bom · 3,50–4 Muito bom. Cinza: sem avaliação.')
    historico=ficha[['CDG_OBRA','MES_REFERENCIA',*CRITERIOS,'NOTA','OBSERVACOES']].sort_values('MES_REFERENCIA',ascending=False).rename(columns={'CDG_OBRA':'Obra','MES_REFERENCIA':'Referência','NOTA':'Nota','OBSERVACOES':'Observações',**dict(zip(CRITERIOS,nomes_criterios))})
    st.dataframe(historico.style.map(estilo_nota,subset=[*nomes_criterios,'Nota']),hide_index=True,use_container_width=True,height=min(400,38+35*max(1,len(historico))))
    st.caption('Nota geral: média das avaliações individuais. Respostas vazias e não aplicáveis não entram na média. Cada avaliação tem o mesmo peso.')
st.divider()
st.caption('Osborne • Suprimentos | Modelo de consulta • Histórico limitado à base extraída.')
