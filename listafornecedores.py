from pathlib import Path
from io import BytesIO
import pandas as pd
import streamlit as st
import plotly.express as px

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
    for k in ['uf', 'cat', 'tipo', 'obra']:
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
base['AVALIACAO'] = 'Não disponível'

def numero(v):
    return f'{v:,}'.replace(',', '.')

for col,(label,val) in zip(st.columns(5), [('Fornecedores na base',n),('Utilizados',usados),('Material',int(m.sum())),('Serviço',int(s.sum())),('OFs distintas',total)]):
    col.metric(label,numero(val))
st.caption('Material e serviço podem incluir o mesmo fornecedor. Classificação baseada no usuário emissor das OFs do período selecionado.')
st.divider()
st.subheader('Lista de fornecedores')
situacao = st.radio('Utilização', ['Todos','Utilizado','Sem OF no período'],horizontal=True)
tab = base if situacao == 'Todos' else base[base.SITUACAO.eq(situacao)]
campos = ['CDG_FORNECEDOR','RAZAO_SOCIAL','NOME_FANTASIA','CPF_CNPJ','UF_FORNECEDOR','CIDADE','CATEGORIAS_FORNECEDOR','CLASSIFICACAO','OFS_PERIODO','OFS_MATERIAL','OFS_SERVICO','OFS_NAO_CLASSIFICADAS','ULTIMA_OF','AVALIACAO']
rotulos = {'CDG_FORNECEDOR':'Código','RAZAO_SOCIAL':'Razão social','NOME_FANTASIA':'Nome fantasia','CPF_CNPJ':'CPF/CNPJ','UF_FORNECEDOR':'UF','CIDADE':'Cidade','CATEGORIAS_FORNECEDOR':'Categorias','CLASSIFICACAO':'Classificação','OFS_PERIODO':'Total de OFs','OFS_MATERIAL':'OFs material','OFS_SERVICO':'OFs serviço','OFS_NAO_CLASSIFICADAS':'OFs não classificadas','ULTIMA_OF':'Última OF','AVALIACAO':'Avaliação'}
tab = tab[[c for c in campos if c in tab]].sort_values(['OFS_PERIODO','RAZAO_SOCIAL'],ascending=[False,True]).rename(columns=rotulos)
st.caption(f'{numero(len(tab))} fornecedores encontrados')
st.dataframe(tab,hide_index=True,use_container_width=True,height=570,column_config={'Última OF':st.column_config.DateColumn('Última OF',format='DD/MM/YYYY'),'Razão social':st.column_config.TextColumn('Razão social',width='large'),'Categorias':st.column_config.TextColumn('Categorias',width='medium')})
exportar(tab,'consulta_fornecedores.xlsx')
with st.expander('Avaliação de fornecedores — integração futura'):
    st.info('A avaliação qualitativa ainda não está integrada. Nenhuma nota é atribuída nesta versão.')
    st.write('Espaço reservado para consolidar as avaliações mensais das obras por fornecedor.')
st.divider()
st.caption('Osborne • Suprimentos | Modelo de consulta • Histórico limitado à base extraída.')
