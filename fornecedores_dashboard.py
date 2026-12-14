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
st.title('Gestão de fornecedores')
st.caption(f'Base ativa • Histórico de OFs de {minimo:%d/%m/%Y} a {ref:%d/%m/%Y} • Referência: última OF disponível')
if not tem_status:
    st.warning('Base anterior sem STATUS_OF: os indicadores podem incluir OFs não confirmadas ou canceladas. Substitua pelo relatório da nova query para aplicar os status 4, 5 e 7.')

with st.sidebar:
    st.header('Filtros')
    if st.button('Limpar filtros', use_container_width=True):
        for k in ['busca','uf','cat','periodo','tipo','obra']:
            st.session_state.pop(k,None)
        st.rerun()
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
