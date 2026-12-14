from pathlib import Path
import re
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

st.markdown('''<style>.block-container {padding-top: 2.5rem; padding-bottom: 1.5rem;} [data-testid=stVerticalBlock] {gap: .65rem;} hr {margin: .7rem 0 !important;}</style>''', unsafe_allow_html=True)
st.caption('OSBORNE / SUPRIMENTOS')
st.title('Consulta de fornecedores')
st.caption(f'Base ativa • Histórico de OFs de {minimo:%d/%m/%Y} a {ref:%d/%m/%Y} • Referência: última OF disponível')
if not tem_status:
    st.warning('Base anterior sem STATUS_OF: os indicadores podem incluir OFs não confirmadas ou canceladas. Substitua pelo relatório da nova query para aplicar os status 4, 5 e 7.')

def limpar_filtros():
    st.session_state['busca'] = ''
    st.session_state['situacao_av'] = 'Todos'
    st.session_state['faixas_av'] = []
    st.session_state['utilizacao'] = 'Todos'
    st.session_state['geracao_tabela'] = st.session_state.get('geracao_tabela', 0) + 1
    for k in ['uf', 'cat', 'tipo', 'obra', 'mes_av', 'obra_av']:
        st.session_state[k] = []
    st.session_state['periodo'] = (
        max(minimo, ref - pd.DateOffset(months=12)).date(), ref.date()
    )

with st.sidebar:
    st.header('Filtros')
    st.button('Limpar filtros', use_container_width=True, on_click=limpar_filtros)
    busca = st.text_input('Buscar fornecedor', key='busca', placeholder='Razão social, fantasia ou CPF/CNPJ')
    uf = st.multiselect('UF do fornecedor', sorted(cadastro.UF_FORNECEDOR.unique()), key='uf', placeholder='Selecionar')
    categorias = sorted({x.strip() for s in cadastro.CATEGORIAS_FORNECEDOR for x in s.split(',') if x.strip()})
    cat = st.multiselect('Categoria cadastrada', categorias, key='cat', placeholder='Selecionar')
    periodo = st.date_input('Período das OFs', value=(max(minimo,ref-pd.DateOffset(months=12)).date(),ref.date()), min_value=minimo.date(), max_value=ref.date(), key='periodo', format='DD/MM/YYYY')
    tipo = st.multiselect('Tipo de compra', ['Material','Serviço','Não classificado'], key='tipo', placeholder='Selecionar')
    obra = st.multiselect('Empreendimento', sorted(compras.OBRA.unique()), key='obra', placeholder='Selecionar')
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
    meses_av = st.multiselect('Mês da avaliação', sorted(av.MES_REFERENCIA.dropna().unique()), key='mes_av', placeholder='Selecionar')
    obras_av = st.multiselect('Obra avaliadora', sorted(av.CDG_OBRA.dropna().unique()), key='obra_av', placeholder='Selecionar')
    situacao_av = st.radio('Situação da avaliação', ['Todos','Avaliados','Não avaliados'], key='situacao_av')
    faixas_av = st.multiselect('Classificação da avaliação', ['Muito bom','Bom','Regular','Ruim'], key='faixas_av', placeholder='Selecionar')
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
    if v < 1.5: return 'Ruim'
    if v < 2.5: return 'Regular'
    if v < 3.5: return 'Bom'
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
for col,(label,val) in zip(st.columns(5), [('Fornecedores na base',len(base)),('Utilizados',int(base.OFS_PERIODO.gt(0).sum())),('Material',int(base.OFS_MATERIAL.gt(0).sum())),('Serviço',int(base.OFS_SERVICO.gt(0).sum())),('OFs distintas',sel.CDG_OF.nunique())]):
    with col.container(border=True): st.metric(label,numero(val))
st.caption('Material e serviço podem incluir o mesmo fornecedor. Classificação baseada no usuário emissor das OFs do período selecionado.')
st.divider()
st.subheader('Lista de fornecedores')
situacao = st.radio('Utilização', ['Todos','Utilizado','Sem OF no período'],horizontal=True,key='utilizacao')
tab = (base if situacao == 'Todos' else base[base.SITUACAO.eq(situacao)]).sort_values(['OFS_PERIODO','RAZAO_SOCIAL'],ascending=[False,True]).reset_index(drop=True)
campos = ['CDG_FORNECEDOR','RAZAO_SOCIAL','UF_FORNECEDOR','CLASSIFICACAO','OFS_PERIODO','ULTIMA_OF','AVALIACAO','QTD_AVALIACOES']
rotulos = dict(zip(campos,['Código','Razão social','UF','Classificação','OFs','Última OF','Nota (1–4)','Avaliações']))
visual = tab[campos].rename(columns=rotulos).copy()
visual['Código'] = visual['Código'].astype(str).str.lstrip('0').replace('', '0')
visual['Última OF'] = visual['Última OF'].dt.strftime('%d/%m/%Y').fillna('—')
visual['Nota (1–4)'] = visual['Nota (1–4)'].map(fmt_nota)
cores = tab.AVALIACAO.map(estilo_nota)
estilizado = visual.style.apply(lambda col: cores.tolist(), subset=['Nota (1–4)'])
st.caption(f'{numero(len(tab))} fornecedor(es) encontrado(s) • Selecione uma linha para consultar a ficha.')
import hashlib
assinatura = hashlib.sha256('|'.join(tab.CDG_FORNECEDOR.astype(str)).encode()).hexdigest()[:16]
evento = st.dataframe(estilizado,hide_index=True,use_container_width=True,height=min(570,38+35*max(1,len(visual))),column_config={'Razão social':st.column_config.TextColumn('Razão social',width='large')},on_select='rerun',selection_mode='single-row',key=f"lista_{assinatura}_{st.session_state.get('geracao_tabela',0)}")
# Exportação mantém os campos complementares, sem dados de contato.
extras = ['NOME_FANTASIA','CPF_CNPJ','CIDADE','MUNICIPIO','CATEGORIAS_FORNECEDOR','OFS_MATERIAL','OFS_SERVICO','OFS_NAO_CLASSIFICADAS','DATA_CADASTRO','OBRAS_AVALIADORAS','FAIXA_AV']
exportar(tab[[c for c in campos+extras if c in tab]].rename(columns=rotulos),'consulta_fornecedores.xlsx')
st.divider()
st.subheader('Ficha do fornecedor')
linhas = evento.selection.rows
if tab.empty:
    st.info('Nenhum fornecedor encontrado.')
else:
    ids = tab.CDG_FORNECEDOR.tolist()
    nomes = tab.set_index('CDG_FORNECEDOR').RAZAO_SOCIAL.to_dict()
    if linhas and linhas[0] < len(tab): escolhido = ids[linhas[0]]
    elif len(ids)==1: escolhido=ids[0]
    else:
        escolhido=st.selectbox('Fornecedor',ids,index=None,placeholder='Selecione um fornecedor',format_func=lambda x:f'{nomes[x]} ({str(x).lstrip("0")})',key=f'ficha_{assinatura}_{st.session_state.get("geracao_tabela",0)}')
    if escolhido is None:
        resumo = validas[validas.CDG_FORNECEDOR.isin(ids)]
        a,b,c=st.columns(3)
        a.metric('Fornecedores avaliados',resumo.CDG_FORNECEDOR.nunique())
        b.metric('Avaliações recebidas',len(resumo))
        c.metric('Nota média das avaliações',fmt_nota(resumo.NOTA.mean()))
        st.info('Selecione um fornecedor na lista ou no campo acima.')
        st.stop()
    registro=tab[tab.CDG_FORNECEDOR.eq(escolhido)].iloc[0]
    st.markdown(f'**{nomes[escolhido]}**')
    with st.expander('Dados cadastrais e histórico de compras', expanded=True):
        a,b,c=st.columns(3)
        def dado(campo):
            v=registro.get(campo)
            return '—' if pd.isna(v) or v=='' else str(v)
        a.write('**Código:** '+str(escolhido).lstrip('0')); a.write('**CPF/CNPJ:** '+dado('CPF_CNPJ'))
        b.write('**Nome fantasia:** '+dado('NOME_FANTASIA')); b.write('**Cidade / UF:** '+dado('CIDADE')+' / '+dado('UF_FORNECEDOR'))
        c.write('**OFs de material:** '+dado('OFS_MATERIAL')); c.write('**OFs de serviço:** '+dado('OFS_SERVICO'))
        st.write('**Categorias:** '+dado('CATEGORIAS_FORNECEDOR'))
    st.subheader('Avaliação do fornecedor')
    ficha=validas[validas.CDG_FORNECEDOR.eq(escolhido)]
    if ficha.empty:
        st.info('Fornecedor sem avaliação válida para os filtros selecionados.')
        st.stop()
    a,b,c=st.columns(3)
    nota = ficha.NOTA.mean()
    with a.container(border=True):
        st.metric('Nota consolidada',fmt_nota(nota)+' / 4')
        st.markdown(f'<span style="color:{cor_nota(nota)}">{faixa(nota)}</span>',unsafe_allow_html=True)
    with b.container(border=True): st.metric('Avaliações',len(ficha))
    with c.container(border=True): st.metric('Obras avaliadoras',ficha.CDG_OBRA.nunique())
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
    estilo = historico.style.map(estilo_nota,subset=[*nomes_criterios,'Nota'])
    historico['Referência'] = historico['Referência'].map(lambda x: str(x)[5:7]+'/'+str(x)[:4] if re.fullmatch(r'\d{4}-\d{2}',str(x)) else str(x))
    hvisual=historico.copy()
    for campo in [*nomes_criterios,'Nota']: hvisual[campo]=hvisual[campo].map(fmt_nota)
    hvisual['Observações']=hvisual['Observações'].fillna('—').replace('', '—')
    st.dataframe(hvisual.style.apply(lambda col: historico[col.name].map(estilo_nota).tolist(),subset=[*nomes_criterios,'Nota']),hide_index=True,use_container_width=True,height=min(400,38+35*max(1,len(historico))))
    st.caption('Nota geral: média das avaliações individuais. Respostas vazias e não aplicáveis não entram na média. Cada avaliação tem o mesmo peso.')
st.divider()
st.caption('Osborne • Suprimentos | Modelo de consulta • Histórico limitado à base extraída.')
