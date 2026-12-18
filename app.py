import io
import html
import re
import zipfile
import hashlib
import tempfile
from pathlib import Path
from urllib.parse import urlparse, unquote, quote

import pandas as pd
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title='Thermo Fisher | URL Tools', page_icon='🌐', layout='wide')
st.markdown('''<style>
.block-container {padding-top:4.5rem;padding-bottom:3rem;max-width:1320px;}
.hero {display:flex;align-items:center;gap:18px;padding:22px 26px;border-radius:20px;background:linear-gradient(120deg,#0b1f33,#0b6b68);color:white;margin-bottom:12px;box-shadow:0 8px 24px #0b1f3315;}
.hero-mark svg {width:28px;height:28px;}.hero-mark {width:52px;height:52px;border-radius:14px;background:#ffffff19;display:grid;place-items:center;font-size:28px;flex:none;}
.hero h1 {font-size:1.65rem;line-height:1.25;margin:0;padding:0;color:white;}.hero p {opacity:.84;margin:5px 0 0;font-size:.92rem;}.hero-edition {margin-left:auto;white-space:nowrap;font-size:.78rem;opacity:.85;}
[data-testid="stTabs"] [role="tablist"] {display:flex;gap:10px;align-items:stretch;margin:10px 0 16px;}
[data-testid="stTabs"] [role="tab"] {flex:1 1 0;justify-content:center;min-height:58px;border:1px solid #8799a333;border-radius:12px;padding:10px 12px;white-space:normal;}
[data-testid="stTabs"] [role="tab"][aria-selected="true"] {background:#0b6b6815;border-color:#0b6b68;color:inherit;font-weight:650;}
[data-testid="stTabs"] [data-baseweb="tab-highlight"], [data-testid="stTabs"] [data-baseweb="tab-border"], [data-testid="stTabs"] [data-testid="stTabHighlight"], [data-testid="stTabs"] [data-testid="stTabBorder"] {display:none!important;}
[data-testid="stTabs"] [role="tablist"] {border-bottom:0!important;}
[data-testid="stTabs"] [role="tab"] {box-shadow:none!important;}
[data-testid="stTabs"] [role="tab"]:focus-visible {outline:2px solid #0b8b80;outline-offset:2px;}
[data-testid="stButton"] button[kind="primary"], [data-testid="stDownloadButton"] button[kind="primary"] {background:#0b6b68;border-color:#0b6b68;color:white;}
[data-testid="stButton"] button[kind="primary"]:hover, [data-testid="stDownloadButton"] button[kind="primary"]:hover {background:#095955;border-color:#095955;}
[data-testid="stButton"] button[kind="primary"]:disabled, [data-testid="stDownloadButton"] button[kind="primary"]:disabled {opacity:.5;}
.ws-heading {display:flex;align-items:center;gap:10px;margin:6px 0 4px;}.ws-heading svg {width:25px;height:25px;color:#0b8b80;flex:none;}.ws-heading h2 {font-size:1.55rem;line-height:1.3;margin:0;padding:0;}.ws-download {text-align:center;min-height:104px;padding:10px 4px 2px;}.ws-download svg {width:26px;height:26px;color:#0b8b80;}.ws-download strong {display:block;margin:6px 0 3px;}.ws-download small {display:block;opacity:.72;}.ws-empty {display:flex;align-items:center;gap:12px;padding:15px;border:1px solid #8799a333;border-radius:14px;}.ws-empty svg {width:22px;height:22px;color:#0b8b80;flex:none;}.ws-empty small {display:block;opacity:.72;margin-top:3px;}

[data-testid="stMetric"] {background:#8799a30b;border:1px solid #8799a333;padding:14px 18px;border-radius:14px;}
.ws-metrics {display:grid;grid-template-columns:repeat(var(--cols,3),minmax(0,1fr));gap:12px;margin:6px 0 12px;}
.ws-stat {background:#8799a30b;border:1px solid #8799a333;border-radius:14px;padding:15px 18px;min-width:0;}
.ws-stat-label {display:flex;align-items:center;gap:8px;font-size:.82rem;opacity:.82;}.ws-stat-label svg {width:16px;height:16px;flex:none;}.ws-stat-value {font-size:1.75rem;font-weight:650;line-height:1.25;margin-top:9px;overflow-wrap:anywhere;font-variant-numeric:tabular-nums;}
.ws-stat-value.small {font-size:1.15rem;line-height:1.8;}.ws-source {display:flex;align-items:center;gap:10px;padding:11px 15px;border:1px solid #8799a333;border-radius:12px;margin:0 0 10px;overflow-wrap:anywhere;}.ws-source svg {width:19px;height:19px;flex:none;color:#0b8b80;}.ws-source small {display:block;opacity:.7;}.ws-center {text-align:center;}.ws-center h3 {font-size:1.12rem;margin:0;padding:0;}.ws-center p {font-size:.82rem;opacity:.72;margin:4px 0 0;}
[class*="st-key-aem_selector_"] [data-testid="stButton"] button {width:100%;height:142px;min-height:142px;border-radius:13px;display:flex;align-items:center;justify-content:center;padding:10px 5px;}
[class*="st-key-aem_selector_"] [data-testid="stButton"] button [data-testid="stMarkdownContainer"] {display:flex;flex-direction:column;align-items:center;justify-content:center;width:100%;}
[class*="st-key-aem_selector_"] [data-testid="stButton"] button p {text-align:center;line-height:1.25;font-size:.86rem;min-height:20px;margin:4px 0;}
[class*="st-key-aem_selector_"] [data-testid="stButton"] button[kind="primary"] {background:#0b6b6818;border:1px solid #0b6b6888;color:inherit;}
[class*="st-key-aem_selector_"] [data-testid="stButton"] button[kind="primary"]:hover {background:#0b6b682b;}
[class*="st-key-aem_selector_"] [data-testid="stButton"] button[kind="secondary"] {border:1px solid #8799a34d;}
[class*="st-key-aem_selector_"] [data-testid="stButton"] button p:first-child {font-size:1.35rem;color:#0b8b80;}
[class*="st-key-aem_selector_"] [data-testid="stButton"] button p:nth-child(2) {min-height:34px;display:flex;align-items:center;justify-content:center;}
[class*="st-key-aem_selector_"] [data-testid="stButton"] button p:last-child {font-size:.78rem;opacity:.85;}
[data-testid="stCodeBlock"] pre {white-space:pre-wrap!important;overflow-wrap:anywhere;}
@media(max-width:720px){.hero{padding:16px;}.hero h1{font-size:1.2rem;}.hero-edition{display:none;}.ws-metrics{gap:6px;}.ws-stat{padding:10px;}.ws-stat-value{font-size:1.35rem;}.ws-stat-value.small{font-size:.9rem;}}
</style><div class="hero"><div class="hero-mark"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7"><circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3a14 14 0 0 1 0 18 14 14 0 0 1 0-18Z"/></svg></div><div><h1>Thermo Fisher | URL Tools</h1><p>Web Localization Workspace</p></div><div class="hero-edition">2027 · Workspace Edition</div></div>''', unsafe_allow_html=True)

AUTHOR = 'https://author-prod-use1.aemprod.thermofisher.net'
LOCALES = {
    'de-DE': {'flag':'🇩🇪','label':'German / Germany','root':'europe','local':'de-de','regional':'en-de'},
    'es-ES': {'flag':'🇪🇸','label':'Spanish / Spain','root':'europe','local':'es-es','regional':'en-es'},
    'fr-FR': {'flag':'🇫🇷','label':'French / France','root':'europe','local':'fr-fr','regional':'en-fr'},
    'ja-JP': {'flag':'🇯🇵','label':'Japanese / Japan','root':'japan','local':'ja-jp','regional':'en-jp'},
    'ko-KR': {'flag':'🇰🇷','label':'Korean / Korea','root':'ipac','local':'ko-kr','regional':'en-kr'},
    'zh-CN': {'flag':'🇨🇳','label':'Chinese / Mainland China','root':'greater-china','local':'zh-cn','regional':'en-cn'},
    'pt-BR': {'flag':'🇧🇷','label':'Portuguese / Brazil','root':'latin-america','local':'pt-br','regional':'en-br'},
    'zh-TW': {'flag':'🇹🇼','label':'Traditional Chinese / Taiwan','root':'ipac','local':'zh-tw','regional':'en-tw'},
    'es-LATAM': {'flag':'🌎','label':'Spanish / Latin America','special':True},
}
LATAM = {
    'Argentina': {'flag':'🇦🇷','local':'es-ar','regional':'en-ar'},
    'Chile': {'flag':'🇨🇱','local':'es-cl','regional':'en-cl'},
    'Mexico': {'flag':'🇲🇽','local':'es-mx','regional':'en-mx'},
}
LANGUAGE_MAP = {lang: f"/content/lifetech/{cfg['root']}/{cfg['regional']}" for lang,cfg in LOCALES.items() if not cfg.get('special')}
LANGUAGE_MAP['es-LATAM'] = '/content/lifetech/latin-america/en-mx'

# URL Converter: original multi-sheet workflow.
def get_default_project_code():
    return 'GTS2700XX'


def detect_header_marketing(df):
    for i, row in df.iterrows():
        cells = [str(cell).lower() if pd.notna(cell) else '' for cell in row]
        if any('page title' in cell for cell in cells) and any('url' in cell for cell in cells):
            return i
    return detect_header_language(df)


def normalize_lang_column(colname):
    text = str(colname).strip()
    for lang in LANGUAGE_MAP:
        if re.match(re.escape(lang) + r'(?![A-Za-z0-9-])', text, re.I):
            return lang
    return None


def detect_header_language(df):
    for i, row in df.iterrows():
        if any(normalize_lang_column(c) for c in row if pd.notna(c)):
            return i
    return 0


def make_excel_buffer(df):
    buf=io.BytesIO()
    with pd.ExcelWriter(buf,engine='openpyxl') as writer:
        df.to_excel(writer,index=False)
    return buf.getvalue()


def make_product_excel_buffer(df_ids):
    buf=io.BytesIO()
    with pd.ExcelWriter(buf,engine='openpyxl') as writer:
        ids=df_ids.copy()
        ids.columns=['ERP']
        ids.to_excel(writer,index=False,startrow=1,header=False,sheet_name='Sheet1')
        ws=writer.sheets['Sheet1']
        ws['A1']='ERP'
        for cell in ws['A']:
            if cell.value is not None:
                cell.value = str(cell.value)
                cell.data_type = 's'
            cell.number_format='@'
            cell.alignment=Alignment(horizontal='left')
        ws.column_dimensions[get_column_letter(1)].width=20
    return buf.getvalue()


def process_all_sheets(file, with_stats=False):
    xls=pd.ExcelFile(file)
    marketing_records=[]
    product_records=[]
    recognized = []
    for idx,sheet in enumerate(xls.sheet_names):
        preview=pd.read_excel(xls,sheet_name=sheet,header=None)
        header_row=detect_header_marketing(preview) if idx==0 else detect_header_language(preview)
        df=pd.read_excel(xls,sheet_name=sheet,header=header_row)
        df.columns=[str(c).strip().replace('\n',' ') for c in df.columns]
        lang_cols={col:normalize_lang_column(col) for col in df.columns if normalize_lang_column(col) in LANGUAGE_MAP}
        if not lang_cols:
            continue
        recognized.append(sheet)
        for _,row in df.iterrows():
            cells=list(row)
            pid=None
            for cell in cells:
                if isinstance(cell,str):
                    m=re.search(r'A\d{3,12}',cell)
                    if m:
                        pid=m.group(0)
                        break
                    if '/product/' in cell:
                        seg=cell.split('/product/',1)[1]
                        pid=re.split(r'[/\?#]',seg)[0]
                        break
            murl=next((c for c in cells if isinstance(c,str) and '/home/' in urlparse(c).path),None)
            if pid:
                for col,lang in lang_cols.items():
                    val=row.get(col)
                    if pd.notna(val) and str(val).strip().lower() in ['x','yes','✓','✔']:
                        product_records.append({'Product ID':pid,'Language':lang})
            elif murl:
                try:
                    path=urlparse(murl.strip()).path.rstrip("/")
                    cleaned='/home/'+re.sub(r'.*?/home/','',path)
                    cleaned=re.sub(r'\.html/*$', '', cleaned, flags=re.IGNORECASE)
                except (ValueError,TypeError):
                    continue
                for col,lang in lang_cols.items():
                    val=row.get(col)
                    if pd.notna(val) and str(val).strip().lower() in ['x','yes','✓','✔']:
                        marketing_records.append({'Original URL':murl,'Language':lang,'Localized Path':LANGUAGE_MAP[lang]+cleaned})
    # Remove exact duplicates while preserving different languages.
    df_marketing = pd.DataFrame(marketing_records).drop_duplicates().reset_index(drop=True)
    df_product = pd.DataFrame(product_records).drop_duplicates().reset_index(drop=True)
    xls.close()
    stats = {'duplicates': len(marketing_records) + len(product_records) - len(df_marketing) - len(df_product), 'recognized': recognized}
    return (df_marketing, df_product, stats) if with_stats else (df_marketing, df_product)


WORKSPACE_ICONS = {
    'mail': '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="m3 7 9 6 9-6"/>',
    'files': '<rect x="8" y="7" width="12" height="14" rx="2"/><path d="M16 7V5a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v12"/>',
    'globe': '<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3a14 14 0 0 1 0 18 14 14 0 0 1 0-18Z"/>',
    'link': '<path d="M10 13a4 4 0 0 0 6 0l4-4a4 4 0 0 0-6-6l-2 2M14 11a4 4 0 0 0-6 0l-4 4a4 4 0 0 0 6 6l2-2"/>',
    'hash': '<path d="M5 9h14M4 15h14M10 3L6 21M18 3l-4 18"/>',
    'package': '<path d="m3 7 9-5 9 5v10l-9 5-9-5ZM3 7l9 5 9-5M12 12v10M7.5 4.5l9 5"/>',
    'languages': '<path d="M3 5h12M9 3v2M5 8c2 4 5 7 9 9M13 5c-1 6-5 10-10 13M14 21l4-10 4 10M15 18h6"/>',
    'check': '<rect x="4" y="3" width="16" height="18" rx="2"/><path d="m8 12 3 3 5-6"/>',
    'tag': '<path d="M3 3h8l10 10-8 8L3 11Z"/><circle cx="7.5" cy="7.5" r="1"/>',
    'folder': '<path d="M3 7V5a2 2 0 0 1 2-2h5l2 3h7a2 2 0 0 1 2 2v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2Z"/>',
    'download': '<path d="M12 3v12m-5-5 5 5 5-5M4 16v4h16v-4"/>',
    'copy': '<rect x="8" y="8" width="12" height="12" rx="2"/><path d="M16 8V6a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h2"/>',
}


def workspace_icon(name):
    return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">'+WORKSPACE_ICONS[name]+'</svg>'


def metric_cards(items):
    cards = []
    for label, value, icon in items:
        value = str(value)
        small = ' small' if len(value) > 7 else ''
        cards.append(f'<div class="ws-stat"><div class="ws-stat-label">{workspace_icon(icon)}{html.escape(label)}</div><div class="ws-stat-value{small}">{html.escape(value)}</div></div>')
    st.markdown(f'<div class="ws-metrics" style="--cols:{len(items)}">'+''.join(cards)+'</div>', unsafe_allow_html=True)


def upload_key(name):
    return widget_key(name) + '_' + str(st.session_state.get(name + '_generation', 0))


def clear_upload(name):
    st.session_state[name + '_generation'] = st.session_state.get(name + '_generation', 0) + 1
    if name == 'converter_upload':
        for key in ('_project_cache', 'shared_languages', 'shared_marketing', 'shared_product', 'naming_result', 'naming_result_signature'):
            st.session_state.pop(key, None)


def project_data(uploaded):
    if uploaded is None:
        return None
    data = uploaded.getvalue()
    digest = hashlib.sha256(b"tab1-url-normalization-v3\0" + data).hexdigest()
    cached = st.session_state.get('_project_cache')
    if cached and cached[0] == digest:
        return cached[1]
    try:
        marketing, product, stats = process_all_sheets(io.BytesIO(data), with_stats=True)
        if not stats['recognized']:
            raise ValueError('No supported language headers found. Check the request form template.')
        langs = sorted(set(marketing.get('Language', pd.Series(dtype=str)).tolist() + product.get('Language', pd.Series(dtype=str)).tolist()))
        result = {'marketing': marketing, 'product': product, 'stats': stats, 'languages': langs, 'error': None}
    except Exception as exc:
        result = {'error': str(exc)}
    st.session_state['_project_cache'] = (digest, result)
    return result


def render_project_overview():
    uploaded = st.session_state.get(upload_key('converter_upload'))
    data = project_data(uploaded)
    if uploaded is None:
        st.markdown('<div class="ws-source">'+workspace_icon('files')+'<div><b>Current project</b><small>Upload a request workbook in URL Converter to share it across the workspace.</small></div></div>', unsafe_allow_html=True)
        return
    if data['error']:
        st.warning('Current project workbook could not be processed. See URL Converter for details.')
        return
    gts = str(st.session_state.get(widget_key('converter_gts')) or get_default_project_code()).strip() or get_default_project_code()
    st.markdown('<div class="ws-source">'+workspace_icon('check')+'<div><b>Current project · '+html.escape(uploaded.name)+'</b><small>Workbook available across all three tools</small></div></div>', unsafe_allow_html=True)
    m,p = data['marketing'],data['product']
    metric_cards([('GTS ID',gts,'hash'),('Marketing pages',m['Original URL'].nunique() if not m.empty else 0,'files'),('Product IDs',p['Product ID'].nunique() if not p.empty else 0,'package'),('Languages',len(data['languages']),'languages')])
    st.caption('Detected languages: '+(' · '.join(LOCALES[l]['flag']+' '+l for l in data['languages']) or 'None'))


def zip_outputs(files):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
        for name, content in files.items():
            safe_name = '/'.join(part.replace('\\', '_').replace(':', '_') for part in name.split('/') if part not in ('', '.', '..'))
            zf.writestr(safe_name, content)
    return buf.getvalue()


def section_heading(label, icon, caption):
    st.markdown('<div class="ws-heading">'+workspace_icon(icon)+'<h2>'+html.escape(label)+'</h2></div>',unsafe_allow_html=True)
    st.caption(caption)


def empty_card(label, detail, icon):
    st.markdown('<div class="ws-empty">'+workspace_icon(icon)+'<div><b>'+html.escape(label)+'</b><small>'+html.escape(detail)+'</small></div></div>',unsafe_allow_html=True)


def build_marketing_groups(df):
    groups = []
    if df.empty:
        return groups
    for lang, entries in df.groupby('Language', sort=True):
        cfg = LOCALES[lang]
        groups.append({'id':lang,'name':COUNTRY_NAMES.get(lang,'Latin America'),
                       'flag':cfg['flag'],'locale':lang,
                       'regional':LANGUAGE_MAP[lang].rsplit('/',1)[-1],
                       'pages':[{'title':fallback_page_title(row['Original URL']),
                                 'urls':{'Original URL':row['Original URL'],'Localized path':row['Localized Path']}}
                                for _,row in entries.iterrows()]})
    return groups


def render_url_converter():
    section_heading('URL Converter','link','Extract Marketing URLs and Product Inclusion Lists from all worksheets.')
    with st.container(border=True):
        a,b = st.columns(2)
        with a:
            project_code = st.text_input('GTS ID', value=get_default_project_code(), key=widget_key('converter_gts')).strip() or get_default_project_code()
        with b:
            uploaded = st.file_uploader('Request workbook', type=['xlsx'], key=upload_key('converter_upload'), help='Remove the file using its × icon to clear the shared workbook.')
    st.session_state['shared_gts'] = project_code
    for key in ('shared_languages','shared_marketing','shared_product'):
        st.session_state.pop(key, None)
    if uploaded is None:
        st.info('Upload an .xlsx request workbook to begin.')
        return {}
    data = project_data(uploaded)
    if data['error']:
        st.error('Could not process workbook: '+data['error'])
        return {}
    df_marketing,df_product = data['marketing'],data['product']
    st.session_state['shared_languages'] = data['languages']
    st.session_state['shared_marketing'] = not df_marketing.empty
    st.session_state['shared_product'] = not df_product.empty
    metric_cards([('Marketing URLs',len(df_marketing),'link'),('Product entries',len(df_product),'package'),('Duplicates removed',data['stats']['duplicates'],'copy')])
    buffers_all = {}
    if not df_marketing.empty:
        df_marketing = df_marketing.sort_values(['Language','Original URL']).reset_index(drop=True)
        with st.expander(f'Marketing URLs · {len(df_marketing)} localized URLs', expanded=True):
            groups = build_marketing_groups(df_marketing)
            render_aem_dashboard(groups, ('Original URL','Localized path'), hashlib.sha256(uploaded.getvalue()).hexdigest(), mode='marketing')
            name=f'{project_code} - Converted URLs.xlsx'
            content=make_excel_buffer(df_marketing)
            st.download_button(':material/download: Download Converted URLs',content,file_name=name,mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key='converter_marketing',use_container_width=True)
            buffers_all[name]=content
    else:
        empty_card('Marketing URLs','No marketing URLs found in this workbook.','link')
    if not df_product.empty:
        with st.container(border=True):
            st.markdown('#### :material/inventory_2: Product Inclusion Lists')
            for lang in sorted(df_product['Language'].unique()):
                df_lang=df_product[df_product['Language']==lang][['Product ID']]
                with st.expander(f"{LOCALES[lang]['flag']} {COUNTRY_NAMES.get(lang,'Latin America')} · {lang} · {len(df_lang)} ERP IDs"):
                    q=st.text_input('Search ERP IDs',key=widget_key('product_search_'+lang))
                    view=df_lang[df_lang['Product ID'].astype(str).str.contains(q,case=False,regex=False)] if q else df_lang
                    st.dataframe(view,use_container_width=True,hide_index=True,height=min(380, max(75, 36*(len(view)+1))))
                    content=make_product_excel_buffer(df_lang)
                    name=f'Product Inclusion List_{project_code}_{lang}.xlsx'
                    st.download_button(':material/download: Download Inclusion List',content,file_name=name,mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key=f'converter_product_{lang}',use_container_width=True)
                    buffers_all[name]=content
    else:
        empty_card('Product Inclusion Lists','No product entries detected.','package')
    return buffers_all

# AEM URLs: multi-sheet translation workflow with a country workspace.
AEM_URL_TYPES = (
    'Original URL', 'Local Author', 'Regional Author',
    'Regional Sites / Rollout', 'Global Author',
)
COUNTRY_NAMES = {
    'de-DE': 'Germany', 'es-ES': 'Spain', 'fr-FR': 'France',
    'ja-JP': 'Japan', 'ko-KR': 'South Korea', 'zh-CN': 'Mainland China',
    'pt-BR': 'Brazil', 'zh-TW': 'Taiwan',
}


def clean_header(v):
    return str(v or '').split('\n')[0].strip()


def page_path(url):
    try:
        parsed = urlparse(str(url).strip())
        if parsed.scheme.lower() not in ('http', 'https') or not parsed.netloc:
            return None
        m = re.search(r'/home/(.+)$', parsed.path.rstrip('/'))
        return 'home/' + m.group(1) if m else None
    except ValueError:
        return None


def fallback_page_title(url):
    path = page_path(url) or ''
    slug = unquote(path.rstrip('/').rsplit('/', 1)[-1])
    slug = re.sub(r'\.html$', '', slug, flags=re.I)
    return re.sub(r'[-_]+', ' ', slug).strip().capitalize() or 'Untitled page'


def urls_for(path, cfg):
    root, local, regional = cfg['root'], cfg['local'], cfg['regional']
    nohtml = path[:-5] if path.endswith('.html') else path
    return {
        'Local Author': f'{AUTHOR}/editor.html/content/lifetech/{root}/{local}/{path}',
        'Regional Author': f'{AUTHOR}/editor.html/content/lifetech/{root}/{regional}/{path}',
        'Regional Sites / Rollout': f'{AUTHOR}/sites.html/content/lifetech/{root}/{regional}/{nohtml}',
        'Global Author': f'{AUTHOR}/editor.html/content/lifetech/global/en/{path}',
    }


def parse(file_bytes):
    wb = load_workbook(io.BytesIO(file_bytes), data_only=False)
    pages = {}
    sources = []
    try:
        for ws in wb:
            header_row = None
            lang_cols = {}
            for r in range(1, min(ws.max_row, 20) + 1):
                lang_cols = {lang: c for c in range(1, ws.max_column + 1)
                             if (lang := normalize_lang_column(clean_header(ws.cell(r, c).value))) in LOCALES}
                if lang_cols:
                    header_row = r
                    break
            if header_row is None:
                continue
            title_col = next((c for c in range(1, ws.max_column + 1)
                              if clean_header(ws.cell(header_row, c).value).lower() == 'page title'), None)
            for r in range(header_row + 1, ws.max_row + 1):
                selected = [lang for lang, c in lang_cols.items()
                            if str(ws.cell(r, c).value or '').strip().lower() in ('x', 'yes', '✓', '✔')]
                if not selected:
                    continue
                title = str(ws.cell(r, title_col).value or '').strip() if title_col else ''
                for c in range(1, ws.max_column + 1):
                    if c in lang_cols.values():
                        continue
                    cell = ws.cell(r, c)
                    original = str(cell.value or '').strip()
                    if not page_path(original) and cell.hyperlink:
                        original = str(cell.hyperlink.target or '').strip()
                    if not page_path(original):
                        continue
                    if ws.title not in sources:
                        sources.append(ws.title)
                    if original not in pages:
                        pages[original] = [r, title, original, selected.copy()]
                    else:
                        entry = pages[original]
                        if not entry[1] and title:
                            entry[1] = title
                        entry[3] = list(dict.fromkeys(entry[3] + selected))
        rows = [(r, title or fallback_page_title(original), original, selected)
                for r, title, original, selected in pages.values()]
        return ', '.join(sources) or 'None with supported pages', rows
    finally:
        wb.close()


def build_aem_groups(rows, latam_countries):
    """One group per actual destination; shared by the UI and Excel export."""
    groups = {}
    for _, title, original, langs in rows:
        path = page_path(original)
        if not path:
            continue
        for lang in langs:
            if lang == 'es-LATAM':
                destinations = [(f'es-LATAM-{country}', country, LATAM[country]['flag'],
                                 {'root': 'latin-america', **LATAM[country]},
                                 f'es-LATAM — {country}')
                                for country in latam_countries if country in LATAM]
            elif lang in LOCALES:
                cfg = LOCALES[lang]
                destinations = [(lang, COUNTRY_NAMES[lang], cfg['flag'], cfg,
                                 f"{lang} — {cfg['label']}")]
            else:
                continue
            for ident, name, flag, cfg, label in destinations:
                group = groups.setdefault(ident, {
                    'id': ident, 'name': name, 'flag': flag,
                    'locale': cfg['local'] if lang == 'es-LATAM' else lang,
                    'language': lang, 'excel_label': label,
                    'local': cfg['local'], 'regional': cfg['regional'], 'pages': [],
                })
                if not any(p['urls']['Original URL'] == original for p in group['pages']):
                    group['pages'].append({'title': title or fallback_page_title(original),
                                           'urls': {'Original URL': original, **urls_for(path, cfg)}})
    return list(groups.values())


def style_url_sheet(ws, selected_types=AEM_URL_TYPES):
    headers = ['Flag', 'Language', 'Page Title', *selected_types]
    ws.append(headers)
    ws.sheet_view.showGridLines = False
    for cell in ws[1]:
        cell.fill = PatternFill('solid', fgColor='0B1F33')
        cell.font = Font(color='FFFFFF', bold=True)
        cell.alignment = Alignment(vertical='center', wrap_text=True)
    ws.row_dimensions[1].height = 34
    widths = [8, 28, 34] + [58 if t == 'Original URL' else 70 for t in selected_types]
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = 'A2'


def append_url_row(ws, group, page, selected_types):
    ws.append([group['flag'], group['excel_label'], page['title'],
               *[page['urls'][t] for t in selected_types]])
    r = ws.max_row
    thin = Side(style='thin', color='D8E2E8')
    for c in ws[r]:
        c.alignment = Alignment(vertical='top', wrap_text=True)
        c.border = Border(bottom=thin)
    # Titles are workbook data, not Excel formulas.
    ws.cell(r, 3).data_type = 's'
    ws.cell(r, 1).alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
    for col in range(4, 4 + len(selected_types)):
        c = ws.cell(r, col)
        c.font = Font(color='008000', underline='single')
        c.hyperlink = c.value


def make_excel(rows, latam_countries, selected_types=AEM_URL_TYPES):
    selected_types = [t for t in AEM_URL_TYPES if t in selected_types]
    if not selected_types:
        raise ValueError('Select at least one URL type before exporting.')
    groups = build_aem_groups(rows, latam_countries)
    wb = Workbook()
    wb.remove(wb.active)
    # Preserve the existing one-sheet-per-language export, including the combined
    # es-LATAM sheet. The workspace itself has separate country groups.
    for group in groups:
        lang = group['language']
        if lang not in wb.sheetnames:
            ws = wb.create_sheet(lang[:31])
            style_url_sheet(ws, selected_types)
        else:
            ws = wb[lang]
        for page in group['pages']:
            append_url_row(ws, group, page, selected_types)
        ws.auto_filter.ref = ws.dimensions
    info = wb.create_sheet('Locale Map')
    info.sheet_view.showGridLines = False
    info.append(['Language', 'Flag', 'Local root', 'Regional / Rollout root'])
    for lang, cfg in LOCALES.items():
        if lang == 'es-LATAM':
            continue
        info.append([lang, cfg['flag'], f"/content/lifetech/{cfg['root']}/{cfg['local']}", f"/content/lifetech/{cfg['root']}/{cfg['regional']}"])
    for country, x in LATAM.items():
        info.append([f'es-LATAM — {country}', x['flag'], f"/content/lifetech/latin-america/{x['local']}", f"/content/lifetech/latin-america/{x['regional']}"])
    for c in info[1]:
        c.fill = PatternFill('solid', fgColor='0B6B68')
        c.font = Font(color='FFFFFF', bold=True)
    for col, w in enumerate([24, 10, 52, 52], 1):
        info.column_dimensions[get_column_letter(col)].width = w
    for row in info.iter_rows():
        for c in row:
            c.alignment = Alignment(vertical='top', wrap_text=True)
    info.freeze_panes = 'A2'
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# The frontend is embedded below so replacing app.py is sufficient. It is served
# locally as a Streamlit component (no CDN, JavaScript package or network needed).
AEM_DASHBOARD_HTML = r'''<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{color-scheme:light;--bg:#fff;--surface:#f5f7f8;--text:#172b3a;--muted:#61727e;--line:#dce3e8;--accent:#0b6b68;--hover:#e9f4f2;--success:#167347;font-family:system-ui,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;font-size:14px}
*{box-sizing:border-box}body{margin:0;padding:2px 2px 8px;background:transparent;color:var(--text)}button,input,select{font:inherit;color:inherit}button,a,input,select{ -webkit-tap-highlight-color:transparent}button{cursor:pointer}button:disabled{cursor:default;opacity:.45}a{color:inherit;text-decoration:none}button:focus-visible,a:focus-visible,input:focus-visible,select:focus-visible{outline:2px solid var(--accent);outline-offset:2px}svg{width:16px;height:16px;flex:none;vertical-align:middle} .toolbar{display:flex;align-items:center;gap:12px;margin:4px 0 14px;flex-wrap:wrap}.search{display:flex;align-items:center;gap:9px;flex:1;min-width:200px;background:var(--bg);border:1px solid var(--line);border-radius:10px;padding:0 12px;color:var(--muted)}.search input{border:0;background:transparent;min-width:0;width:100%;height:42px;outline:none;color:var(--text)}.search:focus-within{border-color:var(--accent)}.search input:focus-visible{outline:none}.page-size{display:flex;align-items:center;gap:8px;color:var(--muted);white-space:nowrap}.page-size select{background:var(--bg);border:1px solid var(--line);border-radius:8px;padding:8px}.legend{display:flex;align-items:center;gap:18px;font-size:12px;color:var(--muted);margin:0 0 13px}.legend span{display:flex;align-items:center;gap:6px}.country{border:1px solid var(--line);border-radius:15px;background:var(--bg);margin-bottom:12px;overflow:hidden}.country-head{display:flex;align-items:center;gap:12px;width:100%;border:0;background:transparent;text-align:left;padding:15px 18px}.country-head:hover{background:var(--surface)}.flag{font-size:25px;line-height:1}.country-name{font-size:16px;font-weight:650;line-height:1.4}.country-meta{font-size:12px;color:var(--muted);margin-top:2px}.head-text{flex:1;min-width:0}.chevron{color:var(--muted);transition:transform .15s}.country-head[aria-expanded=true] .chevron{transform:rotate(180deg)}.country-body{padding:0 18px 14px;border-top:1px solid var(--line)}.page{padding:17px 0;border-bottom:1px solid var(--line)}.page:last-child{border-bottom:0}.page-title{display:flex;align-items:baseline;gap:9px;font-size:15px;font-weight:650;line-height:1.4;margin-bottom:11px;overflow-wrap:anywhere}.number{font-size:11px;color:var(--muted);font-variant-numeric:tabular-nums;font-weight:500;min-width:20px}.aem-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:9px}.split{display:flex;align-items:stretch;min-width:0;min-height:64px;border:1px solid var(--line);border-radius:11px;overflow:hidden;background:var(--bg)}.split.original{background:var(--surface);margin-bottom:9px;min-height:60px}.split.original:last-child{margin-bottom:0}.split a{display:flex;align-items:center;gap:8px;flex:1;min-width:0;padding:10px 12px;line-height:1.25}.split a:hover,.split .copy:hover{background:var(--hover)}.split a:focus-visible,.split button:focus-visible{outline-offset:-3px}.split .label{display:flex;flex:1;min-width:0;flex-direction:column;gap:4px}.label strong{font-weight:600;font-size:13px;overflow-wrap:anywhere}.label small{font-size:12px;color:var(--muted);font-weight:500}.split .open-icon{color:var(--muted);width:14px;height:14px}.split .copy{display:flex;align-items:center;justify-content:center;align-self:stretch;flex:none;width:42px;border:0;border-left:1px solid var(--line);background:transparent;color:var(--muted)}.split .copy.copied{color:var(--success);background:var(--hover)}.original .label strong{font-size:14px}.original .copy{width:48px}.original .globe{width:20px;height:20px;color:var(--accent)}.pagination{display:flex;justify-content:space-between;align-items:center;gap:10px;padding-top:12px;border-top:1px solid var(--line);color:var(--muted);font-size:12px}.pager{display:flex;gap:7px;align-items:center}.pager button,.manual-close{border:1px solid var(--line);background:var(--bg);border-radius:8px;padding:7px 10px}.pager button:not(:disabled):hover,.manual-close:hover{background:var(--hover)}.empty{border:1px dashed var(--line);border-radius:10px;padding:18px;text-align:center;color:var(--muted)}.feedback{font-size:12px;color:var(--success);min-height:16px;margin:4px 0}.manual{padding:12px;background:var(--surface);border:1px solid var(--line);border-radius:10px;margin:10px 0}.manual input{width:100%;padding:8px;margin:8px 0;border:1px solid var(--line);border-radius:6px;background:var(--bg)}[hidden]{display:none!important}
@media(max-width:1000px){.aem-grid{grid-template-columns:repeat(2,minmax(0,1fr))}}@media(max-width:480px){.aem-grid{grid-template-columns:1fr}.country-head{padding:12px}.country-body{padding:0 12px 12px}.toolbar{gap:8px}.search{min-width:100%}.pagination{flex-wrap:wrap}}

.marketing-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:9px}.marketing-grid .original{margin-bottom:0;background:var(--bg);min-height:64px}.split .copy-only{display:flex;align-items:center;gap:8px;flex:1;min-width:0;padding:10px 12px}.copy-only svg{color:var(--accent)}.name-card{border:1px solid var(--line);border-radius:14px;background:var(--bg);margin-bottom:10px;overflow:hidden}.name-card.preview{background:var(--hover);border-color:var(--accent)}.name-card .country-head{cursor:default}.name-value{display:flex;align-items:center;gap:10px;padding:12px 16px;border-top:1px solid var(--line)}.name-value span{flex:1;min-width:0;overflow-wrap:anywhere;font-size:14px;font-weight:550}.name-value small{flex:none;min-width:42px;font-size:11px}.name-value button{width:38px;height:38px;flex:none;border:1px solid var(--line);border-radius:9px;background:var(--bg);color:var(--muted)}.name-value button:hover,.name-value button.copied{background:var(--hover);color:var(--success)}.feedback:empty{min-height:0;margin:0}.name-value .flag{flex:none;font-size:20px}.name-card .country-head[aria-expanded]{cursor:pointer}.name-card .country-head[aria-expanded=true] .chevron{transform:rotate(180deg)}
@media(max-width:550px){.marketing-grid{grid-template-columns:1fr}}

.name-card .name-value.specialist{margin:0 16px 16px 16px;padding:12px 14px;border:1px solid var(--line);border-radius:11px;background:var(--surface);gap:12px}.specialist .specialist-avatar{display:grid;place-items:center;flex:0 0 40px;height:40px;border-radius:50%;background:var(--hover);color:var(--accent)}.specialist-avatar svg{width:22px;height:22px}.specialist-details{display:flex;flex:1;min-width:0;flex-direction:column;align-items:flex-start;gap:4px}.specialist-details strong{font-size:14px;line-height:1.4}.specialist-details small{min-width:0;overflow-wrap:anywhere;max-width:100%;font-size:12px}.name-value.email-layout{align-items:flex-start;padding:16px}.email-paper{flex:1;min-width:0;background:var(--surface);border-radius:10px;padding:20px;font-size:14px;line-height:1.55;overflow-wrap:anywhere}.email-paper p{margin:0 0 16px}.email-paper p:last-child{margin:16px 0 0}.email-fields{display:grid;grid-template-columns:90px minmax(0,1fr);gap:4px 12px}.email-layout button{margin-top:0}.mail-actions{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px;margin:12px 0}.mail-actions a{display:flex;justify-content:center;align-items:center;gap:8px;border:1px solid var(--line);border-radius:10px;padding:12px;background:var(--bg);font-weight:600}.mail-actions a:hover{background:var(--hover)}@media(max-width:500px){.email-fields{grid-template-columns:1fr;gap:4px}.email-paper{padding:12px}.mail-actions{grid-template-columns:1fr}}

.name-value.aem-primary{padding:18px 16px;gap:16px}.aem-primary .locale-mark{display:flex;flex:0 0 64px;flex-direction:column;align-items:center;gap:5px}.aem-primary .locale-mark .flag{font-size:36px;line-height:1.15}.aem-primary .locale-mark small{min-width:0;text-align:center;font-size:12px}.aem-primary .aem-value{flex:1;min-width:0;font-size:17px;font-weight:700;line-height:1.45;overflow-wrap:anywhere}.name-card .name-value.specialist{padding-right:12px}.name-value.aem-primary{padding-right:29px}.name-value.aem-primary button,.name-value.specialist button{width:40px;height:40px}.mail-actions{display:flex;justify-content:center}.mail-actions a{width:min(100%,420px);background:var(--accent);color:white;border-color:var(--accent)}.mail-actions a:hover{background:#085653}@media(max-width:500px){.aem-primary .locale-mark{flex-basis:46px}.aem-primary .locale-mark .flag{font-size:29px}.aem-primary .aem-value{font-size:15px}.name-value.aem-primary{gap:9px}}
.name-card .aem-pair{display:grid;grid-template-columns:minmax(0,1fr) 40px;gap:12px 14px;align-items:center;padding:16px;border-top:1px solid var(--line)}.name-card .aem-pair .name-value.aem-primary{padding:0;border:0;min-width:0}.name-card .aem-pair .name-value.specialist{margin:0;padding:12px 14px;min-width:0}.aem-pair>.copy{width:40px;height:40px;justify-self:center;align-self:center;border:1px solid var(--line);border-radius:9px;background:var(--bg);color:var(--muted)}.aem-pair>.copy:hover,.aem-pair>.copy.copied{background:var(--hover);color:var(--success)}
</style></head><body>
<div id="workspace"><div class="toolbar"><label class="search"><span id="search-icon"></span><input id="search" type="search" placeholder="Search page titles or URLs…" aria-label="Search page titles or URLs"></label><label class="page-size">Pages per country <select id="page-size"><option>10</option><option>25</option><option>50</option></select></label></div><div class="legend"><span id="open-legend"></span><span id="copy-legend"></span></div><div id="manual" class="manual" hidden><div>Clipboard access is blocked. Copy the selected text manually.</div><textarea id="manual-url" readonly aria-label="Text to copy" rows="5" style="width:100%;margin:8px 0"></textarea><button class="manual-close" id="manual-close">Close</button></div><div id="groups"></div><div class="feedback" id="feedback" role="status" aria-live="polite"></div></div>
<script>
'use strict';
const $=id=>document.getElementById(id);
const icons={open:'<path d="M13 5h6v6M19 5l-9 9"/><path d="M19 13v5a1 1 0 0 1-1 1H6a1 1 0 0 1-1-1V6a1 1 0 0 1 1-1h5"/>',copy:'<rect x="8" y="8" width="12" height="12" rx="2"/><path d="M16 8V6a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h2"/>',check:'<path d="m5 12 4 4L19 6"/>',globe:'<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3a14 14 0 0 1 0 18 14 14 0 0 1 0-18Z"/>',chevron:'<path d="m6 9 6 6 6-6"/>',search:'<circle cx="10.5" cy="10.5" r="6.5"/><path d="m16 16 4 4"/>'};
Object.assign(icons,{files:'<rect x="8" y="7" width="12" height="14" rx="2"/><path d="M16 7V5a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v12"/>',link:'<path d="M10 13a4 4 0 0 0 6 0l4-4a4 4 0 0 0-6-6l-2 2M14 11a4 4 0 0 0-6 0l-4 4a4 4 0 0 0 6 6l2-2"/>',pen:'<path d="M13 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-5M13 3v5h5M10 16l1-4 7-7 3 3-7 7-4 1Z"/>',languages:'<path d="M3 5h12M9 3v2M5 8c2 4 5 7 9 9M13 5c-1 6-5 10-10 13M14 21l4-10 4 10M16 17h4"/>',network:'<rect x="9" y="3" width="6" height="5" rx="1"/><rect x="3" y="16" width="6" height="5" rx="1"/><rect x="15" y="16" width="6" height="5" rx="1"/><path d="M12 8v4M6 16v-4h12v4"/>',earth:'<circle cx="12" cy="12" r="9"/><path d="m4 8 5 1 2 4-2 3 2 5M14 3l-2 5 5 2 3 4"/>',circle:'<circle cx="12" cy="12" r="9"/>',checked:'<circle cx="12" cy="12" r="9" fill="currentColor"/><path d="m8 12 3 3 5-6" stroke="var(--bg)" stroke-width="2"/>',x:'<path d="m6 6 12 12M18 6 6 18"/>',checks:'<path d="m3 12 4 4 9-10m-5 10 3 3 8-10"/>'});
Object.assign(icons,{user:'<circle cx="12" cy="8" r="4"/><path d="M4 21v-2a8 8 0 0 1 16 0v2"/>',mail:'<rect x="3" y="5" width="18" height="14" rx="2"/><path d="m3 7 9 6 9-6"/>'});
const svg=(name,cls='')=>`<svg class="${cls}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${icons[name]}</svg>`;
$('search-icon').innerHTML=svg('search');$('open-legend').innerHTML=svg('open')+' Open page';$('copy-legend').innerHTML=svg('copy')+' Copy URL';
let groups=[],types=[],dataset=null,mode='aem',names=[],expanded=new Set(),positions=new Map(),lastHeight=0,feedbackTimer;
function send(type,extra={}){window.parent.postMessage({isStreamlitMessage:true,type,...extra},'*')}
function resize(){const h=Math.ceil($('workspace').getBoundingClientRect().height+12);if(h!==lastHeight){lastHeight=h;send('streamlit:setFrameHeight',{height:h})}}
new ResizeObserver(resize).observe($('workspace'));
function el(tag,cls,text){const n=document.createElement(tag);if(cls)n.className=cls;if(text!==undefined)n.textContent=text;return n}
function validURL(value){try{const u=new URL(value);return ['http:','https:'].includes(u.protocol)}catch{return false}}
function applyTheme(theme){if(!theme)return;const dark=theme.base==='dark';const vars={'--bg':theme.backgroundColor|| (dark?'#111827':'#fff'),'--surface':theme.secondaryBackgroundColor||(dark?'#202b38':'#f5f7f8'),'--text':theme.textColor||(dark?'#e8eef4':'#172b3a'),'--muted':dark?'#aab8c5':'#61727e','--line':dark?'#394654':'#dce3e8','--accent':dark?'#6dd0c6':'#0b6b68','--hover':dark?'#243d40':'#e9f4f2','--success':dark?'#82d9a8':'#167347'};for(const [k,v] of Object.entries(vars))document.documentElement.style.setProperty(k,v);document.documentElement.style.colorScheme=dark?'dark':'light'}
async function copyURL(value,button){let ok=false;try{if(navigator.clipboard&&navigator.clipboard.writeText){await navigator.clipboard.writeText(value);ok=true}}catch{}if(!ok){const t=el('textarea');t.value=value;t.style.cssText='position:fixed;left:-9999px;top:0';document.body.append(t);t.select();try{ok=document.execCommand('copy')}catch{}t.remove()}
if(ok){button.classList.add('copied');button.innerHTML=svg('check');button.title='Copied';$('feedback').textContent='Copied to clipboard.';clearTimeout(feedbackTimer);feedbackTimer=setTimeout(()=>{$('feedback').textContent=''},1800);setTimeout(()=>{button.classList.remove('copied');button.innerHTML=svg('copy');button.title=button.getAttribute('aria-label')},1400)}else{$('manual').hidden=false;$('manual-url').value=value;$('manual-url').focus();$('manual-url').select();resize()}}
$('manual-close').onclick=()=>{$('manual').hidden=true;resize()};
function split(page,group,type){const value=page.urls[type];if(type==='Localized path'){if(typeof value!=='string'||!value.startsWith('/content/'))return null;const box=el('div','split');const body=el('div','copy-only');const mark=el('span');mark.innerHTML=svg('network');const label=el('span','label');label.append(el('strong','','Localized path'),el('small','','('+group.regional+')'));body.append(mark,label);const b=el('button','copy');b.type='button';b.title='Copy localized path';b.setAttribute('aria-label',b.title);b.innerHTML=svg('copy');b.onclick=()=>copyURL(value,b);box.append(body,b);return box}if(!validURL(value))return null;const original=type==='Original URL';const box=el('div','split'+(original?' original':''));const a=el('a');a.href=value;a.target='_blank';a.rel='noopener noreferrer';a.title='Open '+type+' in a new tab';a.setAttribute('aria-label',a.title);if(original){const g=el('span');g.innerHTML=svg('globe','globe');a.append(g)}const label=el('span','label');label.append(el('strong','',type==='Regional Sites / Rollout'?'Sites / Rollout':type));if(original)label.append(el('small','','View live website'));else if(type==='Local Author'||type==='Regional Author')label.append(el('small','','('+(type==='Local Author'?group.local:group.regional)+')'));a.append(label);const oi=el('span');oi.innerHTML=svg('open','open-icon');a.append(oi);const b=el('button','copy');b.type='button';b.title='Copy '+type+' URL';b.setAttribute('aria-label',b.title);b.innerHTML=svg('copy');b.onclick=()=>copyURL(value,b);box.append(a,b);return box}
function renderNames(){const host=$('groups');host.replaceChildren();for(const item of names){const card=el('section','name-card'+(item.preview?' preview':''));const head=el(item.collapsible?'button':'div','country-head');if(item.collapsible){head.type='button';head.setAttribute('aria-expanded',String(expanded.has(item.id)));head.onclick=()=>{expanded.has(item.id)?expanded.delete(item.id):expanded.add(item.id);render()}}const mark=el('span','flag',item.flag||'');if(!item.flag)mark.innerHTML=svg(item.icon||'files');const title=el('span','head-text');title.append(el('div','country-name',item.title));if(item.subtitle)title.append(el('div','country-meta',item.subtitle));head.append(mark,title);if(item.collapsible){const ch=el('span');ch.innerHTML=svg('chevron','chevron');head.append(ch)}card.append(head);if(!item.collapsible||expanded.has(item.id)){for(const row of item.rows){const line=el('div','name-value');if(row.flag){const flag=el('span','flag',row.flag);flag.title=row.locale||'';if(item.id==='aem_names'){line.classList.add('aem-primary');const mark=el('div','locale-mark');mark.append(flag,el('small','country-meta',row.locale||''));line.append(mark)}else{line.append(flag)}}if(row.locale&&item.id!=='aem_names')line.append(el('small','country-meta',row.locale));let value;if(row.email_body){line.classList.add('email-layout');value=el('div','email-paper');value.append(el('p','','Hello,'),el('p','','Please provide a quote for this project. Files have been attached to the request.'));const fields=el('div','email-fields');fields.append(el('div','','Reference:'),el('strong','',row.reference),el('div','','Order Id:'),el('strong','',row.order));value.append(fields);const sign=el('p','','Best regards,\nEmmanuel');sign.style.whiteSpace='pre-line';value.append(sign)}else{value=el('span',item.id==='aem_names'?'aem-value':'',row.value)}line.append(value);const b=el('button','copy');b.type='button';b.title='Copy '+item.title+(row.locale?' '+row.locale:'');b.setAttribute('aria-label',b.title);b.innerHTML=svg('copy');b.onclick=()=>copyURL(row.value,b);const pair=item.id==='aem_names'?el('div','aem-pair'):null;if(pair){pair.append(line,b);card.append(pair)}else{line.append(b);card.append(line)}if(row.specialist){const contact=el('div','name-value specialist');const details=el('div','specialist-details');details.append(el('small','country-meta','Language Specialist'),el('strong','',row.specialist));if(row.email)details.append(el('small','country-meta',row.email));const avatar=el('div','specialist-avatar');avatar.innerHTML=svg('user');contact.append(avatar,details);if(row.email){const cb=el('button','copy');cb.type='button';cb.title='Copy email only';cb.setAttribute('aria-label',cb.title);cb.innerHTML=svg('copy');cb.onclick=()=>copyURL(row.email,cb);if(pair){pair.append(contact,cb)}else{contact.append(cb);card.append(contact)}}else{(pair||card).append(contact)}}}}host.append(card)}if(mode==='naming_quote'){const subject=names.find(n=>n.id==='subject')?.rows[0]?.value||'';const body=names.find(n=>n.id==='body')?.rows[0]?.value||'';const actions=el('div','mail-actions');const web=el('a');web.href='https://outlook.office.com/mail/deeplink/compose?subject='+encodeURIComponent(subject)+'&body='+encodeURIComponent(body);web.target='_blank';web.rel='noopener noreferrer';web.innerHTML=svg('open')+' Open in Outlook Web';actions.append(web);host.append(actions)}resize()}
function render(){if(mode.startsWith('naming')){renderNames();return}const host=$('groups');host.replaceChildren();const q=$('search').value.trim().toLowerCase(),size=Number($('page-size').value);let matches=0;
for(const group of groups){const pages=group.pages.filter(p=>(p.title+' '+Object.values(p.urls).join(' ')).toLowerCase().includes(q));if(q&&!pages.length)continue;matches+=pages.length;const section=el('section','country');const head=el('button','country-head');head.type='button';head.setAttribute('aria-expanded',String(expanded.has(group.id)));head.append(el('span','flag',group.flag));const ht=el('span','head-text');ht.append(el('div','country-name',group.name),el('div','country-meta',group.locale+' · '+pages.length+' '+(pages.length===1?'page':'pages')+' · '+pages.length*types.length+(mode==='marketing'?' values':' links')));head.append(ht);const ch=el('span');ch.innerHTML=svg('chevron','chevron');head.append(ch);head.onclick=()=>{expanded.has(group.id)?expanded.delete(group.id):expanded.add(group.id);render();const replacement=document.getElementById('head-'+group.id);if(replacement)replacement.focus({preventScroll:true})};head.id='head-'+group.id;section.append(head);
if(expanded.has(group.id)){const body=el('div','country-body');const max=Math.max(0,Math.ceil(pages.length/size)-1);const pos=Math.min(positions.get(group.id)||0,max);positions.set(group.id,pos);if(!pages.length||!types.length){body.append(el('div','empty',!types.length?'Select at least one URL type to display links.':'No matching pages.'))}else{pages.slice(pos*size,(pos+1)*size).forEach((p,i)=>{const card=el('article','page');const title=el('div','page-title');title.append(el('span','number',String(pos*size+i+1).padStart(2,'0')),el('span','',p.title));card.append(title);if(mode==='marketing'){const grid=el('div','marketing-grid');for(const t of types){const node=split(p,group,t);if(node)grid.append(node)}card.append(grid)}else{if(types.includes('Original URL')){const node=split(p,group,'Original URL');if(node)card.append(node)}const aem=types.filter(t=>t!=='Original URL');if(aem.length){const grid=el('div','aem-grid');for(const t of aem){const node=split(p,group,t);if(node)grid.append(node)}card.append(grid)}}body.append(card)});if(max>0){const bar=el('div','pagination');bar.append(el('span','',`${pos*size+1}–${Math.min((pos+1)*size,pages.length)} of ${pages.length} pages`));const pager=el('div','pager');const prev=el('button','','Previous');prev.disabled=pos===0;prev.onclick=()=>{positions.set(group.id,pos-1);render()};const next=el('button','','Next');next.disabled=pos===max;next.onclick=()=>{positions.set(group.id,pos+1);render()};pager.append(prev,el('span','',`${pos+1} / ${max+1}`),next);bar.append(pager);body.append(bar)}}section.append(body)}host.append(section)}
if(!matches)host.append(el('div','empty',q?'No pages match your search.':'No pages with supported URLs and selected locales.'));resize()}
$('search').addEventListener('input',()=>{positions.clear();if($('search').value.trim())for(const g of groups)if(g.pages.some(p=>(p.title+' '+Object.values(p.urls).join(' ')).toLowerCase().includes($('search').value.trim().toLowerCase())))expanded.add(g.id);render()});$('page-size').onchange=()=>{positions.clear();render()};
window.addEventListener('message',event=>{if(event.source!==window.parent||event.data?.type!=='streamlit:render')return;const args=event.data.args||{};groups=args.groups||[];types=args.types||[];mode=args.mode||'aem';names=args.names||[];document.querySelector('.toolbar').hidden=mode.startsWith('naming');document.querySelector('.legend').hidden=mode.startsWith('naming');applyTheme(event.data.theme);if(dataset!==args.dataset){dataset=args.dataset;expanded=new Set(mode.startsWith('naming')?names.filter(n=>n.collapsible).map(n=>n.id):(groups.length?[groups[0].id]:[]));positions.clear();$('search').value='';$('page-size').value='10';$('manual').hidden=true}else if(!expanded.size&&groups.length===1&&lastHeight===0){expanded.add(groups[0].id)}render()});
send('streamlit:componentReady',{apiVersion:1});resize();
</script></body></html>
'''


@st.cache_resource(show_spinner=False)
def aem_component_directory(html_digest):
    directory = tempfile.TemporaryDirectory(prefix='aem_url_workspace_')
    Path(directory.name, 'index.html').write_text(AEM_DASHBOARD_HTML, encoding='utf-8')
    return directory


def render_aem_dashboard(groups, selected_types, dataset, mode='aem', names=None):
    from streamlit.components.v1 import declare_component
    html_digest = hashlib.sha256(AEM_DASHBOARD_HTML.encode('utf-8')).hexdigest()
    component = declare_component('aem_url_workspace_' + html_digest[:16],
                                  path=aem_component_directory(html_digest).name)
    return component(groups=groups, types=list(selected_types), dataset=dataset,
                     mode=mode, names=names or [], key=widget_key('workspace_' + mode + '_' + html_digest[:16]), default=None)


AEM_SELECTOR_ICONS = ('language', 'edit_document', 'translate', 'account_tree', 'public')


def render_aem_selectors(groups):
    key = widget_key('aem_selected_types')
    if key not in st.session_state:
        st.session_state[key] = list(AEM_URL_TYPES)
    selected = st.session_state[key]
    def toggle(t):
        old = st.session_state[key]
        st.session_state[key] = [v for v in AEM_URL_TYPES if (v in old) != (v == t)]
    def select_all(value):
        st.session_state[key] = list(AEM_URL_TYPES) if value else []
    metric_cards([('Unique pages',len({p['urls']['Original URL'] for g in groups for p in g['pages']}),'files'),('Countries',len(groups),'globe'),('Selected links',sum(len(g['pages']) for g in groups)*len(selected),'link')])
    with st.container(border=True):
        st.markdown(f'<div class="ws-center"><h3>URL types</h3><p>{len(selected)} of 5 selected</p></div>',unsafe_allow_html=True)
        cols=st.columns(5,gap='small')
        for i,(col,t,icon) in enumerate(zip(cols,AEM_URL_TYPES,AEM_SELECTOR_ICONS)):
            with col:
                label=f':material/{icon}:\n\n{t}\n\n'+('✓ Selected' if t in selected else '○ Not selected')
                with st.container(key=widget_key('aem_selector_card_'+str(i))):
                    st.button(label,key=widget_key('aem_selector_'+str(i)),type='primary' if t in selected else 'secondary',use_container_width=True,on_click=toggle,args=(t,))
        _,left,right,_=st.columns([1,1,1,1])
        with left:
            st.button('✓ Select all',key=widget_key('aem_all'),use_container_width=True,on_click=select_all,args=(True,))
        with right:
            st.button('× Unselect all',key=widget_key('aem_none'),use_container_width=True,on_click=select_all,args=(False,))
        st.markdown('<div class="ws-center"><p>Selections apply to the URL workspace and Excel export.</p></div>',unsafe_allow_html=True)
    return selected


def render_aem_urls():
    section_heading('AEM URL Workspace','globe','Translation links organized by market · All worksheets · Excel export')
    shared_file = st.session_state.get(upload_key('converter_upload'))
    separate = st.file_uploader('Upload a separate translation request Excel (optional)' if shared_file is not None else 'Drop your translation request Excel here',type=['xlsx','xlsm'],help='A separate upload overrides the shared workbook for this tab only.',key=upload_key('aem_upload'))
    uploaded = separate if separate is not None else shared_file
    if separate is not None:
        st.caption(f'Using separate upload: {separate.name}')
        st.button('Clear separate workbook',key=widget_key('clear_aem'),on_click=clear_upload,args=('aem_upload',))
    elif shared_file is not None:
        st.info(f'Using the workbook from Tab 1: {uploaded.name}')
    if uploaded is None:
        st.info('Upload a workbook here or in URL Converter to begin.')
        return {}
    file_bytes=uploaded.getvalue()
    try:
        sheet,rows=parse(file_bytes)
    except Exception as exc:
        st.error(str(exc))
        return {}
    st.caption(f'Source worksheets: {sheet}')
    langs=sorted({lang for _,_,_,selected in rows for lang in selected})
    latam_countries=list(LATAM)
    if 'es-LATAM' in langs:
        latam_countries=st.multiselect('LATAM destinations',list(LATAM),default=list(LATAM),key=widget_key('aem_latam'))
    groups=build_aem_groups(rows,latam_countries)
    selected_types=render_aem_selectors(groups)
    dataset=hashlib.sha256(file_bytes+repr(latam_countries).encode()).hexdigest()
    render_aem_dashboard(groups,selected_types,dataset)
    if not groups:
        st.info('No supported pages with selected destinations were found in any worksheet.')
    st.divider()
    st.markdown('#### :material/table_view: Excel export')
    st.caption('All selected destinations and pages · One worksheet per language · Clickable hyperlinks. Search and pagination affect the preview only.')
    if groups and selected_types:
        try:
            output=make_excel(rows,latam_countries,selected_types)
            st.download_button(':material/download: Download generated Excel',output,file_name='aem_translation_urls.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',use_container_width=True,key='aem_download',type='primary')
            return {('Separate AEM upload/' if separate is not None else 'AEM/')+'aem_translation_urls.xlsx':output}
        except Exception as exc:
            st.error(f'Could not generate Excel: {exc}')
    else:
        st.button(':material/download: Download generated Excel',disabled=True,use_container_width=True,key='aem_download_disabled')
        if not selected_types:
            st.caption('Select at least one URL type to enable Excel export.')
    return {}


# Naming Converter: receives workbook metadata from Tab 1.
LANGUAGE_SUFFIXES = {
    'de-DE':'DE', 'es-ES':'ES', 'fr-FR':'FR', 'ja-JP':'JP',
    'ko-KR':'KR', 'zh-CN':'CN', 'zh-TW':'TW', 'pt-BR':'BR',
    'es-LATAM':'LATAM',
}


def widget_key(name):
    """Use a fresh widget identity after each reset, including uploaders."""
    return f"{name}_{st.session_state.get('_reset_generation', 0)}"


def reset_application():
    """Clear every tab and remount all inputs, including browser file uploaders."""
    generation = st.session_state.get('_reset_generation', 0) + 1
    for key in list(st.session_state.keys()):
        del st.session_state[key]
    st.session_state['_reset_generation'] = generation


def parse_wordbee_text(raw):
    """Parse Wordbee table rows and flattened browser clipboard text."""
    text = html.unescape(raw).strip()
    if not text:
        return {'order': '', 'request': '', 'requester': ''}
    plain = re.sub(r'\[([^\]]+)\]\([^)]*\)', r'\1', text)
    plain = re.sub(r'<[^>]*>', ' ', plain)
    # Markdown table separators are not data.
    lines = [line.strip() for line in plain.splitlines()
             if line.strip() and not re.fullmatch(r'[|:\s-]+', line.strip())]
    plain = ' '.join(lines)
    plain = re.sub(r'\s+', ' ', plain).strip()
    fields = [re.sub(r'\*', '', x).strip() for x in re.split(r'\s*\|\s*|\t+', plain) if x.strip(' *|')]
    order_match = re.search(r'(?<!\d)\d{5,12}(?!\d)', plain)
    order = order_match.group(0) if order_match else ''
    request = fields[0] if fields else plain
    # Browser clipboard may flatten all columns into a single text string.
    if order:
        request = re.split(r'(?<!\d)' + re.escape(order) + r'(?!\d)', request, maxsplit=1)[0]
    request = re.sub(r'^Text Translation:\s*', '', request, flags=re.I).strip(' *|')
    requester = ''
    # Last column in Wordbee is the requester, including when a browser
    # copies the entire row with whitespace instead of tabs.
    if len(fields) >= 5:
        requester = fields[-1].strip(' *|')
    if not requester:
        tail = plain[order_match.end():] if order_match else ''
        tail = re.sub(r'(?i)View document\(s\)|Corporation|Thermo Fisher', ' ', tail)
        tail = re.sub(r'[|*]+', ' ', tail).strip()
        candidates = re.findall(r"[A-Za-zÀ-ÿ]+(?:[-'][A-Za-zÀ-ÿ]+)?\s+[A-Za-zÀ-ÿ]+(?:[-'][A-Za-zÀ-ÿ]+)?", tail)
        if candidates:
            requester = candidates[-1]
    return {'order': order, 'request': request, 'requester': requester}


LANGUAGE_SPECIALISTS = {
    'de-DE': ('Susanne Krause', 'susanne.krause@thermofisher.com'),
    'ja-JP': ('Takumi Toba', 'takumi.toba@thermofisher.com'),
    'fr-FR': ('Yohann Helias', 'yohann.helias@thermofisher.com'),
    'zh-CN': ('Beth Wang', 'chunhe.wang@thermofisher.com'),
    'ko-KR': ('Hyeokjun Park', 'hyeokjun.park@thermofisher.com'),
    'es-ES': ('Natalia Gómez', 'natalia.gomez2@thermofisher.com'),
}


def quote_request(result, order):
    subject = result['Wordbee - Project Name']
    body = f"Hello,\n\nPlease provide a quote for this project. Files have been attached to the request.\n\nReference:    {subject}\nOrder Id:      {order}\n\nBest regards,\nEmmanuel"
    return subject, body


def build_naming_results(order,project,requester,gts,languages,marketing,product):
    words = requester.strip().split()
    if len(words)<2:
        raise ValueError('Enter the requester first and last name.')
    person = words[0][0].upper()+''.join(words[1:])
    stem = f'{gts}_Web_{person}'
    base = f'{stem}_{project.strip()}'
    suffix = ('_AEM' if marketing else '')+('_PDP' if product else '')
    return {
        'Wordbee - Order Name':f'{base}{suffix}',
        'Wordbee - Project Name':f'GTS-{order}-{base}{suffix}',
        'AEM Names':[(lang,f'{base}_{LANGUAGE_SUFFIXES[lang]}') for lang in languages if lang in LANGUAGE_SUFFIXES],
        'Shared Folder Name':stem,
    }


def make_naming_excel(result, gts, order, project, requester, languages, marketing, product):
    """Generate a readable, wrapped, styled workbook from the confirmed conversion."""
    wb = Workbook()
    ws = wb.active
    ws.title = 'Naming Convention'
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = 'A5'
    ws.merge_cells('A1:E1')
    ws['A1'] = 'NAMING CONVENTION'
    ws['A1'].fill = PatternFill('solid', fgColor='0B1F33')
    ws['A1'].font = Font(name='Aptos Display', size=18, bold=True, color='FFFFFF')
    ws['A1'].alignment = Alignment(vertical='center', indent=1)
    ws.row_dimensions[1].height = 42
    ws.merge_cells('A2:E2')
    ws['A2'] = f'{gts}  |  Wordbee Order {order}'
    ws['A2'].font = Font(name='Aptos', size=11, color='0B6B68', bold=True)
    ws['A2'].alignment = Alignment(vertical='center', indent=1)
    ws.row_dimensions[2].height = 28
    for col, width in [('A', 24), ('B', 76), ('C', 24), ('D', 28), ('E', 48)]:
        ws.column_dimensions[col].width = width
    for cell, value in zip(ws[4], ['TYPE', 'GENERATED NAME', 'LANGUAGE', 'LANGUAGE SPECIALIST', 'EMAIL']):
        cell.value = value
        cell.fill = PatternFill('solid', fgColor='0B6B68')
        cell.font = Font(name='Aptos', bold=True, color='FFFFFF')
        cell.alignment = Alignment(vertical='center', wrap_text=True)
    ws.row_dimensions[4].height = 28
    records = [(k, result[k], 'All selected languages', '', '') for k in ('Wordbee - Order Name', 'Wordbee - Project Name')]
    records += [('AEM Name', value, lang, *LANGUAGE_SPECIALISTS.get(lang, ('Pending assignment', ''))) for lang, value in result['AEM Names']]
    records.append(('Shared Folder Name', result['Shared Folder Name'], 'Shared', '', ''))
    for index, record in enumerate(records, start=5):
        ws.append(list(record))
        ws.row_dimensions[index].height = 46
        for cell in ws[index]:
            cell.alignment = Alignment(vertical='center', wrap_text=True)
            cell.font = Font(name='Aptos', size=11, color='0B1F33')
            if index % 2 == 0:
                cell.fill = PatternFill('solid', fgColor='EFF6F5')
        ws.cell(index, 1).font = Font(name='Aptos', bold=True, color='0B1F33')
        ws.cell(index, 2).font = Font(name='Aptos', color='008000', size=11)
    ws.auto_filter.ref = f'A4:E{ws.max_row}'
    meta = wb.create_sheet('Request Details')
    meta.sheet_view.showGridLines = False
    meta.append(['FIELD', 'VALUE'])
    info = [
        ('GTS ID', gts), ('Wordbee Order ID', order),
        ('Project Name', project), ('Requester', requester),
        ('Languages', ', '.join(languages)),
        ('Content Type', ' + '.join(x for x, yes in [('Marketing', marketing), ('Product', product)] if yes)),
    ]
    for item in info:
        meta.append(item)
    meta.column_dimensions['A'].width = 28
    meta.column_dimensions['B'].width = 75
    for cell in meta[1]:
        cell.fill = PatternFill('solid', fgColor='0B1F33')
        cell.font = Font(name='Aptos', color='FFFFFF', bold=True)
    for row in meta.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical='center', wrap_text=True)
        meta.row_dimensions[row[0].row].height = 30
    meta.freeze_panes = 'A2'
    email_sheet = wb.create_sheet('Quote Request Email')
    subject, body = quote_request(result, order)
    email_sheet.append(['FIELD', 'VALUE'])
    for entry in [('Recipient', 'TFS-eBiz (address not confirmed)'), ('Subject', subject), ('Email body', body)]:
        email_sheet.append(entry)
    email_sheet.column_dimensions['A'].width = 24
    email_sheet.column_dimensions['B'].width = 110
    email_sheet.row_dimensions[4].height = 180
    for row in email_sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical='top', wrap_text=True)
    for cell in email_sheet[1]:
        cell.fill = PatternFill('solid', fgColor='0B1F33')
        cell.font = Font(color='FFFFFF', bold=True)
    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


def render_naming_converter():
    section_heading('Naming Converter','tag','Generate consistent project names using the request workbook and Wordbee order.')
    gts=st.session_state.get('shared_gts',get_default_project_code())
    langs=st.session_state.get('shared_languages',[])
    marketing=st.session_state.get('shared_marketing',False)
    product=st.session_state.get('shared_product',False)
    metric_cards([('GTS ID',gts,'hash'),('Languages',len(langs),'languages'),('Content type',' + '.join(x for x,yes in [('Marketing',marketing),('Product',product)] if yes) or 'None','files')])
    st.caption(' · '.join(LOCALES[l]['flag']+' '+l for l in langs) or 'No languages detected')
    with st.container(border=True):
        raw=st.text_area('Wordbee request',height=100,key=widget_key('naming_raw'),placeholder='Paste your Wordbee order row here…')
        parsed=parse_wordbee_text(raw)
        if st.session_state.get('naming_previous_raw') != raw:
            st.session_state['naming_previous_raw']=raw
            st.session_state[widget_key('naming_order')]=parsed['order']
            st.session_state[widget_key('naming_project')]=parsed['request']
            st.session_state[widget_key('naming_requester')]=parsed['requester']
            st.session_state.pop('naming_result',None)
        col1,col2=st.columns(2)
        with col1:
            order=st.text_input('Wordbee Order ID',key=widget_key('naming_order'))
        with col2:
            requester=st.text_input('Requester Name',key=widget_key('naming_requester'))
        project=st.text_input('Project Name (editable)',key=widget_key('naming_project'))
    if not langs or not (marketing or product):
        st.info('Upload a workbook in URL Converter to detect languages and content type before converting.')
    valid_gts=bool(re.fullmatch(r'GTS\d+',gts.strip(),flags=re.I))
    ready=bool(re.fullmatch(r'\d+',order.strip()) and project.strip() and len(requester.strip().split())>=2 and valid_gts and langs and (marketing or product))
    signature=(order,project,requester,gts,tuple(langs),marketing,product,'naming-v2')
    if st.session_state.get('naming_result_signature') != signature:
        st.session_state.pop('naming_result',None)
    if ready:
        preview=build_naming_results(order.strip(),project.strip(),requester.strip(),gts.strip(),langs,marketing,product)
        render_aem_dashboard([],(), 'naming-preview',mode='naming_preview',names=[{'id':'preview_'+str(i),'title':'Live '+k+' preview','icon':'pen','preview':True,'rows':[{'value':preview[k]}]} for i,k in enumerate(('Wordbee - Order Name','Wordbee - Project Name'))])
    elif raw.strip() or order.strip() or project.strip() or requester.strip():
        st.caption('Complete the required fields and Tab 1 data to preview the Wordbee name.')
    _,middle,_=st.columns([1,2,1])
    with middle:
        if st.button(':material/check: Convert',type='primary',disabled=not ready,key='naming_convert',use_container_width=True):
            st.session_state['naming_result']=preview
            st.session_state['naming_result_signature']=signature
    result=st.session_state.get('naming_result')
    if result:
        names=[{'id':'wordbee_order','title':'Wordbee - Order Name','icon':'pen','rows':[{'value':result['Wordbee - Order Name']}]},
               {'id':'wordbee_project','title':'Wordbee - Project Name','icon':'pen','rows':[{'value':result['Wordbee - Project Name']}]},
               {'id':'aem_names','title':'AEM Names','subtitle':f"{len(result['AEM Names'])} languages",'icon':'languages','collapsible':True,'rows':[{'value':value,'flag':LOCALES[lang]['flag'],'locale':lang,'specialist':LANGUAGE_SPECIALISTS.get(lang, ('Pending assignment',''))[0],'email':LANGUAGE_SPECIALISTS.get(lang, ('',''))[1]} for lang,value in result['AEM Names']]},
               {'id':'folder','title':'Shared Folder Name','icon':'files','rows':[{'value':result['Shared Folder Name']}]}]
        render_aem_dashboard([],(), 'naming-results',mode='naming',names=names)
        subject, body = quote_request(result, order.strip())
        with st.container(border=True):
            section_heading('Quote Request Email','mail','Automatically generated from project information.')
            render_aem_dashboard([],(), 'quote-email',mode='naming_quote',names=[{'id':'subject','title':'Subject','icon':'pen','rows':[{'value':subject}]},{'id':'body','title':'Email body','icon':'files','rows':[{'value':body,'email_body':True,'reference':subject,'order':order.strip()}]}])
            st.caption('Recipient: TFS-eBiz — enter the address in Outlook. Verify the files are attached to the request before sending.')
            st.caption('Outlook Web requires your Microsoft 365 sign-in.')
        excel_bytes=make_naming_excel(result,gts.strip(),order.strip(),project.strip(),requester.strip(),langs,marketing,product)
        st.download_button(':material/download: Download Naming Convention Excel',excel_bytes,file_name=f'{gts.strip()} - Naming Convention.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key='naming_excel_download',use_container_width=True)
        return {f'{gts.strip()} - Naming Convention.xlsx':excel_bytes}
    return {}


def download_card(title, detail, icon, files, filename, key):
    with st.container(border=True):
        st.markdown('<div class="ws-download">'+workspace_icon(icon)+'<strong>'+html.escape(title)+'</strong><small>'+html.escape(detail)+'</small></div>',unsafe_allow_html=True)
        if files:
            st.download_button(':material/download: Download ZIP',zip_outputs(files),file_name=filename,mime='application/zip',key=key,use_container_width=True)
        else:
            st.button(':material/download: Download ZIP',disabled=True,key=key+'_disabled',use_container_width=True)


def main():
    render_project_overview()
    tab_converter,tab_naming,tab_aem=st.tabs([':material/link: URL Converter',':material/sell: Naming Converter',':material/language: AEM Workspace'])
    with tab_converter:
        converter_files=render_url_converter()
    with tab_naming:
        naming_files=render_naming_converter()
    with tab_aem:
        aem_files=render_aem_urls()
    files={**{'Conversion/'+k:v for k,v in converter_files.items()},**{'Naming/'+k:v for k,v in naming_files.items()},**aem_files}
    if files:
        st.divider()
        st.markdown('#### Downloads')
        gts=st.session_state.get('shared_gts',get_default_project_code())
        left,right=st.columns(2)
        with left:
            download_card('Conversion files',f'{len(converter_files)} Excel files · Marketing and Product exports','package',converter_files,f'{gts} - All Downloads.zip','converter_all')
        with right:
            download_card('Complete project',f'{len(files)} Excel files · Conversion, Naming and AEM exports','folder',files,f'{gts} - Project Package.zip','project_package')
        st.caption('Separate AEM uploads are labeled in their own folder. Search and pagination affect previews only.')
    _,center,_=st.columns([1,1,1])
    with center:
        st.button(':material/restart_alt: Reset workspace',key='reset_workspace',on_click=reset_application,use_container_width=True)


if __name__=='__main__':
    main()
