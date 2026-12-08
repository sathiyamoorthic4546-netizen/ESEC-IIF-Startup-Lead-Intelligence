import streamlit as st
import engine
from pathlib import Path
BASE=Path(__file__).resolve().parent / "data"
st.set_page_config(page_title='ESEC IIF | Startup Lead Intelligence',page_icon='🔎',layout='wide')
st.title('ESEC IIF · Startup Lead Intelligence')
st.caption('Company verification • contact research • Excel export')
st.info('Upload your Excel workbook and MCA CSV. Files are processed on the hosting server; use a private deployment for confidential data.')
with st.sidebar:
    key=st.text_input('Google Places API key (session only)',type='password')
    limit=st.number_input('Maximum API requests per run',1,1000,25)
    st.caption('Use a replacement, API-restricted key. No key is written to disk. Google charges may apply.')
x=st.file_uploader('Startup lead workbook',type=['xlsx']); m=st.file_uploader('MCA company master CSV',type=['csv'])
bundled=False
if st.button('1 · Merge and verify MCA records',disabled=not x):
    try:
        w,s,put,n=engine.merge(x.getvalue() if x else (BASE / "leads.xlsx").read_bytes(),m.getvalue() if m else ((BASE / "mca.csv").read_bytes() if bundled else None)); st.session_state.update(w=w,s=s,put=put,matched=n,candidates={}); st.success('Workbook prepared')
    except Exception as e: st.error(str(e))
if 'w' in st.session_state:
    w,s,put= [st.session_state[k] for k in ('w','s','put')]
    data=[(i,r) for i,r in engine.rows(s) if r.get('Startup Name')]; pending=[(i,r) for i,r in data if not r.get('Email') or not r.get('Phone Number')]
    a,b,c,d=st.columns(4); a.metric('Leads',len(data)); b.metric('MCA CIN matches',st.session_state.matched); c.metric('Emails',sum(bool(r.get('Email')) for _,r in data)); d.metric('Phones',sum(bool(r.get('Phone Number')) for _,r in data))
    st.download_button('Download current Excel',engine.export(w),'ESEC_IIF_Leads.xlsx')
    st.subheader('2 · Discover possible official websites')
    st.caption('Google results are temporary discovery suggestions, not exported. Review identity and independently confirm the official website before scanning. No automatic Google contact export.')
    options={i:r['Startup Name'] for i,r in pending}; selected=st.multiselect('Companies to research',list(options),format_func=lambda i:options[i],default=list(options)[:min(5,len(options))])
    if st.button('Discover websites',disabled=not key or not selected):
        p=st.progress(0); batch=[(i,r) for i,r in pending if i in selected][:limit]
        for j,(i,r) in enumerate(batch):
            try: st.session_state.candidates[i]=engine.discover(key,r['Startup Name'],r.get('Area'))
            except Exception as e: st.warning(f'{r["Startup Name"]}: {e}'); break
            p.progress((j+1)/len(batch))
    st.subheader('3 · Confirm official websites and extract contacts')
    confirmed={}
    for i,r in pending:
        if i not in selected: continue
        with st.expander(r['Startup Name']):
            for place in st.session_state.candidates.get(i,[]):
                st.write(place.get('displayName',{}).get('text'),place.get('formattedAddress'),place.get('websiteUri','No website'))
            url=st.text_input('Independently confirmed official website',value=str(r.get('Website') or ''),key=f'url{i}')
            if st.checkbox('I verified this website belongs to this company',key=f'ok{i}') and url: confirmed[i]=url
    if st.button('Scan confirmed websites',disabled=not confirmed):
        p=st.progress(0)
        for j,(i,url) in enumerate(confirmed.items()):
            try:
                emails,phones,sources=engine.scan(url); put(i,'Website',url); put(i,'Email','; '.join(emails)); put(i,'Phone Number','; '.join(phones)); put(i,'Contact Evidence','; '.join(sources),True); put(i,'Contact Research Status','Public contacts found; review required' if emails or phones else 'No public contact found',True)
            except Exception as e: put(i,'Contact Research Status','Scan failed: '+type(e).__name__,True); st.warning(f'Row {i}: {type(e).__name__}')
            p.progress((j+1)/len(confirmed))
        st.rerun()
    st.dataframe([r for _,r in data],use_container_width=True)
