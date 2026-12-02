import streamlit as st
from pathlib import Path
from engine import convert
st.set_page_config(page_title='RapidCue Converter')
st.title('RapidCue Converter')
f=st.file_uploader('KOMCA Cue Sheet + 작품정보 + 관리작가 정보',type=['xlsx'])
if f and st.button('Convert to RapidCue'):
 try:st.session_state['results']=convert(f.getvalue(),Path(__file__).with_name('CueSheetTemplates.xlsx').read_bytes());st.session_state['source']=f.getvalue()
 except Exception as e:st.session_state.pop('results',None);st.error(str(e))
if f and st.session_state.get('source')==f.getvalue():
 for ep,name,data,count,issues in st.session_state.get('results',[]):
  st.write(f'EP {ep} · {count} cues · {len(issues)} review items')
  st.download_button(name,data,name,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key=f'ep{ep}')
  if issues:
   with st.expander('검수 항목'):st.write('\n'.join(issues))
