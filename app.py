import streamlit as st
from pathlib import Path
import base64
import json
import streamlit.components.v1 as components
from engine import convert
st.set_page_config(page_title='RapidCue Converter')
st.title('RapidCue Converter')
f=st.file_uploader('KOMCA Cue Sheet + 작품정보 + 관리작가 정보',type=['xlsx'])
if f and st.button('Convert to RapidCue'):
 try:st.session_state['results']=convert(f.getvalue(),Path(__file__).with_name('CueSheetTemplates.xlsx').read_bytes());st.session_state['source']=f.getvalue()
 except Exception as e:st.session_state.pop('results',None);st.error(str(e))
if f and st.session_state.get('source')==f.getvalue():
 results=st.session_state.get('results',[])
 if results:
  payload=json.dumps([{'name':name,'data':base64.b64encode(data).decode('ascii')} for ep,name,data,count,issues in results]).replace('<',r'\u003c')
  components.html("""<button id="all" style="padding:10px 16px;border:1px solid #888;border-radius:8px;background:#fff;color:#222;cursor:pointer;font:inherit">Download All ("""+str(len(results))+""" files)</button>
  <span id="status" style="font:13px sans-serif;margin-left:8px"></span>
  <script>
  const files = """+payload+""";
  document.getElementById('all').onclick = async function () {
    this.disabled = true;
    try {
      for (const file of files) {
        const bytes = Uint8Array.from(atob(file.data), c => c.charCodeAt(0));
        const url = URL.createObjectURL(new Blob([bytes], {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
        const a = document.createElement('a');
        a.href = url; a.download = file.name;
        document.body.appendChild(a); a.click(); a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 60000);
        await new Promise(resolve => setTimeout(resolve, 400));
      }
      document.getElementById('status').textContent = 'Download requests sent.';
    } finally { this.disabled = false; }
  };
  </script>""",height=60)
  st.caption('여러 파일 자동 다운로드를 브라우저에서 허용해 주세요.')
 for ep,name,data,count,issues in results:
  st.write(f'EP {ep} · {count} cues · {len(issues)} review items')
  st.download_button(name,data,name,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key=f'ep{ep}')
  if issues:
   with st.expander('검수 항목'):st.write('\n'.join(issues))
