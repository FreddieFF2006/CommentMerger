"""
RCD Document Merger — cloud web app
Deploy to Render.com in 2 minutes. Anyone with the URL can use it.
"""
import contextlib, io, os, shutil, sys, tempfile, traceback, uuid
from flask import Flask, jsonify, render_template_string, request, send_file

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import docx_merger as dm

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 150 * 1024 * 1024  # 150 MB

DOWNLOADS: dict = {}  # download_id -> (file_path, filename)

HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>RCD · Document Merger</title>
<link rel="preconnect" href="https://fonts.googleapis.com"/>
<link href="https://fonts.googleapis.com/css2?family=DM+Serif+Display:ital@0;1&family=DM+Mono:wght@400;500&family=Lato:wght@300;400;700&display=swap" rel="stylesheet"/>
<style>
:root{
  --ink:#0f0f0f;--paper:#f5f2ec;--cream:#ede9e0;--rule:#c8c0b0;
  --accent:#c0392b;--navy:#1a3a5c;--mid:#6b6457;
  --mono:'DM Mono',monospace;--serif:'DM Serif Display',Georgia,serif;--sans:'Lato',sans-serif;
}
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
body{
  background:var(--paper);color:var(--ink);font-family:var(--sans);font-weight:300;
  min-height:100vh;display:flex;flex-direction:column;align-items:center;
  padding:48px 24px 80px;overflow-x:hidden;position:relative;
}
body::before{
  content:'';position:fixed;inset:0;pointer-events:none;z-index:0;
  background-image:linear-gradient(rgba(0,0,0,.028) 1px,transparent 1px),
    linear-gradient(90deg,rgba(0,0,0,.028) 1px,transparent 1px);
  background-size:44px 44px;
}
.wrap{width:100%;max-width:700px;position:relative;z-index:1}

header{
  display:flex;align-items:flex-end;gap:16px;
  border-bottom:2px solid var(--ink);padding-bottom:16px;margin-bottom:40px;
  animation:fadeDown .5s ease both;
}
.logo{
  font-family:var(--mono);font-size:11px;font-weight:500;letter-spacing:.2em;
  color:var(--accent);background:var(--ink);padding:5px 9px;flex-shrink:0;
}
h1{font-family:var(--serif);font-size:30px;line-height:1;letter-spacing:-.01em}
.tagline{margin-left:auto;font-family:var(--mono);font-size:10px;color:var(--mid);text-align:right;line-height:1.7}

.card{background:var(--cream);border:1px solid var(--rule);margin-bottom:18px;animation:fadeUp .4s ease both;}
.card:nth-child(1){animation-delay:.07s}.card:nth-child(2){animation-delay:.14s}.card:nth-child(3){animation-delay:.21s}
.card-head{display:flex;align-items:center;gap:14px;padding:15px 20px;border-bottom:1px solid var(--rule)}
.num{
  font-family:var(--mono);font-size:10px;font-weight:500;color:var(--paper);
  background:var(--navy);width:24px;height:24px;display:flex;align-items:center;
  justify-content:center;flex-shrink:0;border-radius:2px;
}
.card-title{font-family:var(--serif);font-size:17px;flex:1}
.card-hint{font-family:var(--mono);font-size:10px;color:var(--mid)}
.card-body{padding:20px}

.dz{
  border:1.5px dashed var(--rule);padding:26px 20px;text-align:center;
  cursor:pointer;position:relative;transition:border-color .2s,background .2s;
}
.dz:hover,.dz.over{border-color:var(--navy);background:rgba(26,58,92,.04)}
.dz input{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%}
.dz-icon{font-size:26px;margin-bottom:8px;display:block;line-height:1}
.dz-lbl{font-size:13px;color:var(--mid);line-height:1.6}
.dz-lbl b{color:var(--navy);font-weight:700}

.pills{margin-top:14px;display:flex;flex-wrap:wrap;gap:7px}
.pill{
  display:flex;align-items:center;gap:6px;background:var(--paper);
  border:1px solid var(--rule);padding:5px 9px;font-family:var(--mono);
  font-size:11px;animation:popIn .18s ease both;
}
.pill .x{background:none;border:none;cursor:pointer;color:var(--mid);font-size:15px;line-height:1;padding:0 0 0 3px;transition:color .15s}
.pill .x:hover{color:var(--accent)}
.badge{background:var(--navy);color:var(--paper);font-size:8px;padding:1px 4px;letter-spacing:.06em;border-radius:1px}

.row{display:flex}
.row input{
  flex:1;border:1px solid var(--rule);border-right:none;background:var(--paper);
  padding:10px 14px;font-family:var(--mono);font-size:13px;color:var(--ink);
  outline:none;transition:border-color .2s;
}
.row input:focus{border-color:var(--navy)}
.ext{border:1px solid var(--rule);background:var(--cream);padding:10px 12px;font-family:var(--mono);font-size:13px;color:var(--mid)}

#btn{
  width:100%;margin-top:8px;padding:16px;background:var(--ink);color:var(--paper);
  border:none;cursor:pointer;font-family:var(--serif);font-size:19px;letter-spacing:.02em;
  display:flex;align-items:center;justify-content:center;gap:10px;
  transition:background .2s;animation:fadeUp .4s .38s ease both;
}
#btn:hover:not(:disabled){background:var(--navy)}
#btn:disabled{opacity:.4;cursor:not-allowed}
#btn .spin{width:17px;height:17px;border:2px solid rgba(255,255,255,.3);border-top-color:#fff;border-radius:50%;animation:rotate .7s linear infinite;display:none}
#btn.busy .spin{display:block}
#btn.busy .lbl{opacity:.55}

#prog{display:none;margin-top:14px;border:1px solid var(--rule);background:var(--cream);padding:14px 18px}
#prog.on{display:block}
.prog-lbl{font-family:var(--mono);font-size:10px;color:var(--mid);margin-bottom:7px}
.bar-bg{background:var(--rule);height:3px;border-radius:2px;overflow:hidden}
.bar-fill{height:100%;background:var(--navy);width:0%;transition:width .5s ease;border-radius:2px}

#log{
  display:none;margin-top:14px;border:1px solid var(--rule);background:#0f0f0f;
  color:#9abcaa;font-family:var(--mono);font-size:11.5px;line-height:1.75;
  padding:14px 18px;max-height:240px;overflow-y:auto;white-space:pre-wrap;word-break:break-word;
}
#log.on{display:block}
.ok{color:#78c99a}.er{color:#df7070}.inf{color:#90afc8}

#done{
  display:none;margin-top:14px;background:var(--navy);color:var(--paper);
  padding:14px 20px;align-items:center;gap:12px;animation:fadeUp .3s ease both;
}
#done.on{display:flex}
#done p{font-size:13px;line-height:1.5}
#done p small{font-family:var(--mono);font-size:10px;opacity:.7;display:block;margin-top:3px}
#dl{
  margin-left:auto;background:var(--paper);color:var(--navy);border:none;cursor:pointer;
  font-family:var(--mono);font-size:11px;font-weight:500;padding:7px 14px;
  letter-spacing:.05em;white-space:nowrap;transition:background .15s;flex-shrink:0;
}
#dl:hover{background:var(--cream)}

footer{margin-top:48px;font-family:var(--mono);font-size:10px;color:var(--rule);text-align:center;position:relative;z-index:1}

@keyframes fadeDown{from{opacity:0;transform:translateY(-10px)}to{opacity:1;transform:none}}
@keyframes fadeUp  {from{opacity:0;transform:translateY(9px)} to{opacity:1;transform:none}}
@keyframes popIn   {from{opacity:0;transform:scale(.88)}       to{opacity:1;transform:scale(1)}}
@keyframes rotate  {to{transform:rotate(360deg)}}
</style>
</head>
<body>
<div class="wrap">

  <header>
    <span class="logo">RCD</span>
    <h1>Document Merger</h1>
    <p class="tagline">Tracked changes &amp; comments<br>consolidated · authors set to RCD</p>
  </header>

  <div class="card">
    <div class="card-head">
      <span class="num">1</span>
      <span class="card-title">Master Document</span>
      <span class="card-hint">Base file — no edits</span>
    </div>
    <div class="card-body">
      <div class="dz" id="dz-m">
        <input type="file" id="in-m" accept=".docx"/>
        <span class="dz-icon">📄</span>
        <p class="dz-lbl" id="lbl-m"><b>Click or drag</b> your master .docx here</p>
      </div>
      <div class="pills" id="pills-m"></div>
    </div>
  </div>

  <div class="card">
    <div class="card-head">
      <span class="num">2</span>
      <span class="card-title">Segment Files</span>
      <span class="card-hint">Any number of department files</span>
    </div>
    <div class="card-body">
      <div class="dz" id="dz-e">
        <input type="file" id="in-e" accept=".docx" multiple/>
        <span class="dz-icon">📂</span>
        <p class="dz-lbl"><b>Click or drag</b> one or more segment .docx files<br>The filename becomes the <b>[Segment]</b> label on every comment</p>
      </div>
      <div class="pills" id="pills-e"></div>
    </div>
  </div>

  <div class="card">
    <div class="card-head">
      <span class="num">3</span>
      <span class="card-title">Output Filename</span>
      <span class="card-hint">.docx added automatically</span>
    </div>
    <div class="card-body">
      <div class="row">
        <input type="text" id="out" value="merged_output" placeholder="merged_output"/>
        <span class="ext">.docx</span>
      </div>
    </div>
  </div>

  <button id="btn" disabled>
    <div class="spin"></div><span class="lbl">Merge Documents</span>
  </button>

  <div id="prog"><p class="prog-lbl" id="prog-lbl">Processing…</p><div class="bar-bg"><div class="bar-fill" id="bar"></div></div></div>
  <div id="log"></div>
  <div id="done">
    <p>✓ Merge complete<small>All comments labelled [Segment] · author set to RCD</small></p>
    <button id="dl">⬇ Download</button>
  </div>

</div>
<footer>RCD Document Merger &nbsp;·&nbsp; Files processed in memory and deleted after download</footer>

<script>
let mf=null,ef=[],nid=0,dlId=null;

function pill(name,id,rm){
  const ext=name.split('.').pop().toUpperCase(),base=name.slice(0,-(ext.length+1));
  const d=document.createElement('div');d.className='pill';d.dataset.id=id;
  d.innerHTML=`<span class="badge">${ext}</span><span>${base}</span><button class="x">×</button>`;
  d.querySelector('.x').onclick=()=>rm(id);return d;
}
function renderM(){
  document.getElementById('pills-m').innerHTML='';
  document.getElementById('lbl-m').innerHTML=mf
    ?'<b>Replace</b> by clicking or dragging another file'
    :'<b>Click or drag</b> your master .docx here';
  if(mf)document.getElementById('pills-m').appendChild(pill(mf.name,'m',()=>{mf=null;renderM();chk();}));
}
function renderE(){
  const el=document.getElementById('pills-e');el.innerHTML='';
  ef.forEach(({file,id})=>el.appendChild(pill(file.name,id,rid=>{ef=ef.filter(e=>e.id!==rid);renderE();chk();})));
}
function chk(){document.getElementById('btn').disabled=!(mf&&ef.length);}

function drop(zid,cb){
  const z=document.getElementById(zid);
  z.addEventListener('dragover',e=>{e.preventDefault();z.classList.add('over');});
  z.addEventListener('dragleave',()=>z.classList.remove('over'));
  z.addEventListener('drop',e=>{e.preventDefault();z.classList.remove('over');
    cb([...e.dataTransfer.files].filter(f=>f.name.endsWith('.docx')));});
}
drop('dz-m',fs=>{if(fs[0]){mf=fs[0];renderM();chk();}});
drop('dz-e',fs=>{fs.forEach(f=>ef.push({file:f,id:nid++}));renderE();chk();});
document.getElementById('in-m').onchange=e=>{if(e.target.files[0]){mf=e.target.files[0];renderM();chk();}};
document.getElementById('in-e').onchange=e=>{[...e.target.files].forEach(f=>ef.push({file:f,id:nid++}));renderE();chk();};

function addLog(txt,cls=''){
  const p=document.getElementById('log');p.classList.add('on');
  const d=document.createElement('div');if(cls)d.className=cls;d.textContent=txt;
  p.appendChild(d);p.scrollTop=p.scrollHeight;
}
function bar(pct,lbl){
  document.getElementById('prog').classList.add('on');
  document.getElementById('bar').style.width=pct+'%';
  document.getElementById('prog-lbl').textContent=lbl;
}

document.getElementById('btn').onclick=async()=>{
  const btn=document.getElementById('btn');
  ['log','prog','done'].forEach(id=>{
    const el=document.getElementById(id);
    el.classList.remove('on');
    if(id==='log')el.innerHTML='';
  });
  btn.classList.add('busy');btn.disabled=true;dlId=null;

  const name=(document.getElementById('out').value.trim()||'merged_output').replace(/\.docx$/i,'')+'.docx';
  const fd=new FormData();
  fd.append('master',mf,mf.name);
  ef.forEach(({file})=>fd.append('edited',file,file.name));
  fd.append('output_name',name);

  bar(15,`Uploading ${1+ef.length} file(s)…`);
  try{
    const resp=await fetch('/merge',{method:'POST',body:fd});
    bar(80,'Finalising comments…');
    const data=await resp.json();
    bar(100,'Done');
    (data.log||[]).forEach(l=>{
      addLog(l,l.startsWith('  OK')?'ok':l.startsWith('  ERR')?'er':'inf');
    });
    if(data.ok){dlId=data.download_id;document.getElementById('done').classList.add('on');}
    else addLog('ERROR: '+(data.error||'Unknown'),'er');
  }catch(e){addLog('Network error: '+e.message,'er');}
  btn.classList.remove('busy');btn.disabled=false;
};

document.getElementById('dl').onclick=()=>{if(dlId)window.location='/download/'+dlId;};
</script>
</body>
</html>"""


@app.route("/")
def index():
    return render_template_string(HTML)


@app.route("/merge", methods=["POST"])
def merge():
    tmp_dir = None
    try:
        master_file  = request.files.get("master")
        edited_files = request.files.getlist("edited")
        output_name  = request.form.get("output_name", "merged_output.docx")

        if not master_file:
            return jsonify(ok=False, error="No master file uploaded.")
        if not edited_files:
            return jsonify(ok=False, error="No segment files uploaded.")

        tmp_dir = tempfile.mkdtemp(prefix="rcd_")
        master_path = os.path.join(tmp_dir, master_file.filename)
        master_file.save(master_path)

        edited_paths = []
        for f in edited_files:
            p = os.path.join(tmp_dir, f.filename)
            f.save(p)
            edited_paths.append(p)

        output_path = os.path.join(tmp_dir, output_name)

        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            dm.DocxMerger(master_path, edited_paths, output_path).merge()

        log_lines = buf.getvalue().splitlines()

        download_id = str(uuid.uuid4())
        final_path  = os.path.join(tempfile.gettempdir(), f"rcd_{download_id}.docx")
        shutil.move(output_path, final_path)
        DOWNLOADS[download_id] = (final_path, output_name)

        return jsonify(ok=True, download_id=download_id, log=log_lines)

    except Exception as e:
        lines = [f"EXCEPTION: {e}"] + traceback.format_exc().splitlines()
        return jsonify(ok=False, error=str(e), log=lines)

    finally:
        if tmp_dir:
            shutil.rmtree(tmp_dir, ignore_errors=True)


@app.route("/download/<download_id>")
def download(download_id):
    if download_id not in DOWNLOADS:
        return "File not found or already downloaded. Please run the merge again.", 404
    path, filename = DOWNLOADS.pop(download_id)
    if not os.path.exists(path):
        return "File has expired. Please run the merge again.", 404
    resp = send_file(path, as_attachment=True, download_name=filename)
    @resp.call_on_close
    def cleanup():
        try: os.remove(path)
        except Exception: pass
    return resp


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
