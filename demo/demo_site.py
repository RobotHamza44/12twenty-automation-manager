"""
A tiny stand-in for the 12twenty admin site, so the real scripts can run offline.

It only copies the page structure the scripts rely on (field labels, class names,
the Load More button, the Application Closed badge). It is not 12twenty's code or
design. Edits are kept in the browser tab and disappear when the tab closes.
"""
import json
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from sample_data import COMPANIES, FUNCTIONS, GROUPS, INDUSTRIES

PAGE = r"""<!doctype html><html lang="en"><head><meta charset="utf-8"><title>Demo careers site (made-up data)</title>
<style>
body{margin:0;font:15px/1.5 system-ui,sans-serif;color:#22303c;background:#f3f5f7}
.top{background:#1f4e5f;color:#fff;padding:14px 28px}.wrap{max-width:980px;margin:24px auto;background:#fff;padding:24px 28px;border-radius:6px}
table{width:100%;border-collapse:collapse}td{padding:10px;border-top:1px solid #dde3e8}a{color:#17657d;cursor:pointer}
.badge{background:#8a3b2d;color:#fff;border-radius:4px;padding:2px 8px;font-size:12px}input:not([type=checkbox]){padding:8px;width:280px}
button{padding:8px 14px;border:1px solid #b8c4cc;background:#fff;border-radius:4px;cursor:pointer}.btn-school{background:#1f4e5f;color:#fff}
.form-group{margin:18px 0}.control-label{display:block;font-weight:600;margin-bottom:6px}select{display:none}
ul{list-style:none;margin:4px 0;padding:8px;border:1px solid #b8c4cc;max-width:420px}[hidden]{display:none!important}
</style></head><body><div class="top">Demo careers site. All employers and postings are made up.</div><div class="wrap" id="app"></div>
<script>
const SEED=__DATA__,KEY='demo-site';
const db=JSON.parse(sessionStorage.getItem(KEY)||'null')||SEED.companies;
const save=()=>sessionStorage.setItem(KEY,JSON.stringify(db));
const app=document.getElementById('app'),allJobs=()=>db.flatMap(c=>c.jobs.map(j=>({c,j})));
const esc=s=>String(s).replace(/[&<>"]/g,m=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[m]));

// A multi-select dropdown shaped like the bootstrap one the real site uses.
function multi(label,options,selected,selectId){
  return `<div class="form-group"><label class="control-label">${label}</label>
  <select multiple ${selectId?`id="${selectId}"`:''}>${options.map(o=>`<option ${selected.includes(o)?'selected':''}>${esc(o)}</option>`).join('')}</select>
  <div><button type="button" class="multiselect dropdown-toggle" aria-expanded="false"></button>
  <ul hidden><li class="multiselect-item filter"><input aria-label="Filter options"></li>
  <li class="multiselect-item multiselect-all"><label class="checkbox"><input type="checkbox"> Select all</label></li>
  ${options.map(o=>`<li><label class="checkbox"><input type="checkbox" name="multiselect" value="${esc(o)}"> ${esc(o)}</label></li>`).join('')}</ul></div></div>`;
}
function wire(root){
  root.querySelectorAll('.form-group').forEach(g=>{
    const sel=g.querySelector('select'),btn=g.querySelector('button'),ul=g.querySelector('ul');
    const boxes=[...g.querySelectorAll('input[name=multiselect]')],all=g.querySelector('.multiselect-all input'),filter=g.querySelector('.filter input');
    const show=()=>{const on=[...sel.options].filter(o=>o.selected).map(o=>o.text);btn.textContent=on.join(', ')||'None selected';boxes.forEach(b=>b.checked=on.includes(b.value));all.checked=on.length===boxes.length};
    btn.onclick=()=>{ul.hidden=!ul.hidden;btn.setAttribute('aria-expanded',String(!ul.hidden))};
    boxes.forEach((b,i)=>b.onchange=()=>{sel.options[i].selected=b.checked;show()});
    all.onchange=()=>{[...sel.options].forEach(o=>o.selected=all.checked);show()};
    filter.oninput=()=>boxes.forEach(b=>b.closest('li').hidden=!b.value.toLowerCase().includes(filter.value.toLowerCase()));
    show();
  });
}
const picked=(root,i)=>[...root.querySelectorAll('select')[i].selectedOptions].map(o=>o.text);

function companies(){
  app.innerHTML=`<h1>Employers</h1><label for="q">Employer Name</label> <input id="q"><table><tbody id="rows"></tbody></table>`;
  q.onkeydown=e=>{if(e.key!=='Enter')return;const t=q.value.trim().toLowerCase();
    rows.innerHTML=db.filter(c=>c.name.toLowerCase().includes(t)).map(c=>`<tr><td class="table-primary-col"><a href="/Companies#/Companies/${c.id}">${esc(c.name)}</a></td><td>${c.jobs.length} postings</td></tr>`).join('')||'<tr><td>No employers found</td></tr>'};
}
function company(c){
  let shown=5;
  app.innerHTML=`<div id="company-profile-page"><tt-company-header><h1>${esc(c.name)}</h1><tt-action-dropdown><button type="button" id="opt" aria-label="Options">⋯</button>
  <ul id="menu" hidden><li><a href="/Companies#/Companies/${c.id}/edit">Edit</a></li></ul></tt-action-dropdown></tt-company-header>
  <p>Industry: ${esc(c.industries.join(', ')||'None')}</p><button type="button" id="tab">OCI and Job Listings</button><div id="jobPostingsContent" hidden></div></div>`;
  opt.onclick=()=>menu.hidden=!menu.hidden;
  const draw=()=>jobPostingsContent.innerHTML=`<table>${c.jobs.slice(0,shown).map(j=>`<tr><td><a href="/jobPostings#/jobPostings/${j.id}?p=false">${esc(j.title)}</a></td><td>${j.closed?'<span class="badge application-closed">Application Closed</span>':'Open'}</td><td>${j.age}</td><td>${j.date}</td></tr>`).join('')}</table>${shown<c.jobs.length?'<button class="btn btn-default" ng-click="$ctrl.loadMore()">Load more results...</button>':''}`;
  jobPostingsContent.onclick=e=>{if(e.target.matches('[ng-click]')){shown+=5;draw()}};
  tab.onclick=()=>{jobPostingsContent.hidden=false;draw()};
}
function companyEdit(c){
  app.innerHTML=`<div id="company-edit-page"><div class="header"><h1>Edit ${esc(c.name)}</h1><button type="button" class="btn-school">Save</button></div><form>
  ${multi('Industry *',SEED.industries,c.industries)}${multi('Secondary Industry',SEED.industries,c.secondary)}</form></div>`;
  wire(app);app.querySelector('.btn-school').onclick=()=>{c.industries=picked(app,0);c.secondary=picked(app,1);save();location.hash=`#/Companies/${c.id}`};
}
function jobPage({c,j}){
  app.innerHTML=`<div class="entity-detail-alerts-container"><a href="/jobPostings#/jobPostings/${j.id}/edit/">Edit</a></div><h1>${esc(j.title)}</h1><p>${esc(c.name)} ${j.date}</p>
  <p>Function: ${esc(j.functions.join(', ')||'None')}</p><p>Student groups: ${esc(j.groups.join(', '))}</p>`;
}
function jobEdit({c,j}){
  app.innerHTML=`<div id="edit-job-posting-page"><h1>Edit ${esc(j.title)}</h1><p>${esc(c.name)}</p>${multi('Job Function',SEED.functions,j.functions,'FunctionIds')}
  <tt-entity-visibility-input>${multi('Visible to',SEED.groups,j.groups)}</tt-entity-visibility-input>${multi('Industry',SEED.industries,j.industries)}
  <button type="button" class="btn-school" tt-click="editPostingCtrl.saveDraft()">Save</button></div>`;
  wire(app);app.querySelector('.btn-school').onclick=()=>{j.functions=picked(app,0);j.groups=picked(app,1);j.industries=picked(app,2);save();location.hash=`#/jobPostings/${j.id}`};
}
function route(){
  const [,kind,id,edit]=location.hash.split('?')[0].split('/');
  if(kind==='jobPostings'){const hit=allJobs().find(x=>x.j.id==id);if(hit)return edit?jobEdit(hit):jobPage(hit)}
  if(kind==='Companies'&&id){const c=db.find(x=>x.id==id);if(c)return edit?companyEdit(c):company(c)}
  companies();
}
addEventListener('hashchange',route);route();
</script></body></html>"""


class DemoSite(BaseHTTPRequestHandler):
    def do_GET(self):
        data = {"companies": COMPANIES, "functions": FUNCTIONS, "industries": INDUSTRIES, "groups": GROUPS}
        body = PAGE.replace("__DATA__", json.dumps(data)).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *args):
        return


def make_server(port: int) -> ThreadingHTTPServer:
    return ThreadingHTTPServer(("127.0.0.1", port), DemoSite)
