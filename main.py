"""aibuild AI 工作流实验站 v1 — 零依赖，只用 Python 标准库。
Wispbyte 免费服务器（512MB / 1GB，Python 3.14），GitHub 推送自动部署。
端口读取 SERVER_PORT / PORT 环境变量，默认 9476。
工具页的清洗在浏览器本地完成，数据不上传服务器。
"""
import json, os, re, threading, time, urllib.request, urllib.error
from collections import Counter
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

START = time.time()
EXPERIMENTS = [
    "把一个每周重复的报表步骤，交给 AI 先做草稿",
    "用免费额度调一次大模型，把结果记下来",
    "把一段会议纪要变成待办清单",
    "让 AI 对比两个方案，写清各自代价",
    "做一个小脚本，自动整理一份表格",
    "把今天学到的一个 AI 概念，写成三句话",
    "复盘：这周哪个实验最值得继续？",
]

def today_experiment():
    return EXPERIMENTS[int(time.time() // 86400) % len(EXPERIMENTS)]

STYLE = """body{font-family:system-ui,sans-serif;margin:0;background:#0f1420;color:#e8ecf4}
main{max-width:640px;margin:0 auto;padding:40px 24px}
h1{font-size:28px;margin:0 0 8px}.sub{color:#9aa7bd;margin:0 0 28px}
.card{background:#1a2233;border:1px solid #2a3550;border-radius:16px;padding:20px;margin-bottom:16px}
.card p{margin:0;line-height:1.7}.tag{color:#7dd3a8;font-size:13px;letter-spacing:.1em}
.foot{color:#67748c;font-size:13px;margin-top:24px;line-height:1.7}
a{color:#7dd3a8}textarea{width:100%;box-sizing:border-box;background:#0f1420;color:#e8ecf4;
border:1px solid #2a3550;border-radius:12px;padding:12px;font-family:monospace;font-size:13px}
button{background:#7dd3a8;color:#0f1420;border:0;border-radius:10px;padding:10px 18px;
font-size:15px;cursor:pointer;margin:12px 8px 0 0}label{display:block;margin:10px 0;color:#c6cfdf}
.stats{color:#9aa7bd;margin-top:14px;line-height:1.7}"""

HOME = """<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>aibuild · AI 工作流实验站</title><style>__STYLE__</style></head>
<body><main><h1>aibuild</h1><p class="sub">AI 工作流实验站 · 第一台免费服务器上的第一个应用</p>
<div class="card"><p class="tag">今天只做一个实验</p><p style="font-size:19px;margin-top:10px">__EXP__</p></div>
<div class="card"><p class="tag">长期项目 · 数据积累中</p>
<p style="font-size:19px;margin-top:10px"><a href="/jobs">AI 岗位行情库</a></p>
<p style="color:#9aa7bd;margin-top:8px">服务器每天自动采集 AI 相关岗位，攒趋势、技能词频和薪资分布，为换工作做真数据参考。数据来源 Remote OK、Arbeitnow 公开接口。</p></div>
<div class="card"><p class="tag">AI 工具 · 主打</p>
<p style="font-size:19px;margin-top:10px"><a href="/ai">纪要变待办 · 报表解读</a></p>
<p style="color:#9aa7bd;margin-top:8px">粘贴会议纪要，AI 提取待办（谁、做什么、什么时候）；粘贴报表数据，AI 解读趋势和异常。由免费大模型驱动。</p></div>
<div class="card"><p class="tag">实验 001 · 已上线</p>
<p style="font-size:19px;margin-top:10px"><a href="/tools/csv">表格清洗小工具</a></p>
<p style="color:#9aa7bd;margin-top:8px">粘贴表格，去空格、去空行、去重复行，导出干净 CSV。数据只在你浏览器里处理，不上传。</p></div>
<div class="card"><p class="tag">实验 002 · 已上线</p>
<p style="font-size:19px;margin-top:10px"><a href="/tools/text">文本整理小工具</a></p>
<p style="color:#9aa7bd;margin-top:8px">会议纪要、聊天记录粘贴进来：去空行、合并多余空格、按行去重、加编号。本地处理，不上传。</p></div>
<div class="card"><p class="tag">实验 003 · 已上线</p>
<p style="font-size:19px;margin-top:10px"><a href="/tools/sum">数据汇总小工具</a></p>
<p style="color:#9aa7bd;margin-top:8px">粘贴订单/报表数据，按某一列分组、汇总另一列的合计、平均、最大最小，不用开 Excel 写公式。本地处理，不上传。</p></div>
<p class="foot">状态：运行中 · 已连续运行 __UPTIME__<br>这里放实验记录和作品，不放账号和密钥。</p>
</main></body></html>"""

CSV_TOOL = """<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>表格清洗 · aibuild</title><style>__STYLE__</style></head>
<body><main><p><a href="/">← aibuild</a></p><h1>表格清洗小工具</h1>
<p class="sub">从 Excel / 表格里复制粘贴进来，或直接粘贴 CSV。清洗在本地完成，不上传。</p>
<textarea id="in" rows="12" placeholder="姓名,城市&#10; 张三 , 上海 &#10;张三,上海&#10;&#10;李四,北京"></textarea>
<label><input type="checkbox" id="trim" checked> 去掉每格首尾空格</label>
<label><input type="checkbox" id="empty" checked> 去掉空行</label>
<label><input type="checkbox" id="dedupe" checked> 去掉重复行（保留第一次出现）</label>
<button onclick="clean()">清洗</button><button onclick="download()">下载 CSV</button>
<p class="stats" id="stats"></p>
<textarea id="out" rows="12" readonly placeholder="清洗结果会出现在这里"></textarea>
<script>
function parse(text){
  const sep = text.includes('\\t') ? '\\t' : ',';
  return text.split(/\\r?\\n/).map(l => l.split(sep));
}
function clean(){
  const rows = parse(document.getElementById('in').value);
  const before = rows.length;
  let out = rows;
  if(document.getElementById('trim').checked)
    out = out.map(r => r.map(c => c.trim()));
  if(document.getElementById('empty').checked)
    out = out.filter(r => r.some(c => c !== ''));
  if(document.getElementById('dedupe').checked){
    const seen = new Set();
    out = out.filter(r => { const k = r.join('\\u0001');
      if(seen.has(k)) return false; seen.add(k); return true; });
  }
  document.getElementById('out').value =
    out.map(r => r.map(c => /[",\\n]/.test(c) ? '"' + c.replace(/"/g,'""') + '"' : c).join(',')).join('\\n');
  document.getElementById('stats').textContent =
    '原来 ' + before + ' 行 → 清洗后 ' + out.length + ' 行，去掉 ' + (before - out.length) + ' 行。';
}
function download(){
  const v = document.getElementById('out').value;
  if(!v){ clean(); }
  const blob = new Blob(['\\ufeff' + document.getElementById('out').value], {type:'text/csv;charset=utf-8'});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = 'cleaned.csv'; a.click();
  URL.revokeObjectURL(a.href);
}
</script></main></body></html>"""


TEXT_TOOL = """<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>文本整理 · aibuild</title><style>__STYLE__</style></head>
<body><main><p><a href="/">← aibuild</a></p><h1>文本整理小工具</h1>
<p class="sub">粘贴会议纪要、聊天记录或名单，整理成干净的逐行文本。本地完成，不上传。</p>
<textarea id="in" rows="12" placeholder="粘贴文本，一行一条"></textarea>
<label><input type="checkbox" id="empty" checked> 去掉空行</label>
<label><input type="checkbox" id="spaces" checked> 合并多余空格、去首尾空格</label>
<label><input type="checkbox" id="dedupe"> 按行去重</label>
<label><input type="checkbox" id="number"> 加编号 1. 2. 3.</label>
<button onclick="clean()">整理</button><button onclick="copyOut()">复制结果</button>
<p class="stats" id="stats"></p>
<textarea id="out" rows="12" readonly placeholder="整理结果会出现在这里"></textarea>
<script>
function clean(){
  let lines = document.getElementById('in').value.split(/\r?\n/);
  const before = lines.length;
  if(document.getElementById('spaces').checked)
    lines = lines.map(l => l.replace(/[ \t\u3000]+/g,' ').trim());
  if(document.getElementById('empty').checked)
    lines = lines.filter(l => l !== '');
  if(document.getElementById('dedupe').checked){
    const seen=new Set();
    lines = lines.filter(l => seen.has(l) ? false : (seen.add(l), true));
  }
  if(document.getElementById('number').checked)
    lines = lines.map((l,i) => (i+1) + '. ' + l);
  document.getElementById('out').value = lines.join('\n');
  document.getElementById('stats').textContent =
    '原来 ' + before + ' 行 → 整理后 ' + lines.length + ' 行。';
}
function copyOut(){
  const o=document.getElementById('out');
  if(!o.value) clean();
  o.select(); document.execCommand('copy');
  document.getElementById('stats').textContent='已复制到剪贴板。';
}
</script></main></body></html>"""


SUM_TOOL = """<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>数据汇总 · aibuild</title><style>__STYLE__</style></head>
<body><main><p><a href="/">← aibuild</a></p><h1>数据汇总小工具</h1>
<p class="sub">粘贴带表头的数据（Excel 复制或 CSV），选分组列和数值列，一键汇总。本地完成，不上传。</p>
<textarea id="in" rows="10" placeholder="渠道,金额&#10;淘宝,1200&#10;京东,800&#10;淘宝,300"></textarea>
<p><button onclick="loadCols()">读取表头</button></p>
<label>按哪列分组 <select id="group"></select></label>
<label>汇总哪列数值 <select id="value"></select></label>
<button onclick="run()">汇总</button><button onclick="download()">下载结果 CSV</button>
<p class="stats" id="stats"></p>
<textarea id="out" rows="12" readonly placeholder="汇总结果会出现在这里"></textarea>
<script>
function rows(){
  const t=document.getElementById('in').value.trim();
  if(!t) return [];
  const sep=t.includes('\t')?'\t':',';
  return t.split(/\r?\n/).map(l=>l.split(sep).map(c=>c.trim()));
}
function loadCols(){
  const r=rows(); if(!r.length){alert('先粘贴数据');return;}
  const head=r[0];
  for(const id of ['group','value']){
    const sel=document.getElementById(id); sel.innerHTML='';
    head.forEach((h,i)=>{const o=document.createElement('option');
      o.value=i;o.textContent=h||('第'+(i+1)+'列');sel.appendChild(o);});
  }
  document.getElementById('value').selectedIndex=Math.min(1,head.length-1);
  document.getElementById('stats').textContent='读到 '+head.length+' 列、'+(r.length-1)+' 行数据，选好列点汇总。';
}
function num(x){return parseFloat(String(x).replace(/[¥$,，\\s]/g,''));}
function run(){
  const r=rows(); if(r.length<2){alert('数据至少要表头加一行');return;}
  if(!document.getElementById('group').options.length) loadCols();
  const g=+document.getElementById('group').value, v=+document.getElementById('value').value;
  const map=new Map(); let bad=0;
  for(const row of r.slice(1)){
    const key=row[g]||'(空)', n=num(row[v]);
    if(isNaN(n)){bad++;continue;}
    if(!map.has(key)) map.set(key,{count:0,sum:0,max:-Infinity,min:Infinity});
    const a=map.get(key); a.count++; a.sum+=n;
    a.max=Math.max(a.max,n); a.min=Math.min(a.min,n);
  }
  const head=r[0];
  const lines=[[head[g]||'分组','行数','合计','平均','最大','最小'].join(',')];
  let total=0;
  [...map.entries()].sort((a,b)=>b[1].sum-a[1].sum).forEach(([k,a])=>{
    total+=a.sum;
    lines.push([k,a.count,a.sum.toFixed(2),(a.sum/a.count).toFixed(2),a.max,a.min].join(','));
  });
  lines.push(['总计',[...map.values()].reduce((s,a)=>s+a.count,0),total.toFixed(2),'','',''].join(','));
  document.getElementById('out').value=lines.join('\n');
  document.getElementById('stats').textContent='共 '+map.size+' 组，总计 '+total.toFixed(2)+(bad?'，跳过 '+bad+' 行非数字':'')+'。';
}
function download(){
  if(!document.getElementById('out').value) run();
  const blob=new Blob(['\ufeff'+document.getElementById('out').value],{type:'text/csv;charset=utf-8'});
  const a=document.createElement('a');a.href=URL.createObjectURL(blob);
  a.download='summary.csv';a.click();URL.revokeObjectURL(a.href);
}
</script></main></body></html>"""


AI_PAGE = """<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>AI 工具 · aibuild</title><style>__STYLE__</style></head>
<body><main><p><a href="/">← aibuild</a></p><h1>AI 工具</h1>
<p class="sub">选模式，粘贴内容，AI 处理。内容会发送给免费大模型处理，不要粘贴账号、密码等敏感信息。</p>
<label><input type="radio" name="mode" value="todo" checked> 纪要变待办</label>
<label><input type="radio" name="mode" value="report"> 报表解读</label>
<textarea id="in" rows="12" placeholder="粘贴会议纪要，或报表数据（带表头）"></textarea>
<button id="btn" onclick="run()">开始处理</button>
<p class="stats" id="stats"></p>
<textarea id="out" rows="16" readonly placeholder="结果会出现在这里"></textarea>
<script>
async function run(){
  const text=document.getElementById('in').value.trim();
  if(!text){alert('先粘贴内容');return;}
  const mode=document.querySelector('input[name=mode]:checked').value;
  const btn=document.getElementById('btn'), st=document.getElementById('stats');
  btn.disabled=true; st.textContent='AI 处理中，免费模型可能要等十几秒…';
  try{
    const r=await fetch('/api/ai',{method:'POST',headers:{'Content-Type':'application/json'},
      body:JSON.stringify({mode,text:text.slice(0,8000)})});
    const d=await r.json();
    if(d.ok){document.getElementById('out').value=d.result;st.textContent='完成（模型 '+d.model+'）';}
    else{st.textContent='失败：'+d.error;}
  }catch(e){st.textContent='失败：网络错误 '+e;}
  btn.disabled=false;
}
</script></main></body></html>"""

PROMPTS = {
    "todo": "你是会议纪要整理助手。把下面的纪要整理成待办清单：每条写清【谁】【做什么】【截止时间，没写就标未定】，按截止时间排序；最后单列一节「需要确认的模糊点」。只输出清单，不要客套话。\n\n纪要：\n",
    "report": "你是数据分析助手。解读下面的报表数据：先用三句话说清整体情况，再列出明显趋势、异常值和可能原因，最后给三条下一步建议。数字要引用原文，不要编造。\n\n数据：\n",
}
MODELS = ["deepseek/deepseek-chat-v3-0324:free", "google/gemini-2.0-flash-exp:free",
          "meta-llama/llama-3.3-70b-instruct:free"]

def call_ai(mode, text):
    key = os.environ.get("OPENROUTER_API_KEY", "").strip()
    if not key:
        return {"ok": False, "error": "服务器还没配置模型密钥，请联系管理员在面板环境变量里设置 OPENROUTER_API_KEY"}
    prompt = PROMPTS.get(mode, PROMPTS["todo"]) + text
    last = ""
    for model in MODELS:
        try:
            req = urllib.request.Request(
                "https://openrouter.ai/api/v1/chat/completions",
                data=json.dumps({"model": model,
                                 "messages": [{"role": "user", "content": prompt}]}).encode(),
                headers={"Authorization": "Bearer " + key,
                         "Content-Type": "application/json",
                         "HTTP-Referer": "https://aibuild.wispbyte.app",
                         "X-Title": "aibuild"})
            with urllib.request.urlopen(req, timeout=60) as resp:
                d = json.loads(resp.read())
            result = d["choices"][0]["message"]["content"].strip()
            if result:
                return {"ok": True, "result": result, "model": model}
            last = "模型返回为空"
        except Exception as e:
            last = str(e)[:200]
    return {"ok": False, "error": "免费模型暂时不可用：" + last}


# ---------- AI 岗位行情库 ----------
JOBS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "jobs.json")
AI_WORDS = ["ai", "machine learning", "llm", "data scientist", "data analyst",
            "prompt", "agent", "nlp", "deep learning", "ml engineer", "genai"]
SKILLS = ["python", "sql", "llm", "rag", "agent", "prompt", "pytorch", "tensorflow",
          "langchain", "openai", "excel", "tableau", "power bi", "spark", "docker",
          "kubernetes", "aws", "azure", "gcp", "api", "automation", "nlp", "computer vision"]

def load_jobs():
    try:
        with open(JOBS_FILE, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"jobs": {}, "last_run": None, "runs": 0}

def save_jobs(db):
    tmp = JOBS_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(db, f, ensure_ascii=False)
    os.replace(tmp, JOBS_FILE)

def fetch_json(url):
    req = urllib.request.Request(url, headers={"User-Agent": "aibuild-jobs/1.0"})
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.loads(r.read())

def is_ai(text):
    t = " " + text.lower() + " "
    return any(w in t for w in AI_WORDS)

def collect_jobs():
    db = load_jobs()
    added = 0
    try:
        for j in fetch_json("https://remoteok.com/api")[1:]:
            title = j.get("position", "")
            tags = " ".join(j.get("tags") or [])
            if not is_ai(title + " " + tags):
                continue
            key = "remoteok-" + str(j.get("id"))
            if key not in db["jobs"]:
                db["jobs"][key] = {"title": title, "company": j.get("company", ""),
                    "tags": j.get("tags") or [], "salary_min": j.get("salary_min") or 0,
                    "salary_max": j.get("salary_max") or 0, "url": j.get("url", ""),
                    "source": "Remote OK", "first_seen": time.strftime("%Y-%m-%d")}
                added += 1
    except Exception as e:
        print("remoteok collect failed:", e, flush=True)
    try:
        for j in fetch_json("https://www.arbeitnow.com/api/job-board-api").get("data", []):
            title = j.get("title", "")
            tags = " ".join(j.get("tags") or [])
            if not is_ai(title + " " + tags):
                continue
            key = "arbeitnow-" + str(j.get("slug"))
            if key not in db["jobs"]:
                db["jobs"][key] = {"title": title, "company": j.get("company_name", ""),
                    "tags": j.get("tags") or [], "salary_min": 0, "salary_max": 0,
                    "url": j.get("url", ""), "source": "Arbeitnow",
                    "first_seen": time.strftime("%Y-%m-%d")}
                added += 1
    except Exception as e:
        print("arbeitnow collect failed:", e, flush=True)
    db["last_run"] = time.strftime("%Y-%m-%d %H:%M")
    db["runs"] = db.get("runs", 0) + 1
    save_jobs(db)
    print(f"jobs collected: +{added}, total {len(db['jobs'])}", flush=True)
    return added

def collector_loop():
    while True:
        try:
            collect_jobs()
        except Exception as e:
            print("collect error:", e, flush=True)
        time.sleep(6 * 3600)

def jobs_page():
    db = load_jobs()
    jobs = list(db["jobs"].values())
    skill_count = Counter()
    for j in jobs:
        text = (j["title"] + " " + " ".join(j["tags"])).lower()
        for sk in SKILLS:
            if sk in text:
                skill_count[sk] += 1
    by_day = Counter(j["first_seen"] for j in jobs)
    salaries = [j["salary_max"] for j in jobs if j.get("salary_max")]
    avg_sal = f"${sum(salaries)//len(salaries):,}" if salaries else "暂无"
    top_skills = "".join(f"<p>{k} · {v} 个岗位</p>" for k, v in skill_count.most_common(10)) or "<p>暂无</p>"
    days = "".join(f"<p>{d} · 新增 {by_day[d]} 个</p>" for d in sorted(by_day)[-14:]) or "<p>暂无</p>"
    recent = "".join(
        f'<p><a href="{j["url"]}">{j["title"]}</a> · {j["company"]} · {j["source"]}</p>'
        for j in sorted(jobs, key=lambda x: x["first_seen"], reverse=True)[:15]) or "<p>暂无</p>"
    return f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>AI 岗位行情库 · aibuild</title><style>{STYLE}</style></head>
<body><main><p><a href="/">← aibuild</a></p><h1>AI 岗位行情库</h1>
<p class="sub">服务器每 6 小时自动采集一次 AI 相关岗位，数据越攒越有参考价值。来源：<a href="https://remoteok.com">Remote OK</a>、Arbeitnow 公开接口。</p>
<div class="card"><p class="tag">总览</p>
<p style="font-size:19px;margin-top:10px">已积累 {len(jobs)} 个 AI 岗位</p>
<p style="color:#9aa7bd;margin-top:8px">采集 {db.get('runs',0)} 次 · 最近采集 {db.get('last_run') or '暂无'} · 有薪资岗位的平均上限 {avg_sal}/年</p></div>
<div class="card"><p class="tag">技能词频 Top 10</p><div style="margin-top:10px;line-height:1.9">{top_skills}</div></div>
<div class="card"><p class="tag">每日新增</p><div style="margin-top:10px;line-height:1.9">{days}</div></div>
<div class="card"><p class="tag">最近岗位</p><div style="margin-top:10px;line-height:1.9">{recent}</div></div>
</main></body></html>"""

class Handler(BaseHTTPRequestHandler):
    def do_GET(self):
        up = int(time.time() - START)
        if self.path == "/health":
            body = json.dumps({"ok": True, "app": "aibuild", "version": 5,
                               "uptime_seconds": up}).encode()
            ctype = "application/json"
        elif self.path.rstrip("/") == "/jobs":
            body = jobs_page().encode()
            ctype = "text/html; charset=utf-8"
        elif self.path.rstrip("/") == "/ai":
            body = AI_PAGE.replace("__STYLE__", STYLE).encode()
            ctype = "text/html; charset=utf-8"
        elif self.path.rstrip("/") == "/tools/sum":
            body = SUM_TOOL.replace("__STYLE__", STYLE).encode()
            ctype = "text/html; charset=utf-8"
        elif self.path.rstrip("/") == "/tools/text":
            body = TEXT_TOOL.replace("__STYLE__", STYLE).encode()
            ctype = "text/html; charset=utf-8"
        elif self.path.rstrip("/") == "/tools/csv":
            body = CSV_TOOL.replace("__STYLE__", STYLE).encode()
            ctype = "text/html; charset=utf-8"
        else:
            h, m = up // 3600, (up % 3600) // 60
            body = (HOME.replace("__STYLE__", STYLE)
                    .replace("__EXP__", today_experiment())
                    .replace("__UPTIME__", f"{h} 小时 {m} 分钟" if h else f"{m} 分钟")).encode()
            ctype = "text/html; charset=utf-8"
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)
    def do_POST(self):
        if self.path.rstrip("/") != "/api/ai":
            self.send_response(404); self.end_headers(); return
        try:
            n = min(int(self.headers.get("Content-Length", 0)), 20000)
            data = json.loads(self.rfile.read(n) or b"{}")
            out = call_ai(data.get("mode", "todo"), str(data.get("text", ""))[:8000])
        except Exception as e:
            out = {"ok": False, "error": str(e)[:200]}
        body = json.dumps(out, ensure_ascii=False).encode()
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)
    def log_message(self, *a):
        pass

if __name__ == "__main__":
    port = int(os.environ.get("SERVER_PORT") or os.environ.get("PORT") or 9476)
    threading.Thread(target=collector_loop, daemon=True).start()
    print(f"aibuild listening on 0.0.0.0:{port}", flush=True)
    ThreadingHTTPServer(("0.0.0.0", port), Handler).serve_forever()
