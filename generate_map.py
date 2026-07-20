# -*- coding: utf-8 -*-
"""
录取去向星图 - 手写精致 HTML 版本。
读 Excel -> 大学匹配城市 -> 生成自包含 HTML（深墨蓝星图主题，本地JS离线可用）。
标签缩放自适应：默认显示「城市·人数」，放大到阈值后自动展开同学姓名。
后续补充数据后，双击「重新生成地图.bat」即可重新生成并自动 git 提交版本。
"""
import openpyxl
import json
import os
from collections import defaultdict

import pyecharts  # 仅用于读取自带的城市坐标库

# ---------- 城市坐标 ----------
COORD_PATH = os.path.join(
    os.path.dirname(pyecharts.__file__), "datasets", "city_coordinates.json"
)
with open(COORD_PATH, encoding="utf-8") as f:
    COORDS = json.load(f)
KNOWN_CITIES = list(COORDS.keys())

# ---------- 大学 -> 城市 映射 ----------
UNI_TO_CITY = {
    "陆军军医大学": "重庆", "武汉理工大学": "武汉", "对外经济贸易大学": "北京",
    "西北农林科技大学": "咸阳", "中国海洋大学": "青岛", "贵州大学": "贵阳",
    "武汉大学": "武汉", "华东师范大学": "上海", "中国传媒大学": "北京",
    "台州学院": "台州", "江西财经大学": "南昌", "北京交通大学": "北京",
    "吉林大学": "长春", "厦门大学马来西亚分校": "__OVERSEAS__",
    "桂林电子科技大学": "桂林", "浙江传媒学院": "杭州", "中国政法大学": "北京",
    "丽水学院": "丽水", "暨南大学": "广州", "西南大学": "重庆",
    "哈尔滨工业大学（深圳）": "深圳", "哈尔滨工业大学(深圳)": "深圳",
    "奥克兰大学": "__OVERSEAS__", "西安电子科技大学": "西安",
    # 常见高校扩展
    "北京大学": "北京", "清华大学": "北京", "复旦大学": "上海", "上海交通大学": "上海",
    "浙江大学": "杭州", "南京大学": "南京", "中山大学": "广州", "华南理工大学": "广州",
    "四川大学": "成都", "电子科技大学": "成都", "西安交通大学": "西安", "西北工业大学": "西安",
    "哈尔滨工业大学": "哈尔滨", "南开大学": "天津", "天津大学": "天津",
    "山东大学": "济南", "厦门大学": "厦门", "东南大学": "南京", "中南大学": "长沙",
    "湖南大学": "长沙", "重庆大学": "重庆", "大连理工大学": "大连", "东北大学": "沈阳",
    "兰州大学": "兰州", "同济大学": "上海", "北京航空航天大学": "北京", "北京理工大学": "北京",
    "中央财经大学": "北京", "北京师范大学": "北京", "中央民族大学": "北京",
    "中国农业大学": "北京", "北京邮电大学": "北京", "华中科技大学": "武汉",
    "中南财经政法大学": "武汉", "武汉科技大学": "武汉", "南昌大学": "南昌",
    "华东理工大学": "上海", "东华大学": "上海", "上海财经大学": "上海", "上海大学": "上海",
    "深圳大学": "深圳", "苏州大学": "苏州", "郑州大学": "郑州", "福州大学": "福州",
    "云南大学": "昆明", "广西大学": "南宁", "新疆大学": "乌鲁木齐", "内蒙古大学": "呼和浩特",
    "山西大学": "太原", "西北大学": "西安", "长安大学": "西安", "陕西师范大学": "西安",
    "河海大学": "南京", "南京师范大学": "南京", "南京航空航天大学": "南京",
    "南京理工大学": "南京", "合肥工业大学": "合肥", "中国科学技术大学": "合肥",
    "安徽大学": "合肥", "浙江工业大学": "杭州", "杭州电子科技大学": "杭州",
    "山东大学威海分校": "威海", "哈尔滨工业大学（威海）": "威海", "哈尔滨工业大学(威海)": "威海",
    "中国石油大学": "青岛", "中国地质大学": "武汉", "中国矿业大学": "徐州",
    "中国药科大学": "南京", "北京林业大学": "北京", "北京科技大学": "北京",
    "北京化工大学": "北京", "北京工业大学": "北京", "首都师范大学": "北京",
    "首都经济贸易大学": "北京", "对外经贸大学": "北京", "上海纽约大学": "上海",
    "昆山杜克大学": "昆山", "宁波大学": "宁波", "温州大学": "温州",
    "江西师范大学": "南昌", "华东交通大学": "南昌", "南昌航空大学": "南昌",
    "江西理工大学": "赣州", "东华理工大学": "抚州",
}


def map_uni_to_city(uni: str):
    uni = uni.strip()
    if uni in UNI_TO_CITY:
        return UNI_TO_CITY[uni]
    matched = [c for c in KNOWN_CITIES if c in uni]
    if matched:
        return max(matched, key=len)
    return None


# ---------- 读 Excel ----------
SRC = r"C:\Users\Sheldon\Downloads\录取结果汇总.xlsx"
wb = openpyxl.load_workbook(SRC, data_only=True)
ws = wb.active
rows = list(ws.iter_rows(values_only=True))[1:]

city_students = defaultdict(list)
overseas = []
unmapped = []

for row in rows:
    if not row:
        continue
    name = row[0]
    uni = row[1] if len(row) > 1 else None
    if not name or not uni:
        continue
    name, uni = str(name).strip(), str(uni).strip()
    city = map_uni_to_city(uni)
    if city == "__OVERSEAS__":
        overseas.append((name, uni))
    elif city is None:
        unmapped.append((name, uni))
    elif city not in COORDS:
        unmapped.append((name, uni + " [坐标缺失]"))
    else:
        city_students[city].append((name, uni))

total_inland = sum(len(v) for v in city_students.values())
total_all = total_inland + len(overseas) + len(unmapped)
max_count = max((len(ss) for ss in city_students.values()), default=1)
top_city = max(city_students.items(), key=lambda x: len(x[1]))[0] if city_students else "-"

print(f"国内 {total_inland} 人 / {len(city_students)} 城, 海外 {len(overseas)}, 未映射 {len(unmapped)}")

# ---------- echarts 散点数据 ----------
scatter_data = []
for city, ss in city_students.items():
    lng, lat = COORDS[city]
    count = len(ss)
    detail = f"{count} 人<br/>" + "<br/>".join(f"{n}（{u}）" for n, u in ss)
    scatter_data.append({
        "name": city,
        "value": [lng, lat, count],
        "detail": detail,
        "people": [n for n, u in ss],
        # Dense eastern destinations open left; central/western ones open right.
        # Splitting the two groups gives shiftY room to resolve nearby labels.
        "label": {"position": "left" if lng >= 114.5 else "right"},
    })
data_json = json.dumps(scatter_data, ensure_ascii=False)


def esc(s):
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


# ---------- 详情卡片 ----------
detail_cards = []
for city, ss in sorted(city_students.items(), key=lambda x: -len(x[1])):
    people = "".join(
        f"<li><span class='name'>{esc(n)}</span><span class='uni'>{esc(u)}</span></li>"
        for n, u in ss
    )
    detail_cards.append(
        f'<div class="city-card"><div class="city-head">'
        f'<span class="city-name">{esc(city)}</span>'
        f'<span class="city-count">{len(ss)} 人</span></div>'
        f'<ul class="people">{people}</ul></div>'
    )
if overseas:
    people = "".join(
        f"<li><span class='name'>{esc(n)}</span><span class='uni'>{esc(u)}</span></li>"
        for n, u in overseas
    )
    detail_cards.append(
        f'<div class="city-card overseas"><div class="city-head">'
        f'<span class="city-name">海外</span>'
        f'<span class="city-count">{len(overseas)} 人</span></div>'
        f'<ul class="people">{people}</ul></div>'
    )
details_html = "".join(detail_cards)

warn = ""
if unmapped:
    warn = '<div class="warn">⚠ 未映射：' + "、".join(f"{esc(n)}-{esc(u)}" for n, u in unmapped) + "</div>"

# ---------- HTML 模板 ----------
HTML = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>去向 · 录取星图</title>
<style>
  :root{
    --bg:#0d1b2a; --bg2:#1b263b; --panel:rgba(27,38,59,.55); --border:#415a77;
    --text:#e0e1dd; --muted:#778da9; --accent:#f4a261; --accent2:#e76f51; --star:#e9c46a;
    --serif:"STSong","Source Han Serif SC","Noto Serif SC","SimSun",serif;
    --sans:"Microsoft YaHei","PingFang SC","Noto Sans SC",sans-serif;
  }
  *{margin:0;padding:0;box-sizing:border-box;}
  html,body{background:var(--bg);color:var(--text);font-family:var(--sans);}
  body{
    background:radial-gradient(ellipse at 50% -10%,#1b263b 0%,#0d1b2a 55%,#050a12 100%);
    min-height:100vh;line-height:1.6;animation:fadeIn .9s ease;
  }
  @keyframes fadeIn{from{opacity:0;transform:translateY(8px);}to{opacity:1;transform:none;}}
  .container{max-width:1240px;margin:0 auto;padding:56px 28px;}

  .hero{display:flex;justify-content:space-between;align-items:flex-end;gap:32px;
    padding-bottom:32px;border-bottom:1px solid var(--border);margin-bottom:40px;}
  .eyebrow{font-size:12px;letter-spacing:.42em;color:var(--accent);margin-bottom:18px;text-transform:uppercase;}
  .hero h1{font-family:var(--serif);font-size:104px;font-weight:700;letter-spacing:.18em;line-height:.95;}
  .hero .subtitle{color:var(--muted);margin-top:18px;font-size:15px;letter-spacing:.05em;}
  .stats{display:flex;gap:36px;}
  .stat{text-align:right;}
  .stat .num{font-family:var(--serif);font-size:44px;font-weight:600;color:var(--accent);line-height:1;}
  .stat .num.small{font-size:26px;}
  .stat .label{font-size:11px;color:var(--muted);margin-top:8px;letter-spacing:.18em;}

  .hint{color:var(--muted);font-size:12px;text-align:right;margin:-28px 0 24px;letter-spacing:.04em;}
  .hint .key{color:var(--accent);}

  .map-wrap{background:var(--panel);border:1px solid var(--border);border-radius:6px;
    padding:10px;margin-bottom:52px;box-shadow:0 8px 40px rgba(0,0,0,.35);}
  #map{width:100%;height:640px;}

  .details h2{font-family:var(--serif);font-size:30px;font-weight:600;letter-spacing:.12em;margin-bottom:6px;}
  .details .h2-sub{font-family:var(--sans);font-size:13px;color:var(--muted);letter-spacing:.12em;margin-bottom:26px;}
  .city-list{display:grid;grid-template-columns:repeat(auto-fill,minmax(290px,1fr));gap:16px;}
  .city-card{background:var(--panel);border:1px solid var(--border);border-radius:6px;
    padding:18px 20px;transition:border-color .25s,transform .25s,box-shadow .25s;}
  .city-card:hover{border-color:var(--accent);transform:translateY(-3px);box-shadow:0 6px 24px rgba(244,162,97,.12);}
  .city-card.overseas{border-color:rgba(231,111,81,.5);}
  .city-head{display:flex;justify-content:space-between;align-items:baseline;
    padding-bottom:10px;margin-bottom:8px;border-bottom:1px solid var(--border);}
  .city-name{font-family:var(--serif);font-size:21px;font-weight:600;letter-spacing:.04em;}
  .city-count{font-size:12px;color:var(--accent);background:rgba(244,162,97,.13);padding:3px 11px;border-radius:12px;}
  .people{list-style:none;}
  .people li{display:flex;justify-content:space-between;gap:10px;font-size:14px;padding:4px 0;}
  .people .name{color:var(--text);}
  .people .uni{color:var(--muted);font-size:12px;text-align:right;}

  .warn{color:var(--accent2);margin-top:24px;font-size:13px;}
  footer{text-align:center;color:var(--muted);font-size:12px;margin-top:72px;padding-top:26px;
    border-top:1px solid var(--border);letter-spacing:.1em;font-family:var(--serif);}

  @media (max-width:768px){
    .hero{flex-direction:column;align-items:flex-start;}
    .hero h1{font-size:68px;}
    .stats{gap:24px;flex-wrap:wrap;}
    #map{height:440px;}
  }
  @media (prefers-reduced-motion:reduce){
    body{animation:none;} .city-card{transition:none;}
  }
</style>
</head>
<body>
<div class="container">
  <header class="hero">
    <div>
      <div class="eyebrow">2026 届 · 录取去向</div>
      <h1>去向</h1>
      <div class="subtitle">每一颗星，是一个人的下一站</div>
    </div>
    <div class="stats">
      <div class="stat"><div class="num">__TOTAL__</div><div class="label">同学</div></div>
      <div class="stat"><div class="num">__CITIES__</div><div class="label">城市</div></div>
      <div class="stat"><div class="num">__OVERSEAS__</div><div class="label">海外</div></div>
      <div class="stat"><div class="num small">__TOP__</div><div class="label">最多去向</div></div>
    </div>
  </header>

  <div class="hint">滚轮缩放地图，放大后自动展开每个点的同学姓名 · <span class="key">悬停</span>查看录取院校</div>

  <div class="map-wrap"><div id="map"></div></div>

  <section class="details">
    <h2>录取明细</h2>
    <div class="h2-sub">按城市 · 人数降序</div>
    <div class="city-list">__DETAILS__</div>
    __WARN__
  </section>

  <footer>毕业快乐 · 山高水长</footer>
</div>

<script src="assets/v6/echarts.min.js"></script>
<script src="assets/v6/maps/china.js"></script>
<script>
var scatterData = __DATA_JSON__;
scatterData.forEach(function(item){
  if(!Array.isArray(item.people)){
    item.people = item.people ? item.people.split('、') : [];
  }
  item.label = {position:item.value[0] >= 114.5 ? 'left' : 'right'};
});
var maxCount = __MAX_COUNT__;

// 标签缩放自适应：放大到 ZOOM_FULL 以上才展开同学姓名
var ZOOM_FULL = 2.8;
var curFull = false;
function fmtLabel(p){
  var base = '{city|'+p.data.name+' · '+p.data.value[2]+'人}';
  if(curFull && p.data.people && p.data.people.length){
    return base + '\n' + p.data.people.map(function(name){
      return '{ppl|'+name+'}';
    }).join('\n');
  }
  return base;
}

var chart = echarts.init(document.getElementById('map'));
function smartLabelLayout(p){
  var chartWidth = chart.getWidth();
  if(!curFull || chartWidth < 520 || !p.rect || !p.labelRect){
    return {hideOverlap:true};
  }

  var chartHeight = chart.getHeight();
  var pointX = p.rect.x + p.rect.width/2;
  var pointY = p.rect.y + p.rect.height/2;
  var onLeft = pointX < chartWidth/2;
  var margin = 16;
  var x = onLeft ? margin : chartWidth-margin;
  var y = Math.max(8, Math.min(p.labelRect.y, chartHeight-p.labelRect.height-8));
  var edgeX = onLeft ? x+p.labelRect.width : x-p.labelRect.width;
  var elbowX = onLeft ? Math.max(edgeX+12, pointX-18) : Math.min(edgeX-12, pointX+18);

  return {
    x:x, y:y,
    align:onLeft ? 'left' : 'right',
    verticalAlign:'top',
    moveOverlap:'shiftY', hideOverlap:false,
    labelLinePoints:[[pointX,pointY],[elbowX,pointY],[edgeX,y+p.labelRect.height/2]]
  };
}

function useLeaderLines(){
  return curFull && chart.getWidth() >= 520;
}

chart.setOption({
  backgroundColor:'transparent',
  tooltip:{
    trigger:'item',
    backgroundColor:'rgba(13,27,42,0.95)',
    borderColor:'#f4a261', borderWidth:1,
    textStyle:{color:'#e0e1dd',fontSize:13},
    formatter:function(p){
      if(p.data && p.data.detail){
        return '<div style="font-family:STSong,serif;font-size:17px;font-weight:600;color:#f4a261;margin-bottom:6px;letter-spacing:.04em;">'+p.data.name+'</div>'+p.data.detail;
      }
      return p.name;
    }
  },
  geo:{
    map:'china', roam:true, zoom:1.2, center:[104,36],
    tooltip:{show:false},
    itemStyle:{areaColor:'#1b263b',borderColor:'#415a77',borderWidth:.6},
    emphasis:{itemStyle:{areaColor:'#2a3f5f'},label:{show:false}},
    label:{show:false},
    scaleLimit:{min:1,max:8}
  },
  series:[{
    type:'scatter', coordinateSystem:'geo', data:scatterData,
    symbolSize:function(v){return 10+v[2]*5;},
    itemStyle:{
      color:'#f4a261',
      borderColor:'#ffd9a0', borderWidth:1.5
    },
    emphasis:{scale:1.6, itemStyle:{color:'#ffd9a0', shadowBlur:18, shadowColor:'rgba(244,162,97,0.9)'}},
    label:{
      show:true, position:'right', distance:8,
      formatter:fmtLabel,
      rich:{
        city:{color:'#f4a261',fontSize:13,fontWeight:600,fontFamily:'STSong,serif',lineHeight:20},
        ppl:{color:'#e0e1dd',fontSize:10,lineHeight:14}
      },
      backgroundColor:'rgba(13,27,42,0.78)', padding:[6,9], borderRadius:4,
      borderColor:'rgba(244,162,97,0.35)', borderWidth:0.5
    },
    labelLine:{
      show:false,
      lineStyle:{color:'rgba(244,162,97,0.42)',width:1}
    },
    labelLayout:smartLabelLayout
  }],
  visualMap:{show:false,min:1,max:maxCount,dimension:2,seriesIndex:0,
    inRange:{color:['#e9c46a','#f4a261','#e76f51']}}
});

// 缩放时自适应标签：节流重新布局，让标签跟随点并重新避让，避免重叠
var roamTimer = null;
chart.on('georoam', function(){
  var z = 1;
  try { z = chart.getOption().geo[0].zoom || 1; } catch(e){}
  var nf = z >= ZOOM_FULL;
  if(nf !== curFull){ curFull = nf; }
  if(roamTimer) clearTimeout(roamTimer);
  roamTimer = setTimeout(function(){
    chart.setOption({series:[{
      label:{formatter:fmtLabel},
      labelLine:{show:useLeaderLines()},
      labelLayout:smartLabelLayout
    }]});
  }, 200);
});

window.addEventListener('resize',function(){
  chart.resize();
  chart.setOption({series:[{
    labelLine:{show:useLeaderLines()},
    labelLayout:smartLabelLayout
  }]});
});
</script>
</body>
</html>
"""

html = (
    HTML.replace("__DATA_JSON__", data_json)
    .replace("__MAX_COUNT__", str(max_count))
    .replace("__TOTAL__", str(total_all))
    .replace("__CITIES__", str(len(city_students)))
    .replace("__OVERSEAS__", str(len(overseas)))
    .replace("__TOP__", esc(top_city))
    .replace("__DETAILS__", details_html)
    .replace("__WARN__", warn)
)

OUT = r"D:\虔竹大学图\录取去向地图.html"
with open(OUT, "w", encoding="utf-8") as f:
    f.write(html)
print("已生成:", OUT)
