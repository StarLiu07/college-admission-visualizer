# -*- coding: utf-8 -*-
"""
录取去向地图 - 纸墨图志 HTML 版本。
读 Excel -> 大学匹配城市 -> 生成自包含 HTML（本地 JS 离线可用）。
标签缩放自适应：默认显示「城市·人数」，放大到阈值后自动展开同学姓名。
后续补充数据后，双击「重新生成地图.bat」即可重新生成并自动 git 提交版本。
"""
import openpyxl
import html as html_lib
import json
import os
from collections import defaultdict

import pyecharts  # 仅用于读取自带的城市坐标库

# ---------- 课任老师 ----------
# 在引号中填写姓名，重新运行本脚本即可同步到页面。
TEACHERS = [
    ("语文", "黄东"),
    ("数学", "曾艳"),
    ("英语", "易灵"),
    ("物理", "钟铮"),
    ("化学", "钟海英"),
    ("生物", "梁泉"),
    ("地理", "王善平"),
    ("体育", "卢和春"),
]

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
    "江西理工大学": "赣州", "东华理工大学": "抚州", "赣南医科大学": "赣州",
    "中国劳动关系学院": "北京",
}


def map_uni_to_city(uni: str):
    uni = uni.strip()
    if uni in UNI_TO_CITY:
        return UNI_TO_CITY[uni]
    matched = [c for c in KNOWN_CITIES if c in uni]
    if matched:
        return max(matched, key=len)
    return None


def mask_student_name(name: str) -> str:
    """Mask student names while retaining just enough context to distinguish them."""
    if len(name) <= 1:
        return name
    if len(name) == 2:
        return name[0] + "*"
    return name[0] + "*" + name[-1]


# ---------- 读 Excel ----------
SRC = os.path.join(os.path.dirname(__file__) or ".", "录取结果汇总.xlsx")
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
    name, uni = mask_student_name(str(name).strip()), str(uni).strip()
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

def esc(s):
    return html_lib.escape(str(s), quote=True)


def json_for_script(value):
    return (
        json.dumps(value, ensure_ascii=False)
        .replace("&", "\\u0026")
        .replace("<", "\\u003c")
        .replace(">", "\\u003e")
    )


# ---------- 页面数据模型 ----------
DESKTOP_DIVISION_LNG = 114.5

city_models = []
for city, students in city_students.items():
    lng, lat = COORDS[city]
    city_models.append({
        "name": city,
        "cityKey": city,
        "coord": [lng, lat],
        "count": len(students),
        "students": [
            {"name": name, "university": university}
            for name, university in students
        ],
        "side": "left" if lng <= DESKTOP_DIVISION_LNG else "right",
    })

left_models = sorted(
    (model for model in city_models if model["side"] == "left"),
    key=lambda model: model["coord"][1],
    reverse=True,
)
right_models = sorted(
    (model for model in city_models if model["side"] == "right"),
    key=lambda model: model["coord"][1],
    reverse=True,
)


def render_destination_card(model):
    card_weight = 1.2 + model["count"] * 0.45
    rows = "".join(
        '<div class="destination-student">'
        f'<span class="destination-name">{esc(student["name"])}</span>'
        '<span class="destination-dash">—</span>'
        f'<span class="destination-university">{esc(student["university"])}</span>'
        '</div>'
        for student in model["students"]
    )
    return (
        f'<article class="destination-card" data-city="{esc(model["cityKey"])}" '
        f'style="--card-weight:{card_weight:.2f}" '
        f'tabindex="0" aria-label="{esc(model["name"])}，{model["count"]}人">'
        '<div class="destination-city">'
        f'<h2>{esc(model["name"])}</h2><span>{model["count"]} 人</span>'
        '</div>'
        f'<div class="destination-students">{rows}</div>'
        '</article>'
    )


left_cards_html = "".join(render_destination_card(model) for model in left_models)
right_cards_html = "".join(render_destination_card(model) for model in right_models)

scatter_data = []
for model in city_models:
    detail = f'{model["count"]} 人<br/>' + "<br/>".join(
        f'{esc(student["name"])}（{esc(student["university"])}）'
        for student in model["students"]
    )
    scatter_data.append({
        "name": model["name"],
        "cityKey": model["cityKey"],
        "side": model["side"],
        "value": [*model["coord"], model["count"]],
        "detail": detail,
        "people": [student["name"] for student in model["students"]],
        "label": {"position": "right" if model["side"] == "left" else "left"},
    })
data_json = json_for_script(scatter_data)


# ---------- 移动端详情 ----------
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

overseas_strip_html = ""
if overseas:
    items = "".join(
        f'<span class="overseas-item"><b>{esc(n)}</b><span>{esc(u)}</span></span>'
        for n, u in overseas
    )
    overseas_strip_html = (
        '<div class="overseas-strip"><strong>海外去向</strong>'
        f'{items}</div>'
    )

warn = ""
if unmapped:
    warn = '<div class="warn" role="status">' + "、".join(f"{esc(n)}-{esc(u)}" for n, u in unmapped) + "</div>"

teacher_slots_html = "".join(
    '<div class="teacher-slot">'
    f'<span class="teacher-subject">{esc(subject)}</span>'
    f'<span class="teacher-name{" is-empty" if not name else ""}">{esc(name) if name else "待填写"}</span>'
    '</div>'
    for subject, name in TEACHERS
)

# ---------- HTML 模板 ----------
HTML = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<link rel="icon" href="data:,">
<title>2026届大学蹭饭图</title>
<style>
  :root{
    --paper:#EDF8F4;
    --sheet:#FFFDF8;
    --ink:#2F4B4F;
    --muted:#6F7D7B;
    --rule:#8FB8AD;
    --rule-soft:#D7E9E3;
    --cinnabar:#E85F5C;
    --cinnabar-soft:#FFE4DF;
    --cinnabar-rule:#F3A49A;
    --sheet-translucent:rgba(255,253,248,.96);
    --map:#A9D7EA;
    --map-border:#5C93A5;
    --map-hover:#82C7B1;
    --data-low:#F7C653;
    --data-mid:#F27D6D;
    --data-high:#9C6CC2;
    --route:#6E9C91;
    --shadow:rgba(47,75,79,.14);
    --yellow:#F7C653;
    --yellow-soft:#FFF2B8;
    --mint:#82C7B1;
    --blue:#78A9D6;
    --lavender:#B8A7D9;
    --display:"YouYuan","STKaiti","KaiTi","FangSong",serif;
    --serif:"Microsoft YaHei","PingFang SC","Noto Sans SC",sans-serif;
    --sans:"Microsoft YaHei","PingFang SC","Noto Sans SC",sans-serif;
  }
  *{margin:0;padding:0;box-sizing:border-box;}
  html{background:var(--paper);color-scheme:light;}
  body{min-height:100vh;background:var(--paper);color:var(--ink);font-family:var(--sans);line-height:1.5;animation:fadeIn .4s ease-out;}
  @keyframes fadeIn{from{opacity:0;}to{opacity:1;}}
  .container{max-width:1760px;margin:0 auto;padding:20px 24px 28px;}

  .masthead{
    position:relative;
    display:grid;
    grid-template-columns:minmax(180px,1fr) auto minmax(240px,1fr);
    align-items:end;
    gap:24px;
    min-height:94px;
    padding:0 4px 16px;
    border-bottom:3px double var(--ink);
  }
  .masthead::after{content:"";position:absolute;left:50%;bottom:-6px;width:44px;height:9px;background:var(--paper);border-left:1px solid var(--cinnabar);border-right:1px solid var(--cinnabar);transform:translateX(-50%);}
  .edition{font-family:var(--serif);font-size:12px;letter-spacing:.08em;color:var(--cinnabar);}
  .edition strong{display:block;margin-bottom:2px;font-family:var(--display);font-size:21px;font-weight:700;letter-spacing:.03em;color:var(--ink);}
  .title-block{text-align:center;}
  .title-block h1{font-family:var(--display);font-size:clamp(32px,3vw,44px);font-weight:700;line-height:1.05;letter-spacing:.08em;color:var(--cinnabar);white-space:nowrap;}
  .title-block p{display:flex;align-items:center;justify-content:center;gap:10px;margin-top:8px;font-family:var(--serif);font-size:12px;letter-spacing:.28em;color:var(--muted);}
  .title-block p::before,.title-block p::after{content:"";width:32px;border-top:1px solid var(--rule);}
  .stats{display:flex;justify-content:flex-end;align-items:flex-end;gap:20px;}
  .stat{display:flex;align-items:baseline;gap:5px;white-space:nowrap;}
  .stat .num{font-family:var(--display);font-size:28px;font-weight:700;color:var(--cinnabar);line-height:1;}
  .stat .num.word{font-size:20px;}
  .stat .label{font-family:var(--serif);font-size:11px;letter-spacing:.06em;color:var(--muted);}

  .overseas-strip{display:flex;align-items:center;justify-content:center;flex-wrap:wrap;gap:10px 20px;padding:10px 12px;border-bottom:1px solid var(--rule-soft);font-family:var(--serif);font-size:12px;color:var(--muted);}
  .overseas-strip strong{font-family:var(--display);font-size:16px;letter-spacing:.08em;color:var(--cinnabar);}
  .overseas-item{display:inline-flex;gap:7px;}
  .overseas-item b{color:var(--ink);font-weight:600;}
  .warn{display:flex;align-items:flex-start;gap:8px;margin:10px 0 0;padding:8px 12px;border:1px solid var(--cinnabar-rule);background:var(--cinnabar-soft);color:var(--ink);font-family:var(--serif);font-size:12px;line-height:1.5;}
  .warn::before{content:"未映射：";flex:0 0 auto;padding:0 5px;background:var(--cinnabar);color:var(--sheet);font-size:11px;letter-spacing:.08em;}

  .destination-stage{
    position:relative;
    display:grid;
    grid-template-columns:260px minmax(0,1fr) 260px;
    gap:14px;
    height:clamp(590px,calc(100vh - 146px),760px);
    min-height:0;
    padding-top:12px;
  }
  .city-column{display:flex;flex-direction:column;justify-content:space-between;gap:4px;min-width:0;overflow:auto;position:relative;z-index:3;scrollbar-width:thin;}
  .destination-card{
    display:grid;
    grid-template-columns:58px minmax(0,1fr);
    align-items:center;
    min-width:0;
    padding:5px 2px 7px;
    border-bottom:1px dashed var(--rule);
    background:var(--sheet-translucent);
    outline:none;
    transition:background-color .16s,opacity .16s,color .16s;
  }
  .destination-card:first-child{border-top:1px solid var(--rule);}
  .destination-card:focus-visible{outline:2px solid var(--cinnabar);outline-offset:-2px;}
  .destination-city{padding-right:8px;text-align:center;}
  .destination-city h2{font-family:var(--display);font-size:18px;font-weight:700;line-height:1.1;letter-spacing:.04em;color:var(--ink);}
  .destination-city span{display:block;margin-top:3px;font-family:var(--serif);font-size:11px;color:var(--muted);}
  .destination-students{min-width:0;padding-left:9px;border-left:1px solid var(--rule-soft);}
  .destination-student{display:grid;grid-template-columns:minmax(0,1fr) auto;align-items:baseline;gap:7px;font-family:var(--serif);font-size:12px;line-height:1.42;}
  .destination-student+.destination-student{border-top:1px dotted var(--rule-soft);}
  .destination-university{min-width:0;color:var(--cinnabar);overflow-wrap:anywhere;}
  .destination-name{color:var(--ink);white-space:nowrap;}
  .destination-card.is-active{background:var(--cinnabar-soft);}
  .destination-card.is-active .destination-city h2{color:var(--cinnabar);}
  .destination-card.is-muted{opacity:.34;}

  .map-wrap{height:100%;min-width:0;position:relative;z-index:1;border-left:1px solid var(--rule-soft);border-right:1px solid var(--rule-soft);background:radial-gradient(circle at 50% 45%,var(--sheet) 0,var(--paper) 72%);}
  #map{width:100%;height:100%;}
  .map-error{height:100%;display:grid;place-items:center;padding:24px;text-align:center;color:var(--cinnabar);font-family:var(--serif);font-size:13px;}
  .connection-layer{position:absolute;inset:0;width:100%;height:100%;pointer-events:none;z-index:2;overflow:visible;}
  .route-group{color:var(--route);opacity:.48;transition:color .16s,opacity .16s;}
  .route-line{fill:none;stroke:currentColor;stroke-width:1;stroke-dasharray:4 5;vector-effect:non-scaling-stroke;}
  .route-terminal{fill:var(--sheet);stroke:currentColor;stroke-width:1.25;vector-effect:non-scaling-stroke;}
  .route-group.is-active{color:var(--cinnabar);opacity:1;}
  .route-group.is-active .route-line{stroke-width:2;stroke-dasharray:none;}
  .route-group.is-active .route-terminal{fill:var(--cinnabar);stroke-width:1.5;}
  .route-group.is-muted{opacity:.08;}

  .details{display:none;}
  .details h2{font-family:var(--display);font-size:28px;letter-spacing:.08em;color:var(--cinnabar);font-weight:700;}
  .details .h2-sub{font-family:var(--serif);font-size:12px;color:var(--muted);margin:2px 0 18px;}
  .city-list{display:grid;grid-template-columns:repeat(auto-fill,minmax(280px,1fr));gap:12px;}
  .city-card{border:1px solid var(--rule-soft);border-top:3px double var(--ink);padding:13px 15px;background:var(--sheet);}
  .city-card.overseas{border-top-color:var(--map-border);}
  .city-head{display:flex;justify-content:space-between;align-items:baseline;padding-bottom:7px;margin-bottom:4px;border-bottom:1px solid var(--rule-soft);}
  .city-name{font-family:var(--display);font-size:19px;font-weight:700;letter-spacing:.06em;}
  .city-count{font-family:var(--serif);font-size:11px;color:var(--cinnabar);}
  .people{list-style:none;}
  .people li{display:flex;justify-content:space-between;gap:10px;font-family:var(--serif);font-size:13px;padding:4px 0;border-bottom:1px dotted var(--rule-soft);}
  .people li:last-child{border-bottom:0;}
  .people .name{color:var(--ink);}
  .people .uni{color:var(--muted);font-size:12px;text-align:right;overflow-wrap:anywhere;}
  footer{text-align:center;color:var(--muted);font-family:var(--display);font-size:13px;letter-spacing:.2em;margin-top:22px;padding-top:14px;border-top:1px solid var(--rule-soft);}

  @media (min-width:1450px){
    .destination-stage{grid-template-columns:300px minmax(0,1fr) 300px;gap:18px;}
    .destination-card{grid-template-columns:64px minmax(0,1fr);}
    .destination-city h2{font-size:20px;}
    .destination-student{font-size:13px;}
  }
  @media (max-width:1180px) and (min-width:1024px){
    .container{padding-left:14px;padding-right:14px;}
    .destination-stage{grid-template-columns:220px minmax(0,1fr) 220px;gap:8px;}
    .destination-card{grid-template-columns:48px minmax(0,1fr);}
    .destination-city h2{font-size:16px;}
    .destination-student{font-size:11px;gap:4px;}
    .masthead{grid-template-columns:minmax(140px,1fr) auto minmax(210px,1fr);gap:12px;}
    .title-block h1{font-size:31px;}
    .stats{gap:12px;}
  }
  @media (max-width:1023px){
    .container{padding:18px 18px 30px;}
    .masthead{grid-template-columns:1fr auto;align-items:center;}
    .masthead::after{display:none;}
    .edition{display:none;}
    .title-block{text-align:left;}
    .title-block h1{font-size:clamp(28px,5vw,36px);white-space:normal;}
    .title-block p{justify-content:flex-start;margin-top:5px;letter-spacing:.18em;}
    .title-block p::before{display:none;}
    .stats{gap:14px;flex-wrap:wrap;}
    .stat .num{font-size:22px;}
    .stat .num.word{font-size:17px;}
    .destination-stage{display:block;height:auto;padding-top:12px;}
    .city-column,.connection-layer{display:none;}
    .map-wrap{height:520px;border:1px solid var(--rule-soft);}
    .details{display:block;margin-top:28px;padding-top:18px;border-top:3px double var(--ink);}
    footer{margin-top:42px;}
  }
  @media (max-width:680px){
    .container{padding:14px 12px 24px;}
    .masthead{display:block;min-height:0;padding-bottom:12px;}
    .title-block{text-align:center;}
    .title-block h1{font-size:clamp(25px,8.5vw,32px);letter-spacing:.04em;}
    .title-block p{justify-content:center;}
    .title-block p::before{display:block;}
    .stats{justify-content:center;margin-top:14px;gap:10px 18px;}
    .stat .num{font-size:20px;}
    .overseas-strip{align-items:flex-start;justify-content:flex-start;gap:7px 14px;}
    .overseas-item{width:100%;justify-content:space-between;}
    .warn{display:block;}
    .warn::before{display:table;margin-bottom:4px;}
    .map-wrap{height:430px;}
    .details{margin-top:24px;}
    .city-list{grid-template-columns:1fr;gap:10px;}
    .city-card{padding:12px;}
  }
  @media (prefers-reduced-motion:reduce){
    body{animation:none;}.destination-card,.route-group{transition:none;}
  }
  @media (forced-colors:active){
    :root{--paper:Canvas;--sheet:Canvas;--ink:CanvasText;--muted:CanvasText;--rule:CanvasText;--rule-soft:CanvasText;--cinnabar:Highlight;--cinnabar-soft:Canvas;--cinnabar-rule:Highlight;--sheet-translucent:Canvas;--map:Canvas;--map-border:CanvasText;--map-hover:Highlight;--data-low:Highlight;--data-mid:Highlight;--data-high:Highlight;--route:CanvasText;--shadow:transparent;}
    *{forced-color-adjust:auto;}
    .masthead,.details,.city-card{border-color:CanvasText;}
    .destination-card.is-active,.warn{outline:2px solid Highlight;background:Canvas;}
    .destination-card.is-muted,.route-group.is-muted{opacity:.55;}
    .route-line,.route-terminal{stroke:CanvasText;}
    .route-group.is-active .route-line,.route-group.is-active .route-terminal{stroke:Highlight;}
    .route-terminal,.route-group.is-active .route-terminal{fill:Canvas;}
  }

  /* 校园旅行手账主题 */
  html,body{background-color:var(--paper);}
  body{
    background-image:radial-gradient(circle,rgba(110,156,145,.18) 1px,transparent 1.5px);
    background-size:22px 22px;
  }
  .container{
    max-width:1920px;
    height:100vh;
    height:100svh;
    display:grid;
    grid-template-rows:auto auto auto minmax(0,1fr) auto;
    gap:8px;
    padding:12px 20px 10px;
    overflow:hidden;
  }
  .masthead{
    grid-template-columns:minmax(310px,1fr) auto minmax(360px,1fr);
    align-items:center;
    min-height:94px;
    gap:20px;
    padding:6px 18px;
    border:2px solid var(--ink);
    border-radius:8px;
    background:var(--yellow-soft);
    box-shadow:5px 5px 0 rgba(47,75,79,.13);
  }
  .masthead::after{display:none;}
  .brand-block{display:flex;align-items:center;gap:10px;min-width:0;}
  .school-badge{width:70px;height:70px;object-fit:cover;border:2px solid var(--cinnabar);border-radius:50%;background:#fff;box-shadow:2px 3px 0 rgba(47,75,79,.12);flex:0 0 auto;}
  .mascot-sticker{width:56px;height:62px;object-fit:contain;transform:rotate(-3deg);flex:0 0 auto;}
  .edition{font-family:var(--sans);font-size:11px;letter-spacing:.06em;color:var(--cinnabar);}
  .edition strong{font-family:var(--display);font-size:19px;color:var(--ink);letter-spacing:0;white-space:normal;}
  .title-block h1{font-family:var(--display);font-size:clamp(31px,3vw,46px);letter-spacing:.04em;color:var(--cinnabar);text-shadow:2px 2px 0 #fff;}
  .title-block p{margin-top:3px;font-family:var(--sans);font-size:11px;letter-spacing:.18em;color:var(--ink);}
  .title-block p::before,.title-block p::after{width:24px;border-color:var(--cinnabar);}
  .stats{gap:8px;justify-content:flex-end;flex-wrap:wrap;}
  .stat{min-width:74px;justify-content:center;padding:6px 8px;border:1.5px solid var(--ink);border-radius:6px;background:var(--sheet);box-shadow:2px 2px 0 rgba(47,75,79,.12);}
  .stat .num{font-family:var(--display);font-size:24px;color:var(--cinnabar);}
  .stat .num.word{font-size:17px;}
  .stat .label{font-family:var(--sans);font-size:10px;color:var(--ink);}

  .teacher-band{
    min-height:68px;
    display:grid;
    grid-template-columns:180px minmax(0,1fr);
    align-items:stretch;
    border:2px solid var(--ink);
    border-radius:8px;
    background:var(--sheet);
    overflow:hidden;
    box-shadow:4px 4px 0 rgba(47,75,79,.1);
  }
  .teacher-heading{display:flex;align-items:center;gap:8px;padding:5px 12px;background:var(--lavender);border-right:2px solid var(--ink);}
  .teacher-heading img{width:54px;height:48px;object-fit:contain;}
  .teacher-kicker{display:block;font-size:9px;font-weight:700;letter-spacing:.12em;color:var(--ink);}
  .teacher-heading h2{font-family:var(--display);font-size:22px;line-height:1.1;color:var(--ink);letter-spacing:.04em;}
  .teacher-grid{display:grid;grid-template-columns:repeat(8,minmax(78px,1fr));align-items:stretch;}
  .teacher-slot{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:1px;min-width:0;padding:6px 8px;border-right:1px dashed var(--rule);}
  .teacher-slot:last-child{border-right:0;}
  .teacher-subject{font-size:10px;font-weight:700;color:var(--cinnabar);}
  .teacher-name{max-width:100%;font-family:var(--display);font-size:16px;color:var(--ink);overflow-wrap:anywhere;text-align:center;}
  .teacher-name.is-empty{font-family:var(--sans);font-size:11px;font-weight:500;color:#9AABA7;}

  .overseas-strip{min-height:34px;padding:5px 12px;border:1.5px dashed var(--cinnabar);border-radius:7px;background:#FFF1E7;font-family:var(--sans);font-size:11px;color:var(--ink);}
  .overseas-strip strong{font-family:var(--display);font-size:15px;color:var(--cinnabar);}
  .warn{margin:0;padding:5px 10px;border-radius:6px;}
  .destination-stage{grid-template-columns:280px minmax(0,1fr) 280px;gap:12px;height:auto;min-height:0;padding-top:0;}
  .city-column{gap:5px;padding:2px 3px 5px;overflow:auto;scrollbar-width:none;}
  .city-column::-webkit-scrollbar{display:none;}
  .destination-card{
    grid-template-columns:54px minmax(0,1fr);
    flex:0 0 auto;
    min-height:48px;
    padding:5px 7px;
    border:1.5px solid var(--ink);
    border-radius:7px;
    background:var(--sheet-translucent);
    box-shadow:3px 3px 0 rgba(47,75,79,.1);
    transform:rotate(-.25deg);
    transition:transform .16s,background-color .16s,opacity .16s,box-shadow .16s;
  }
  .city-column .destination-card:nth-child(even){transform:rotate(.25deg);}
  .destination-card:first-child{border-top:1.5px solid var(--ink);}
  .destination-card:hover,.destination-card.is-active{transform:translateY(-1px) rotate(0);background:var(--yellow-soft);box-shadow:4px 5px 0 rgba(47,75,79,.16);}
  .destination-city{padding-right:6px;}
  .destination-city h2{font-family:var(--display);font-size:17px;color:var(--ink);letter-spacing:0;}
  .destination-city span{display:inline-block;margin-top:2px;padding:0 5px;border-radius:5px;background:var(--mint);font-family:var(--sans);font-size:9px;font-weight:700;color:var(--ink);}
  .destination-students{padding-left:7px;border-left:1px dashed var(--rule);}
  .destination-student{font-family:var(--sans);font-size:11px;line-height:1.32;gap:5px;}
  .destination-student+.destination-student{border-top:1px dotted var(--rule-soft);}
  .destination-university{color:var(--cinnabar);}
  .destination-name{font-weight:700;color:var(--ink);}
  .map-wrap{border:2px solid var(--ink);border-radius:8px;background:rgba(255,253,248,.78);box-shadow:5px 5px 0 rgba(47,75,79,.1);overflow:hidden;}
  .map-wrap::before{content:"我们的大学版图";position:absolute;top:10px;left:12px;z-index:2;padding:4px 9px;border:1.5px solid var(--ink);border-radius:6px;background:var(--yellow);font-family:var(--display);font-size:15px;font-weight:700;color:var(--ink);transform:rotate(-2deg);}
  .stage-sticker{position:absolute;z-index:3;pointer-events:none;object-fit:contain;filter:drop-shadow(2px 3px 0 rgba(47,75,79,.1));}
  .sticker-plane{right:8px;top:8px;width:88px;height:62px;transform:rotate(7deg);}
  .sticker-sparkles{left:12px;bottom:12px;width:58px;height:58px;transform:rotate(-8deg);}
  .route-group{opacity:.42;}
  .route-line{stroke-width:1.2;stroke-dasharray:5 5;}
  .route-terminal{fill:var(--yellow-soft);stroke-width:1.5;}
  .details h2,.city-name{font-family:var(--display);}
  footer{margin-top:0;padding:1px 0 0;border-top:0;font-family:var(--sans);font-size:10px;letter-spacing:.16em;color:var(--muted);}

  @media (min-width:1680px){
    .destination-stage{grid-template-columns:320px minmax(0,1fr) 320px;gap:16px;}
    .destination-card{grid-template-columns:60px minmax(0,1fr);min-height:50px;padding:6px 8px;}
    .destination-city h2{font-size:18px;}
    .destination-student{font-size:12px;}
  }
  @media (max-width:1250px) and (min-width:1024px){
    .container{padding-left:10px;padding-right:10px;}
    .masthead{grid-template-columns:minmax(250px,1fr) auto minmax(300px,1fr);padding-left:10px;padding-right:10px;}
    .mascot-sticker{width:60px;height:58px;}
    .school-badge{width:56px;height:56px;}
    .destination-stage{grid-template-columns:225px minmax(0,1fr) 225px;gap:7px;}
    .destination-card{grid-template-columns:46px minmax(0,1fr);padding:4px;}
    .destination-city h2{font-size:15px;}
    .destination-student{font-size:10px;}
  }
  @media (max-width:1023px){
    .container{height:auto;display:block;overflow:visible;padding:14px 14px 28px;}
    .masthead{grid-template-columns:1fr auto;min-height:0;margin-bottom:10px;}
    .brand-block{display:none;}
    .teacher-band{grid-template-columns:1fr;margin-bottom:10px;}
    .teacher-heading{justify-content:center;border-right:0;border-bottom:2px solid var(--ink);}
    .teacher-grid{grid-template-columns:repeat(4,1fr);}
    .teacher-slot{min-height:54px;border-bottom:1px dashed var(--rule);}
    .overseas-strip{margin-bottom:10px;}
    .destination-stage{display:block;height:auto;}
    .map-wrap{height:520px;}
    .details{border-top:0;}
  }
  @media (max-width:680px){
    .masthead{display:block;padding:10px;}
    .title-block h1{font-size:clamp(25px,8.5vw,32px);}
    .stats{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));margin-top:10px;}
    .stat{min-width:0;}
    .teacher-grid{grid-template-columns:repeat(2,1fr);}
    .teacher-slot:nth-child(even){border-right:0;}
    .map-wrap{height:430px;}
    .sticker-plane{width:66px;}
  }

  /* 暖色手绘毕业纪念册：参考班级升学地图的海报式信息密度 */
  :root{
    --paper:#F8EBCB;
    --sheet:#FFF9EA;
    --ink:#302A24;
    --muted:#776B5B;
    --rule:#C9A96F;
    --rule-soft:#EAD7AE;
    --cinnabar:#C9342C;
    --cinnabar-soft:#F9D4C6;
    --cinnabar-rule:#DF7964;
    --sheet-translucent:rgba(255,249,234,.94);
    --map:#F4D9A8;
    --map-border:#FFF8E7;
    --map-hover:#F0B76F;
    --data-low:#F3B44C;
    --data-mid:#EC704F;
    --data-high:#C9342C;
    --route:#C08B58;
    --shadow:rgba(91,63,34,.18);
    --yellow:#F3C05C;
    --yellow-soft:#FCE7A7;
    --mint:#B7C993;
    --blue:#AFC8D8;
    --lavender:#C9B8CD;
    --display:"STKaiti","KaiTi","FangSong",serif;
    --serif:"FangSong","STFangsong","Songti SC",serif;
    --sans:"Microsoft YaHei","PingFang SC",sans-serif;
  }
  html,body{background-color:var(--paper);}
  body{
    color:var(--ink);
    background-image:
      radial-gradient(circle at 12% 18%,rgba(255,255,255,.64) 0 1px,transparent 1.8px),
      radial-gradient(circle at 73% 62%,rgba(126,83,35,.08) 0 1px,transparent 1.7px),
      linear-gradient(105deg,rgba(255,255,255,.22),transparent 32%,rgba(221,172,94,.08) 72%,transparent);
    background-size:19px 17px,23px 21px,100% 100%;
  }
  .container{
    max-width:1920px;
    height:100vh;
    height:100svh;
    grid-template-rows:auto auto auto minmax(0,1fr) auto;
    gap:8px;
    padding:14px 26px 12px;
    position:relative;
  }
  .container::before,.container::after{
    content:"";
    position:fixed;
    z-index:-1;
    width:280px;
    height:280px;
    border:1px solid rgba(201,52,44,.09);
    border-radius:50%;
    pointer-events:none;
  }
  .container::before{left:-165px;top:15%;box-shadow:0 0 0 18px rgba(201,52,44,.025),0 0 0 42px rgba(201,52,44,.018);}
  .container::after{right:-190px;bottom:-70px;box-shadow:0 0 0 20px rgba(192,139,88,.03),0 0 0 48px rgba(192,139,88,.02);}

  .masthead{
    grid-template-columns:minmax(320px,.95fr) minmax(480px,1.45fr) minmax(430px,1.1fr);
    align-items:center;
    min-height:126px;
    gap:24px;
    padding:4px 14px 8px;
    border:0;
    border-radius:0;
    background:transparent;
    box-shadow:none;
  }
  .masthead::before{
    content:"";
    position:absolute;
    left:15%;right:15%;bottom:0;
    height:1px;
    background:linear-gradient(90deg,transparent,var(--rule),transparent);
  }
  .brand-block{align-items:center;gap:12px;}
  .school-badge{
    width:96px;height:96px;
    border:0;
    border-radius:50%;
    box-shadow:0 0 0 5px rgba(255,249,234,.75),0 7px 15px rgba(112,45,31,.12);
  }
  .mascot-sticker{display:none;}
  .edition{font-family:var(--serif);font-size:12px;letter-spacing:.12em;color:var(--cinnabar);}
  .edition strong{margin-bottom:7px;font-family:var(--display);font-size:23px;font-weight:800;line-height:1.25;color:var(--ink);letter-spacing:.02em;}
  .edition::after{content:"青春纪念册 · CLASS OF 2026";display:block;margin-top:5px;font-family:var(--sans);font-size:9px;letter-spacing:.16em;color:var(--muted);}
  .title-block{position:relative;padding:0 12px;}
  .title-block::before{content:"✦";position:absolute;left:-14px;top:18px;color:var(--yellow);font-size:20px;transform:rotate(-12deg);}
  .title-block h1{
    font-family:var(--display);
    font-size:clamp(42px,3.35vw,62px);
    font-weight:900;
    line-height:1;
    letter-spacing:.055em;
    color:var(--ink);
    text-shadow:1px 2px 0 rgba(255,255,255,.8);
  }
  .title-block h1 span{display:inline-block;margin-left:.08em;color:var(--cinnabar);transform:rotate(-1deg);}
  .title-block p{margin-top:13px;font-family:var(--serif);font-size:17px;letter-spacing:.35em;color:var(--ink);}
  .title-block p::before,.title-block p::after{width:58px;border-top:1px solid var(--yellow);}
  .stats{display:grid;grid-template-columns:repeat(4,minmax(84px,1fr));align-items:stretch;gap:9px;}
  .stat{
    min-width:0;
    min-height:86px;
    display:flex;
    flex-direction:column;
    align-items:center;
    justify-content:flex-end;
    gap:0;
    padding:29px 7px 9px;
    position:relative;
    border:1px solid rgba(98,77,49,.38);
    border-radius:8px;
    background:rgba(255,249,234,.83);
    box-shadow:0 5px 0 rgba(108,74,35,.09),inset 0 0 0 3px rgba(255,255,255,.34);
    transform:rotate(-.6deg);
  }
  .stat:nth-child(even){transform:rotate(.65deg);}
  .stat::before{
    content:attr(data-mark);
    position:absolute;
    top:-9px;left:50%;
    width:39px;height:39px;
    display:grid;place-items:center;
    border-radius:50% 50% 46% 46%;
    background:var(--stat-color,var(--cinnabar-soft));
    border:1px solid rgba(80,59,36,.22);
    color:var(--ink);
    font-family:var(--display);
    font-size:18px;font-weight:800;
    transform:translateX(-50%);
    box-shadow:0 3px 0 rgba(91,63,34,.1);
  }
  .stat:nth-child(2){--stat-color:#D8E2C0;}
  .stat:nth-child(3){--stat-color:#CCDDEB;}
  .stat:nth-child(4){--stat-color:#F6D68C;}
  .stat .num{font-family:var(--display);font-size:25px;font-weight:900;color:var(--ink);line-height:1;}
  .stat .num.word{font-size:19px;color:var(--cinnabar);}
  .stat .label{margin-top:5px;font-family:var(--sans);font-size:10px;color:var(--muted);letter-spacing:.03em;}

  .teacher-band{
    min-height:48px;
    grid-template-columns:148px minmax(0,1fr);
    border:0;
    border-radius:0;
    background:transparent;
    overflow:visible;
    box-shadow:none;
    position:relative;
  }
  .teacher-band::before{content:"";position:absolute;left:138px;right:4px;top:8px;bottom:4px;border:1px solid rgba(151,114,66,.28);border-radius:4px;background:rgba(255,250,237,.48);}
  .teacher-heading{
    z-index:1;
    gap:6px;
    margin:6px 0 4px;
    padding:5px 13px;
    border:1px solid rgba(119,82,39,.35);
    border-radius:4px;
    background:var(--yellow-soft);
    box-shadow:2px 3px 0 rgba(91,63,34,.09);
    transform:rotate(-.6deg);
  }
  .teacher-heading img{display:none;}
  .teacher-kicker{font-family:var(--sans);font-size:8px;letter-spacing:.13em;color:var(--cinnabar);}
  .teacher-heading h2{font-family:var(--display);font-size:19px;color:var(--ink);}
  .teacher-grid{z-index:1;gap:7px;padding:4px 6px 0 9px;}
  .teacher-slot{
    min-height:42px;
    flex-direction:row;
    gap:7px;
    padding:5px 9px;
    border:0;
    border-radius:4px;
    background:rgba(255,252,244,.85);
    box-shadow:0 2px 3px rgba(91,63,34,.07);
    position:relative;
  }
  .teacher-slot::before{content:"";position:absolute;top:-4px;left:50%;width:28px;height:7px;background:rgba(223,165,91,.42);transform:translateX(-50%) rotate(-2deg);}
  .teacher-slot:nth-child(3n+2)::before{background:rgba(183,201,147,.46);}
  .teacher-slot:nth-child(3n)::before{background:rgba(175,200,216,.5);}
  .teacher-subject{font-family:var(--serif);font-size:11px;font-weight:400;color:var(--muted);}
  .teacher-name{font-family:var(--display);font-size:15px;font-weight:800;color:var(--ink);white-space:nowrap;}

  .overseas-strip{
    min-height:38px;
    gap:10px 26px;
    margin:0 18%;
    padding:6px 18px;
    border:1px solid rgba(103,130,155,.55);
    border-radius:6px;
    background:rgba(245,250,251,.76);
    box-shadow:2px 3px 0 rgba(68,91,108,.09);
    transform:rotate(.12deg);
  }
  .overseas-strip::before{content:"◎";color:#6D9CC3;font-size:20px;}
  .overseas-strip strong{font-family:var(--display);font-size:16px;color:#466E91;}
  .overseas-item{font-family:var(--serif);font-size:12px;}
  .overseas-item b{font-family:var(--display);font-size:14px;color:var(--ink);}

  .destination-stage{grid-template-columns:292px minmax(0,1fr) 292px;gap:12px;}
  .city-column{justify-content:stretch;gap:5px;padding:2px 4px 6px;overflow:hidden;scrollbar-width:none;}
  .destination-card{
    grid-template-columns:58px minmax(0,1fr);
    flex:var(--card-weight,1.65) 1 0;
    min-height:0;
    padding:5px 8px;
    border:1px solid rgba(92,69,42,.48);
    border-radius:3px;
    background:rgba(255,252,241,.91);
    box-shadow:2px 3px 0 rgba(100,70,33,.09);
    transform:rotate(-.18deg);
    position:relative;
  }
  .destination-card::before{content:"";position:absolute;left:9px;top:8px;width:9px;height:9px;border-radius:50%;background:var(--pin-color,#E76C58);box-shadow:inset 0 -1px 0 rgba(107,51,38,.25);}
  .destination-card::after{content:"⌇";position:absolute;right:7px;top:-8px;font-family:serif;font-size:26px;line-height:1;color:#857B6C;transform:rotate(16deg);}
  .destination-card:nth-child(4n+2){--pin-color:#E7B64D;}
  .destination-card:nth-child(4n+3){--pin-color:#A9BE92;}
  .destination-card:nth-child(4n){--pin-color:#9DBDD2;}
  .city-column .destination-card:nth-child(even){transform:rotate(.18deg);}
  .destination-card:hover,.destination-card.is-active{background:#FFF0C8;box-shadow:4px 5px 0 rgba(100,70,33,.13);transform:translateY(-1px) rotate(0);}
  .destination-city{padding:0 6px 0 10px;text-align:left;}
  .destination-city h2{font-family:var(--display);font-size:17px;font-weight:900;line-height:1;color:var(--ink);}
  .destination-city span{margin-top:5px;padding:0;background:transparent;font-family:var(--serif);font-size:10px;color:var(--muted);}
  .destination-students{padding-left:8px;border-left:1px solid var(--rule-soft);}
  .destination-student{font-family:var(--serif);font-size:11px;line-height:1.28;gap:6px;}
  .destination-university{color:var(--ink);}
  .destination-name{font-family:var(--display);font-size:12px;font-weight:800;color:var(--ink);}

  .map-wrap{
    border:0;
    border-radius:14px;
    background:
      radial-gradient(ellipse at 50% 48%,rgba(255,253,244,.88),rgba(255,247,226,.5) 62%,transparent 82%);
    box-shadow:none;
    overflow:visible;
  }
  .map-wrap::before{
    content:"__TOTAL__ 枚青春坐标 · 从赣江出发";
    top:8px;left:18px;
    padding:5px 12px;
    border:1px solid rgba(124,86,42,.35);
    border-radius:4px;
    background:rgba(250,217,133,.88);
    font-family:var(--display);font-size:15px;
    box-shadow:2px 3px 0 rgba(91,63,34,.08);
  }
  .map-wrap::after{content:"CHINA · 2026";position:absolute;right:20px;bottom:8px;color:rgba(110,84,49,.46);font-family:var(--sans);font-size:9px;letter-spacing:.22em;}
  .stage-sticker{filter:drop-shadow(2px 4px 0 rgba(91,63,34,.09));}
  .sticker-plane{right:4px;top:2px;width:84px;height:60px;opacity:.92;}
  .sticker-sparkles{left:6px;bottom:2px;width:54px;height:54px;opacity:.8;}
  .sticker-graduate{left:28px;bottom:28px;width:78px;height:74px;transform:rotate(-5deg);opacity:.92;}
  .sticker-books{right:18px;bottom:28px;width:92px;height:72px;transform:rotate(4deg);opacity:.9;}
  .route-group{opacity:.36;color:var(--route);}
  .route-line{stroke-width:1;stroke-dasharray:3 5;}
  .route-terminal{fill:#FFF7E0;stroke-width:1.4;}

  footer{
    min-height:34px;
    display:flex;
    align-items:center;
    justify-content:center;
    gap:22px;
    padding:2px 0 0;
    color:var(--muted);
    font-family:var(--serif);
    font-size:11px;
    letter-spacing:.12em;
  }
  footer::before,footer::after{content:"";width:64px;height:7px;border-top:1px solid var(--rule);border-radius:50%;}
  footer strong{position:relative;padding:0 12px;font-family:var(--display);font-size:21px;font-weight:900;letter-spacing:.12em;color:var(--ink);}
  footer strong::before{content:"";position:absolute;z-index:-1;left:0;right:0;bottom:2px;height:9px;background:rgba(231,108,88,.2);transform:rotate(-1deg);}
  footer span{font-size:10px;}

  @media (min-width:1680px){
    .destination-stage{grid-template-columns:325px minmax(0,1fr) 325px;gap:18px;}
    .destination-card{grid-template-columns:64px minmax(0,1fr);padding:6px 9px;}
    .destination-student{font-size:12px;}
  }
  @media (max-width:1350px) and (min-width:1024px){
    .container{padding-left:12px;padding-right:12px;}
    .masthead{grid-template-columns:minmax(250px,.9fr) minmax(390px,1.4fr) minmax(330px,1fr);gap:12px;}
    .school-badge{width:70px;height:70px;}
    .edition strong{font-size:18px;}
    .title-block h1{font-size:40px;}
    .stats{gap:5px;}
    .stat{min-height:76px;padding-left:4px;padding-right:4px;}
    .destination-stage{grid-template-columns:230px minmax(0,1fr) 230px;gap:7px;}
    .destination-card{grid-template-columns:48px minmax(0,1fr);padding:4px 5px;}
    .destination-city h2{font-size:15px;}
    .destination-student{font-size:10px;}
    .teacher-grid{gap:3px;}
    .teacher-slot{padding-left:4px;padding-right:4px;}
  }
  @media (max-height:850px) and (min-width:1024px){
    .container{gap:6px;padding-top:8px;padding-bottom:6px;}
    .masthead{min-height:100px;padding-top:2px;padding-bottom:5px;}
    .school-badge{width:62px;height:62px;}
    .edition strong{font-size:17px;}
    .edition::after{margin-top:2px;}
    .title-block h1{font-size:36px;}
    .title-block p{margin-top:8px;font-size:13px;}
    .stat{min-height:66px;padding-top:23px;padding-bottom:5px;}
    .stat::before{width:32px;height:32px;font-size:15px;}
    .stat .num{font-size:20px;}
    .stat .num.word{font-size:16px;}
    .teacher-band{min-height:40px;}
    .teacher-heading{margin-top:3px;margin-bottom:2px;}
    .teacher-grid{padding-top:2px;}
    .teacher-slot{min-height:36px;padding-top:3px;padding-bottom:3px;}
    .overseas-strip{min-height:31px;padding-top:3px;padding-bottom:3px;}
    .city-column{gap:3px;}
    .destination-card{min-height:0;padding-top:3px;padding-bottom:3px;}
    .destination-city h2{font-size:14px;}
    .destination-city span{margin-top:2px;font-size:9px;}
    .destination-student{font-size:9.5px;line-height:1.16;}
    .destination-name{font-size:10.5px;}
    .sticker-graduate{width:66px;height:62px;}
    .sticker-books{width:78px;height:62px;}
    footer{min-height:24px;}
    footer strong{font-size:18px;}
  }
  @media (max-height:700px) and (min-width:1024px){
    .container{gap:4px;padding-top:4px;padding-bottom:4px;}
    .masthead{min-height:82px;padding-bottom:2px;}
    .school-badge{width:54px;height:54px;}
    .edition{font-size:10px;}
    .edition strong{margin-bottom:2px;font-size:15px;}
    .edition::after{display:none;}
    .title-block h1{font-size:31px;}
    .title-block p{margin-top:4px;font-size:11px;}
    .stats{gap:5px;}
    .stat{min-height:56px;padding-top:19px;padding-bottom:3px;}
    .stat::before{top:-6px;width:28px;height:28px;font-size:13px;}
    .stat .num{font-size:18px;}
    .stat .label{margin-top:2px;font-size:8px;}
    .teacher-band{min-height:34px;}
    .teacher-heading{margin:1px 0;padding-top:2px;padding-bottom:2px;}
    .teacher-heading h2{font-size:17px;}
    .teacher-kicker{font-size:7px;}
    .teacher-grid{padding-top:1px;}
    .teacher-slot{min-height:30px;padding-top:1px;padding-bottom:1px;}
    .overseas-strip{min-height:27px;padding-top:1px;padding-bottom:1px;}
    .overseas-strip::before{font-size:16px;}
    .overseas-strip strong{font-size:14px;}
    .city-column{gap:1px;padding-top:0;padding-bottom:0;}
    .destination-card{padding-top:1px;padding-bottom:1px;}
    .destination-city h2{font-size:13px;}
    .destination-student{font-size:9px;line-height:1.08;}
    .destination-name{font-size:10px;}
    footer{min-height:19px;}
    footer strong{font-size:16px;}
    footer span{display:none;}
  }
  @media (max-width:1023px){
    .container{height:auto;display:block;overflow:visible;padding:14px 14px 30px;}
    .masthead{display:grid;grid-template-columns:auto 1fr;min-height:0;margin-bottom:12px;padding:5px 5px 12px;}
    .brand-block{display:flex;grid-column:1;}
    .school-badge{width:68px;height:68px;}
    .edition{display:block;}
    .edition strong{font-size:17px;}
    .edition::after{display:none;}
    .title-block{grid-column:1/-1;grid-row:2;margin-top:8px;text-align:center;}
    .title-block h1{font-size:clamp(32px,7vw,46px);white-space:normal;}
    .title-block p{justify-content:center;font-size:14px;}
    .stats{grid-column:2;grid-row:1;grid-template-columns:repeat(2,minmax(82px,1fr));}
    .stat{min-height:62px;padding-top:23px;padding-bottom:5px;}
    .stat::before{width:31px;height:31px;font-size:14px;}
    .stat .num{font-size:20px;}
    .teacher-band{grid-template-columns:1fr;margin-bottom:10px;}
    .teacher-heading{justify-content:center;margin:0;border-bottom:0;}
    .teacher-band::before{display:none;}
    .teacher-grid{grid-template-columns:repeat(4,1fr);padding:8px 0 0;gap:6px;}
    .teacher-slot{min-height:44px;border:0;}
    .overseas-strip{margin:0 0 10px;}
    .destination-stage{display:block;}
    .map-wrap{height:520px;overflow:hidden;border:1px solid rgba(124,86,42,.25);}
    .sticker-graduate,.sticker-books{display:none;}
    .details{margin-top:18px;padding-top:8px;}
    footer{margin-top:28px;}
  }
  @media (max-width:680px){
    .container{padding:10px 10px 24px;}
    .masthead{grid-template-columns:1fr;display:grid;padding:4px 2px 10px;}
    .brand-block{grid-column:1;justify-content:center;}
    .school-badge{width:62px;height:62px;}
    .edition strong{font-size:16px;}
    .title-block{grid-column:1;grid-row:2;}
    .title-block h1{font-size:clamp(30px,10.2vw,42px);}
    .title-block p{font-size:12px;letter-spacing:.22em;}
    .stats{grid-column:1;grid-row:3;grid-template-columns:repeat(4,minmax(0,1fr));margin-top:16px;gap:5px;}
    .stat{min-height:63px;padding:26px 2px 5px;}
    .stat .num{font-size:18px;}
    .stat .num.word{font-size:15px;}
    .stat .label{font-size:8px;}
    .teacher-grid{grid-template-columns:repeat(2,1fr);gap:5px;}
    .teacher-slot{min-height:42px;}
    .overseas-strip{align-items:flex-start;gap:6px 10px;transform:none;}
    .overseas-strip::before{display:none;}
    .map-wrap{height:440px;}
    .map-wrap::before{font-size:12px;}
    .sticker-plane{width:62px;}
    footer{gap:8px;flex-wrap:wrap;}
    footer strong{width:100%;text-align:center;font-size:19px;order:-1;}
    footer::before,footer::after{display:none;}
  }
</style>
<link rel="stylesheet" href="assets/poster.css">
</head>
<body>
<div class="container">
  <aside class="food-rail food-rail-left" aria-hidden="true">
    <img class="food-item food-tanghulu" src="assets/food/items/tanghulu.png" alt="">
    <img class="food-item food-roujiamo" src="assets/food/items/roujiamo.png" alt="">
    <img class="food-item food-biangbiang" src="assets/food/items/biangbiang-noodles.png" alt="">
    <img class="food-item food-xiaolongbao" src="assets/food/items/xiaolongbao.png" alt="">
    <img class="food-item food-steamed-fish" src="assets/food/items/steamed-fish.png" alt="">
    <img class="food-item food-dongpo-pork" src="assets/food/items/dongpo-pork.png" alt="">
  </aside>
  <aside class="food-rail food-rail-right" aria-hidden="true">
    <img class="food-item food-hotpot" src="assets/food/items/copper-hotpot.png" alt="">
    <img class="food-item food-guilin-noodles" src="assets/food/items/guilin-noodles.png" alt="">
    <img class="food-item food-skewers" src="assets/food/items/lamb-skewers.png" alt="">
    <img class="food-item food-dim-sum" src="assets/food/items/cantonese-dim-sum.png" alt="">
    <img class="food-item food-jiangxi-noodles" src="assets/food/items/jiangxi-rice-noodles.png" alt="">
    <img class="food-item food-roast-duck" src="assets/food/items/beijing-roast-duck.png" alt="">
  </aside>
  <header class="masthead">
    <div class="brand-block">
      <img class="school-badge" src="assets/school-badge.jpg" alt="江西师范大学附属中学校徽">
      <div class="edition"><strong>青春纪念图鉴</strong>GANJIANG · 2026</div>
    </div>
    <div class="title-block">
      <p class="class-name">江西师大附中赣江院高三(22)班</p>
      <h1><b>2026届大学</b><span>蹭饭</span>图</h1>
      <p class="title-subtitle">下一站 · 闪闪发光</p>
    </div>
    <div class="stats">
      <div class="stat" data-mark="友"><span class="num">__TOTAL__</span><span class="label">位同学</span></div>
      <div class="stat" data-mark="城"><span class="num">__CITIES__</span><span class="label">个国内去向</span></div>
      <div class="stat" data-mark="海"><span class="num">__OVERSEAS__</span><span class="label">位海外</span></div>
      <div class="stat" data-mark="★"><span class="num word">__TOP__</span><span class="label">__TOP_COUNT__人最多</span></div>
    </div>
  </header>

  <section class="teacher-band" aria-labelledby="teacher-title">
    <div class="teacher-heading">
      <img src="assets/stickers/books-pencil.svg" alt="彩色书本和铅笔">
      <div><span class="teacher-kicker">OUR TEACHERS</span><h2 id="teacher-title">课任老师</h2></div>
    </div>
    <div class="teacher-grid">__TEACHERS__</div>
  </section>

__WARN__

  <main class="destination-stage">
    <aside class="city-column city-column-left" aria-label="西部及中部城市">__LEFT_CARDS__</aside>
    <div class="map-wrap">
      <img class="stage-sticker sticker-plane" src="assets/stickers/paper-plane.svg" alt="">
      <img class="stage-sticker sticker-sparkles" src="assets/stickers/sparkles.svg" alt="">
      <img class="stage-sticker sticker-graduate" src="assets/stickers/graduate-mascot.svg" alt="">
      <img class="stage-sticker sticker-books" src="assets/stickers/books-pencil.svg" alt="">
      <div id="map" role="img" aria-label="中国录取去向分布地图"></div>
      __OVERSEAS_STRIP__
    </div>
    <aside class="city-column city-column-right" aria-label="东部及北部城市">__RIGHT_CARDS__</aside>
    <svg id="connection-layer" class="connection-layer" aria-hidden="true"></svg>
  </main>

  <section class="details">
    <h2>录取明细</h2>
    <div class="h2-sub">按城市与录取人数汇总</div>
    <div class="city-list">__DETAILS__</div>
  </section>

  <footer><span>毕业不是终点</span><strong>去更大的世界相见</strong><span>常联系，常回来</span></footer>
</div>

<script src="assets/v6/echarts.min.js"></script>
<script src="assets/v6/maps/china.js"></script>
<script>
var scatterData = __DATA_JSON__;
var maxCount = __MAX_COUNT__;
var ZOOM_FULL = 2.8;
var curFull = false;
var reduceMotionQuery = window.matchMedia('(prefers-reduced-motion:reduce)');

function fmtLabel(p){
  var base = '{city|'+p.data.name+' · '+p.data.value[2]+'人}';
  if(curFull && p.data.people && p.data.people.length){
    return base + '\n' + p.data.people.map(function(name){
      return '{ppl|'+name+'}';
    }).join('\n');
  }
  return base;
}

function initDestinationMap(){
  var mapElement = document.getElementById('map');
  if(!window.echarts || !echarts.getMap('china')){
    mapElement.innerHTML = '<div class="map-error">地图资源加载失败，请检查 assets/v6 目录。</div>';
    return;
  }

  var desktopQuery = window.matchMedia('(min-width:1024px)');
  var rootStyle = getComputedStyle(document.documentElement);
  function cssVar(name){return rootStyle.getPropertyValue(name).trim();}
  var colors = {
    paper:cssVar('--paper'),sheet:cssVar('--sheet'),ink:cssVar('--ink'),muted:cssVar('--muted'),
    cinnabar:cssVar('--cinnabar'),map:cssVar('--map'),mapBorder:cssVar('--map-border'),
    mapHover:cssVar('--map-hover'),dataLow:cssVar('--data-low'),dataMid:cssVar('--data-mid'),
    dataHigh:cssVar('--data-high'),shadow:cssVar('--shadow')
  };
  var provincePalette = [
    '#F4D8A8','#EFC9A2','#D7D8A5','#BFD5BE','#B7CDD6',
    '#D1C4D5','#E7C6C0','#F0DAB8','#C9D8B1','#D6C7AA'
  ];
  var mapDefinition = echarts.getMap('china');
  var provinceRegions = mapDefinition && mapDefinition.geoJSON
    ? mapDefinition.geoJSON.features.map(function(feature,index){
        return {name:feature.properties.name,itemStyle:{areaColor:provincePalette[index%provincePalette.length]}};
      })
    : [];
  var chart = echarts.init(mapElement);
  chart.setOption({
    animation:!reduceMotionQuery.matches,
    backgroundColor:'transparent',
    tooltip:{
      trigger:'item',
      backgroundColor:colors.sheet,
      borderColor:colors.cinnabar,
      borderWidth:1,
      textStyle:{color:colors.ink,fontSize:12,fontFamily:'STSong,SimSun,serif'},
      extraCssText:'box-shadow:0 8px 24px '+colors.shadow+';',
      formatter:function(p){
        if(p.data && p.data.detail){
          return '<div style="font-family:STKaiti,KaiTi,serif;font-size:17px;font-weight:700;color:'+colors.cinnabar+';margin-bottom:5px;">'+p.data.name+'</div>'+p.data.detail;
        }
        return p.name;
      }
    },
    geo:{
      map:'china',
      roam:true,
      zoom:1.08,
      center:[104,35.5],
      tooltip:{show:false},
      itemStyle:{areaColor:colors.map,borderColor:colors.mapBorder,borderWidth:.8},
      emphasis:{itemStyle:{areaColor:colors.mapHover},label:{show:false}},
      select:{disabled:true},
      label:{show:false},
      scaleLimit:{min:1,max:8},
      regions:provinceRegions
    },
    series:[{
      type:'effectScatter',
      coordinateSystem:'geo',
      data:scatterData,
      symbol:'path://M50 0C22.4 0 0 22.4 0 50c0 38 50 86 50 86s50-48 50-86C100 22.4 77.6 0 50 0zm0 70a20 20 0 1 1 0-40 20 20 0 0 1 0 40z',
      showEffectOn:reduceMotionQuery.matches ? 'emphasis' : 'render',
      rippleEffect:{scale:reduceMotionQuery.matches ? 0 : 2,brushType:'stroke'},
      symbolSize:function(v){return 20+v[2]*2.3;},
      symbolOffset:[0,'-38%'],
      itemStyle:{color:colors.dataMid,borderColor:colors.sheet,borderWidth:1.2,shadowBlur:5,shadowColor:colors.shadow},
      emphasis:{scale:reduceMotionQuery.matches ? 1 : 1.45,itemStyle:{color:colors.dataHigh,shadowBlur:reduceMotionQuery.matches ? 0 : 14,shadowColor:colors.shadow}},
      label:{
        show:false,
        position:'right',
        distance:5,
        formatter:fmtLabel,
        rich:{
          city:{color:colors.ink,fontSize:11,fontWeight:700,fontFamily:'STKaiti,KaiTi,serif',lineHeight:17},
          ppl:{color:colors.ink,fontSize:10,fontFamily:'Microsoft YaHei,sans-serif',lineHeight:14}
        },
        backgroundColor:'rgba(255,249,234,.82)',
        padding:[2,5],
        borderRadius:3,
        borderColor:'rgba(150,110,62,.35)',
        borderWidth:1
      },
      labelLayout:{hideOverlap:true}
    }],
    visualMap:{show:false,min:1,max:maxCount,dimension:2,seriesIndex:0,inRange:{color:[colors.dataLow,colors.dataMid,colors.dataHigh]}}
  });

  var stage = document.querySelector('.destination-stage');
  var svgLayer = document.getElementById('connection-layer');
  var cardByCity = {};
  var drawFrame = null;
  var activeCity = null;

  document.querySelectorAll('.destination-card[data-city]').forEach(function(card){
    cardByCity[card.dataset.city] = card;
  });

  function scheduleConnectionDraw(){
    if(drawFrame !== null){cancelAnimationFrame(drawFrame);}
    drawFrame = requestAnimationFrame(function(){
      drawFrame = null;
      drawConnections();
    });
  }

  function drawConnections(){
    if(!desktopQuery.matches){
      svgLayer.replaceChildren();
      return;
    }
    var stageRect = stage.getBoundingClientRect();
    var mapRect = mapElement.getBoundingClientRect();
    svgLayer.setAttribute('viewBox','0 0 '+stageRect.width+' '+stageRect.height);
    svgLayer.replaceChildren();

    scatterData.forEach(function(city){
      var key = city.cityKey || city.name;
      var card = cardByCity[key];
      var pixel = chart.convertToPixel({geoIndex:0},[city.value[0],city.value[1]]);
      if(!card || !pixel || !Number.isFinite(pixel[0]) || !Number.isFinite(pixel[1])){return;}
      if(pixel[0] < 0 || pixel[0] > mapRect.width || pixel[1] < 0 || pixel[1] > mapRect.height){return;}

      var cardRect = card.getBoundingClientRect();
      var fromLeft = city.side === 'left';
      var startX = (fromLeft ? cardRect.right : cardRect.left)-stageRect.left;
      var startY = cardRect.top+cardRect.height/2-stageRect.top;
      var endX = mapRect.left-stageRect.left+pixel[0];
      var endY = mapRect.top-stageRect.top+pixel[1];
      var elbowX = startX+(endX-startX)*.34;
      var approachX = endX+(fromLeft ? -18 : 18);
      var ns = 'http://www.w3.org/2000/svg';
      var group = document.createElementNS(ns,'g');
      var path = document.createElementNS(ns,'path');
      var cardTerminal = document.createElementNS(ns,'circle');
      var mapTerminal = document.createElementNS(ns,'circle');
      group.classList.add('route-group');
      group.dataset.city = key;
      path.classList.add('route-line');
      path.setAttribute('d','M '+startX+' '+startY+' L '+elbowX+' '+startY+' L '+approachX+' '+endY+' L '+endX+' '+endY);
      cardTerminal.classList.add('route-terminal','route-terminal-card');
      cardTerminal.setAttribute('cx',startX);
      cardTerminal.setAttribute('cy',startY);
      cardTerminal.setAttribute('r','2.5');
      mapTerminal.classList.add('route-terminal','route-terminal-map');
      mapTerminal.setAttribute('cx',endX);
      mapTerminal.setAttribute('cy',endY);
      mapTerminal.setAttribute('r','3');
      group.append(path,cardTerminal,mapTerminal);
      svgLayer.appendChild(group);
    });
    applyRouteState();
  }

  function applyRouteState(){
    svgLayer.querySelectorAll('.route-group[data-city]').forEach(function(group){
      group.classList.toggle('is-active',group.dataset.city === activeCity);
      group.classList.toggle('is-muted',Boolean(activeCity) && group.dataset.city !== activeCity);
    });
  }

  function setActiveCity(city){
    activeCity = city || null;
    Object.keys(cardByCity).forEach(function(key){
      cardByCity[key].classList.toggle('is-active',key === activeCity);
      cardByCity[key].classList.toggle('is-muted',Boolean(activeCity) && key !== activeCity);
    });
    applyRouteState();
    chart.dispatchAction({type:'downplay',seriesIndex:0});
    if(activeCity){
      var dataIndex = scatterData.findIndex(function(item){return (item.cityKey || item.name) === activeCity;});
      if(dataIndex >= 0){chart.dispatchAction({type:'highlight',seriesIndex:0,dataIndex:dataIndex});}
    }
  }

  Object.keys(cardByCity).forEach(function(city){
    var card = cardByCity[city];
    card.addEventListener('mouseenter',function(){setActiveCity(city);});
    card.addEventListener('mouseleave',function(){setActiveCity(null);});
    card.addEventListener('focus',function(){setActiveCity(city);});
    card.addEventListener('blur',function(){setActiveCity(null);});
  });

  chart.on('mouseover',{seriesIndex:0},function(params){setActiveCity(params.data.cityKey || params.name);});
  chart.on('mouseout',{seriesIndex:0},function(){setActiveCity(null);});
  chart.on('georoam',function(){
    var zoom = 1;
    try{zoom = chart.getOption().geo[0].zoom || 1;}catch(e){}
    curFull = zoom >= ZOOM_FULL;
    scheduleConnectionDraw();
  });
  chart.on('finished',scheduleConnectionDraw);

  function handleResize(){
    chart.resize();
    chart.setOption({series:[{label:{show:false}}]});
    scheduleConnectionDraw();
  }
  window.addEventListener('resize',handleResize);
  document.querySelectorAll('.city-column').forEach(function(column){
    column.addEventListener('scroll',scheduleConnectionDraw,{passive:true});
  });
  function handleMotionPreference(){
    chart.setOption({
      animation:!reduceMotionQuery.matches,
      series:[{
        showEffectOn:reduceMotionQuery.matches ? 'emphasis' : 'render',
        rippleEffect:{scale:reduceMotionQuery.matches ? 0 : 2.4,brushType:'stroke'},
        emphasis:{scale:reduceMotionQuery.matches ? 1 : 1.45,itemStyle:{shadowBlur:reduceMotionQuery.matches ? 0 : 14}}
      }]
    });
  }
  if(reduceMotionQuery.addEventListener){reduceMotionQuery.addEventListener('change',handleMotionPreference);}
  else{reduceMotionQuery.addListener(handleMotionPreference);}
  if(desktopQuery.addEventListener){desktopQuery.addEventListener('change',handleResize);}
  else{desktopQuery.addListener(handleResize);}
  scheduleConnectionDraw();
}

initDestinationMap();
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
    .replace("__TOP_COUNT__", str(max_count))
    .replace("__OVERSEAS_STRIP__", overseas_strip_html)
    .replace("__LEFT_CARDS__", left_cards_html)
    .replace("__RIGHT_CARDS__", right_cards_html)
    .replace("__DETAILS__", details_html)
    .replace("__WARN__", warn)
    .replace("__TEACHERS__", teacher_slots_html)
)

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "录取去向地图.html")
with open(OUT, "w", encoding="utf-8") as f:
    f.write(html)
print("已生成:", OUT)
