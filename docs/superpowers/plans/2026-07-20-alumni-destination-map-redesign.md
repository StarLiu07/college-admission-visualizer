# 录取去向地图三栏重构 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 将桌面端改成“左侧名册 + 中国地图 + 右侧名册”，让当前 16 个国内城市的姓名和院校在首屏可见，并用 SVG 曲线连接城市卡和散点。

**Architecture:** `generate_map.py` 继续作为唯一生成入口，同时产出 ECharts 散点数据、桌面城市卡和移动端明细。浏览器使用 ECharts 负责地图，独立 SVG 覆盖层负责曲线；城市名作为 `data-city` 键连接卡片、曲线和散点。小于 1024px 时隐藏桌面名册与 SVG，保留当前移动端地图和下方明细。

**Tech Stack:** Python 3、标准库 `unittest`、HTML/CSS、原生 JavaScript、离线 ECharts 6、中国地图脚本、SVG。

---

## File Map

- Create `tests/test_map_contract.py`: 检查生成脚本和生成 HTML 的结构契约、城市分栏顺序、响应式回退和旧标签逻辑移除情况。
- Modify `generate_map.py`: 生成城市模型、桌面城市卡、三栏 HTML/CSS、SVG 曲线和联动脚本。
- Modify `录取去向地图.html`: 与生成器模板同步的可交付静态页面。
- Modify `docs/superpowers/plans/2026-07-20-alumni-destination-map-redesign.md`: 实施时勾选完成项，不改写已确认的设计。

## Task 1: 建立三栏页面契约

**Files:**
- Create: `tests/test_map_contract.py`
- Modify: `generate_map.py:172-260`
- Modify: `录取去向地图.html:1-105`

- [ ] **Step 1: 写入会失败的桌面结构测试**

创建 `tests/test_map_contract.py`：

```python
from pathlib import Path
import re
import unittest


ROOT = Path(__file__).resolve().parents[1]
GENERATOR = (ROOT / "generate_map.py").read_text(encoding="utf-8")
OUTPUT = (ROOT / "录取去向地图.html").read_text(encoding="utf-8")


class MapContractTest(unittest.TestCase):
    def test_desktop_stage_exists_in_template_and_output(self):
        template_tokens = [
            'class="destination-stage"',
            'id="left-city-column"',
            'id="right-city-column"',
            'id="connection-layer"',
            "__LEFT_CARDS__",
            "__RIGHT_CARDS__",
        ]
        output_tokens = [
            'class="destination-stage"',
            'id="left-city-column"',
            'id="right-city-column"',
            'id="connection-layer"',
        ]
        for token in template_tokens:
            self.assertIn(token, GENERATOR)
        for token in output_tokens:
            self.assertIn(token, OUTPUT)

    def test_desktop_columns_have_current_cities_in_geographic_order(self):
        left = re.search(
            r'<aside[^>]+id="left-city-column"[^>]*>(.*?)</aside>',
            OUTPUT,
            re.S,
        )
        right = re.search(
            r'<aside[^>]+id="right-city-column"[^>]*>(.*?)</aside>',
            OUTPUT,
            re.S,
        )
        self.assertIsNotNone(left)
        self.assertIsNotNone(right)
        self.assertEqual(
            re.findall(r'data-city="([^"]+)"', left.group(1)),
            ["咸阳", "西安", "武汉", "重庆", "贵阳", "桂林", "广州", "深圳"],
        )
        self.assertEqual(
            re.findall(r'data-city="([^"]+)"', right.group(1)),
            ["长春", "北京", "青岛", "上海", "杭州", "南昌", "台州", "丽水"],
        )

    def test_svg_and_linkage_contract(self):
        for token in (
            "function drawConnections()",
            "function scheduleConnectionDraw()",
            "function setActiveCity(city)",
            "chart.convertToPixel({geoIndex:0}",
            "data-city",
        ):
            self.assertIn(token, OUTPUT)

    def test_responsive_fallback_contract(self):
        self.assertIn("@media (max-width:1023px)", OUTPUT)
        self.assertRegex(
            OUTPUT,
            r'@media \(max-width:1023px\)[\s\S]+?\.city-column[\s\S]+?display:none',
        )
        self.assertRegex(
            OUTPUT,
            r'@media \(max-width:1023px\)[\s\S]+?\.details[\s\S]+?display:block',
        )

    def test_old_desktop_label_rail_is_removed(self):
        self.assertNotIn("smartLabelLayout", OUTPUT)
        self.assertNotIn("labelLinePoints", OUTPUT)


if __name__ == "__main__":
    unittest.main()
```

- [ ] **Step 2: 运行目标测试并确认失败**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract.MapContractTest.test_desktop_stage_exists_in_template_and_output -v
```

Expected: `FAIL`，错误指出 `class="destination-stage"` 不存在。

- [ ] **Step 3: 在生成器模板和静态 HTML 中加入三栏骨架**

将当前单独的 `.map-wrap` 替换为：

```html
<div class="destination-stage">
  <aside class="city-column city-column-left" id="left-city-column">__LEFT_CARDS__</aside>
  <div class="map-wrap"><div id="map"></div></div>
  <aside class="city-column city-column-right" id="right-city-column">__RIGHT_CARDS__</aside>
  <svg class="connection-layer" id="connection-layer" aria-hidden="true"></svg>
</div>
```

在当前 `html = (...)` 替换链中增加：

```python
.replace("__LEFT_CARDS__", left_cards_html)
.replace("__RIGHT_CARDS__", right_cards_html)
```

此步骤先定义：

```python
left_cards_html = ""
right_cards_html = ""
```

静态 HTML 使用同一骨架，但将两个占位符暂时替换为空字符串。

- [ ] **Step 4: 重新运行结构测试**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract.MapContractTest.test_desktop_stage_exists_in_template_and_output -v
```

Expected: `PASS`。

- [ ] **Step 5: 提交结构契约**

```powershell
git add tests/test_map_contract.py generate_map.py 录取去向地图.html
git commit -m "test：定义三栏地图页面契约"
```

## Task 2: 生成左右城市名册

**Files:**
- Modify: `generate_map.py:107-165`
- Modify: `录取去向地图.html:90-120`
- Test: `tests/test_map_contract.py`

- [ ] **Step 1: 运行城市顺序测试并确认失败**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract.MapContractTest.test_desktop_columns_have_current_cities_in_geographic_order -v
```

Expected: `FAIL`，左右栏没有 `data-city` 卡片。

- [ ] **Step 2: 用同一份城市数据生成模型和卡片**

在 `generate_map.py` 中将 `esc` 改为引号安全的实现：

```python
import html as html_lib


def esc(value):
    return html_lib.escape(str(value), quote=True)
```

在读取数据后创建城市模型：

```python
DESKTOP_DIVISION_LNG = 114.5


def build_city_models(city_students, coords):
    models = []
    for city, students in city_students.items():
        lng, lat = coords[city]
        models.append({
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
    return models


def render_desktop_city_card(model):
    rows = "".join(
        '<div class="destination-student">'
        f'<span>{esc(student["name"])}</span>'
        f'<span>{esc(student["university"])}</span>'
        '</div>'
        for student in model["students"]
    )
    return (
        f'<article class="destination-card" data-city="{esc(model["cityKey"])}">'
        '<div class="destination-card-head">'
        f'<span>{esc(model["name"])}</span>'
        f'<span>{model["count"]} 人</span>'
        '</div>'
        f'{rows}</article>'
    )
```

生成左右列：

```python
city_models = build_city_models(city_students, COORDS)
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
left_cards_html = "".join(render_desktop_city_card(model) for model in left_models)
right_cards_html = "".join(render_desktop_city_card(model) for model in right_models)
```

`scatter_data` 从 `city_models` 生成，并保留移动端标签需要的字段：

```python
scatter_data = []
for model in city_models:
    detail = f'{model["count"]} 人<br/>' + "<br/>".join(
        f'{student["name"]}（{student["university"]}）'
        for student in model["students"]
    )
    scatter_data.append({
        "name": model["name"],
        "cityKey": model["cityKey"],
        "side": model["side"],
        "value": [*model["coord"], model["count"]],
        "detail": detail,
        "people": [student["name"] for student in model["students"]],
        "label": {"position": "left" if model["side"] == "right" else "right"},
    })
```

- [ ] **Step 3: 将当前 16 个城市卡同步到静态 HTML**

静态 HTML 中的左列顺序必须为：

```text
咸阳、西安、武汉、重庆、贵阳、桂林、广州、深圳
```

右列顺序必须为：

```text
长春、北京、青岛、上海、杭州、南昌、台州、丽水
```

每张卡包含 `class="destination-card"` 和 `data-city="城市名"`。

- [ ] **Step 4: 运行城市顺序测试**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract.MapContractTest.test_desktop_columns_have_current_cities_in_geographic_order -v
```

Expected: `PASS`，左右各 8 个城市且顺序完全一致。

- [ ] **Step 5: 提交城市名册生成**

```powershell
git add generate_map.py 录取去向地图.html tests/test_map_contract.py
git commit -m "feat：生成桌面城市名册"
```

## Task 3: 完成三栏样式和移动端回退

**Files:**
- Modify: `generate_map.py:178-240`
- Modify: `录取去向地图.html:10-80`
- Test: `tests/test_map_contract.py`

- [ ] **Step 1: 运行响应式契约测试并确认失败**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract.MapContractTest.test_responsive_fallback_contract -v
```

Expected: `FAIL`，缺少 `1023px` 回退规则。

- [ ] **Step 2: 加入桌面三栏和紧凑卡片样式**

将以下 CSS 同步加入生成器模板和静态 HTML：

```css
.container{max-width:1600px;padding:24px 20px;}
.hero{align-items:center;padding-bottom:14px;margin-bottom:14px;}
.eyebrow{margin-bottom:6px;}
.hero h1{font-size:48px;line-height:1;}
.hero .subtitle{margin-top:6px;}
.stat .num{font-size:30px;}
.stat .num.small{font-size:22px;}
.hint{margin:0 0 10px;}
.destination-stage{
  position:relative;
  display:grid;
  grid-template-columns:220px minmax(0,1fr) 220px;
  gap:12px;
  height:clamp(540px,calc(100vh - 150px),680px);
  margin-bottom:28px;
}
.city-column{
  display:flex;
  flex-direction:column;
  gap:6px;
  min-width:0;
  overflow:hidden;
  position:relative;
  z-index:3;
}
.destination-card{
  background:rgba(20,35,54,.94);
  border:1px solid #344b67;
  border-left:3px solid #f4a261;
  border-radius:4px;
  padding:7px 9px;
  transition:border-color .18s,background-color .18s,opacity .18s;
}
.destination-card.is-active{
  background:#1c3048;
  border-color:#f4a261;
}
.destination-card.is-muted{opacity:.42;}
.destination-card-head{
  display:flex;
  justify-content:space-between;
  gap:8px;
  margin-bottom:4px;
  padding-bottom:4px;
  border-bottom:1px solid #344b67;
  color:#f4a261;
  font-family:var(--serif);
  font-size:13px;
  line-height:1.2;
}
.destination-student{
  display:grid;
  grid-template-columns:minmax(42px,auto) minmax(0,1fr);
  gap:7px;
  font-size:10px;
  line-height:1.35;
}
.destination-student span:last-child{
  color:#8fa0b5;
  text-align:right;
  overflow-wrap:anywhere;
}
.destination-stage .map-wrap{
  height:100%;
  margin:0;
  min-width:0;
  position:relative;
  z-index:1;
}
.destination-stage #map{height:100%;}
.connection-layer{
  position:absolute;
  inset:0;
  width:100%;
  height:100%;
  pointer-events:none;
  z-index:2;
  overflow:visible;
}
.connection-layer path{
  fill:none;
  stroke:#7b8ba0;
  stroke-width:1;
  stroke-dasharray:5 5;
  opacity:.38;
  transition:stroke .18s,stroke-width .18s,opacity .18s;
}
.connection-layer path.is-active{
  stroke:#f4a261;
  stroke-width:2;
  stroke-dasharray:none;
  opacity:1;
}
.connection-layer path.is-muted{opacity:.12;}
.details{display:none;}
@media (min-width:1280px){
  .destination-stage{grid-template-columns:240px minmax(0,1fr) 240px;}
}
```

- [ ] **Step 3: 保留小视口现有结构**

加入：

```css
@media (max-width:1023px){
  .destination-stage{display:block;height:auto;margin-bottom:52px;}
  .city-column,.connection-layer{display:none;}
  .destination-stage .map-wrap{height:auto;}
  .destination-stage #map{height:440px;}
  .details{display:block;}
}
```

保留现有 `max-width:768px` 标题和统计规则。

- [ ] **Step 4: 运行响应式契约测试**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract.MapContractTest.test_responsive_fallback_contract -v
```

Expected: `PASS`。

- [ ] **Step 5: 提交三栏样式**

```powershell
git add generate_map.py 录取去向地图.html tests/test_map_contract.py
git commit -m "feat：建立桌面三栏地图布局"
```

## Task 4: 绘制并更新 SVG 引导曲线

**Files:**
- Modify: `generate_map.py:270-390`
- Modify: `录取去向地图.html:110-240`
- Test: `tests/test_map_contract.py`

- [ ] **Step 1: 运行 SVG 契约测试并确认失败**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract.MapContractTest.test_svg_and_linkage_contract -v
```

Expected: `FAIL`，缺少 `drawConnections()`。

- [ ] **Step 2: 删除桌面标签边栏逻辑**

删除 `smartLabelLayout`、`useLeaderLines`、`labelLine` 和 `labelLinePoints`。系列仅保留移动端标签定义：

```javascript
label:{
  show:window.innerWidth < 1024,
  position:'right',
  distance:8,
  formatter:fmtLabel,
  rich:{
    city:{color:'#f4a261',fontSize:13,fontWeight:600,fontFamily:'STSong,serif',lineHeight:20},
    ppl:{color:'#e0e1dd',fontSize:10,lineHeight:14}
  },
  backgroundColor:'rgba(13,27,42,0.78)',
  padding:[6,9],
  borderRadius:4,
  borderColor:'rgba(244,162,97,0.35)',
  borderWidth:0.5
},
labelLayout:{hideOverlap:true}
```

- [ ] **Step 3: 实现曲线调度和绘制**

在 `chart.setOption(...)` 后加入：

```javascript
var stage = document.querySelector('.destination-stage');
var svgLayer = document.getElementById('connection-layer');
var mapElement = document.getElementById('map');
var cardByCity = {};
var drawFrame = null;

document.querySelectorAll('.destination-card[data-city]').forEach(function(card){
  cardByCity[card.dataset.city] = card;
});

function isDesktopLayout(){
  return window.innerWidth >= 1024;
}

function scheduleConnectionDraw(){
  if(drawFrame !== null){ cancelAnimationFrame(drawFrame); }
  drawFrame = requestAnimationFrame(function(){
    drawFrame = null;
    drawConnections();
  });
}

function drawConnections(){
  if(!svgLayer || !stage || !isDesktopLayout()){
    if(svgLayer){ svgLayer.replaceChildren(); }
    return;
  }

  var stageRect = stage.getBoundingClientRect();
  var mapRect = mapElement.getBoundingClientRect();
  svgLayer.setAttribute('viewBox','0 0 '+stageRect.width+' '+stageRect.height);
  svgLayer.replaceChildren();

  scatterData.forEach(function(city){
    var card = cardByCity[city.cityKey || city.name];
    var pixel = chart.convertToPixel({geoIndex:0},[city.value[0],city.value[1]]);
    if(!card || !pixel || !Number.isFinite(pixel[0]) || !Number.isFinite(pixel[1])){ return; }
    if(pixel[0] < 0 || pixel[0] > mapRect.width || pixel[1] < 0 || pixel[1] > mapRect.height){ return; }

    var cardRect = card.getBoundingClientRect();
    var fromLeft = city.side === 'left';
    var startX = (fromLeft ? cardRect.right : cardRect.left)-stageRect.left;
    var startY = cardRect.top+cardRect.height/2-stageRect.top;
    var endX = mapRect.left-stageRect.left+pixel[0];
    var endY = mapRect.top-stageRect.top+pixel[1];
    var controlX = startX+(endX-startX)*0.52;
    var path = document.createElementNS('http://www.w3.org/2000/svg','path');
    path.dataset.city = city.cityKey || city.name;
    path.setAttribute('d','M '+startX+' '+startY+' C '+controlX+' '+startY+', '+controlX+' '+endY+', '+endX+' '+endY);
    svgLayer.appendChild(path);
  });
}

chart.on('finished',scheduleConnectionDraw);
chart.on('georoam',scheduleConnectionDraw);
new ResizeObserver(function(){
  chart.resize();
  scheduleConnectionDraw();
}).observe(stage);
```

- [ ] **Step 4: 更新原有 `georoam` 和 `resize` 处理**

`georoam` 仍更新移动端 `curFull`，但只在小视口设置标签：

```javascript
chart.on('georoam',function(){
  var zoom = 1;
  try { zoom = chart.getOption().geo[0].zoom || 1; } catch(e){}
  curFull = zoom >= ZOOM_FULL;
  if(!isDesktopLayout()){
    chart.setOption({series:[{label:{show:true,formatter:fmtLabel},labelLayout:{hideOverlap:true}}]});
  }
  scheduleConnectionDraw();
});
```

移除旧的 `roamTimer`。

- [ ] **Step 5: 运行 SVG 和旧逻辑测试**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract.MapContractTest.test_svg_and_linkage_contract tests.test_map_contract.MapContractTest.test_old_desktop_label_rail_is_removed -v
```

Expected: 两项 `PASS`。

- [ ] **Step 6: 提交曲线绘制**

```powershell
git add generate_map.py 录取去向地图.html tests/test_map_contract.py
git commit -m "feat：连接城市名册与地图散点"
```

## Task 5: 加入卡片、曲线和散点联动

**Files:**
- Modify: `generate_map.py:330-410`
- Modify: `录取去向地图.html:190-280`
- Test: `tests/test_map_contract.py`

- [ ] **Step 1: 扩展联动契约测试**

在 `test_svg_and_linkage_contract` 的 token 列表加入：

```python
"chart.dispatchAction({type:'highlight'",
"chart.dispatchAction({type:'downplay'",
"card.classList.toggle('is-active'",
"path.classList.toggle('is-active'",
```

- [ ] **Step 2: 运行测试并确认失败**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract.MapContractTest.test_svg_and_linkage_contract -v
```

Expected: `FAIL`，缺少 `dispatchAction`。

- [ ] **Step 3: 实现统一高亮状态**

加入：

```javascript
var activeCity = null;

function setActiveCity(city){
  activeCity = city || null;
  document.querySelectorAll('.destination-card[data-city]').forEach(function(card){
    var matches = card.dataset.city === activeCity;
    card.classList.toggle('is-active',matches);
    card.classList.toggle('is-muted',Boolean(activeCity) && !matches);
  });
  svgLayer.querySelectorAll('path[data-city]').forEach(function(path){
    var matches = path.dataset.city === activeCity;
    path.classList.toggle('is-active',matches);
    path.classList.toggle('is-muted',Boolean(activeCity) && !matches);
  });
  chart.dispatchAction({type:'downplay',seriesIndex:0});
  if(activeCity){
    var dataIndex = scatterData.findIndex(function(item){
      return (item.cityKey || item.name) === activeCity;
    });
    if(dataIndex >= 0){
      chart.dispatchAction({type:'highlight',seriesIndex:0,dataIndex:dataIndex});
    }
  }
}

Object.keys(cardByCity).forEach(function(city){
  var card = cardByCity[city];
  card.addEventListener('mouseenter',function(){ setActiveCity(city); });
  card.addEventListener('mouseleave',function(){ setActiveCity(null); });
});

chart.on('mouseover',{seriesIndex:0},function(params){
  setActiveCity(params.data.cityKey || params.name);
});
chart.on('mouseout',{seriesIndex:0},function(){
  setActiveCity(null);
});
```

在 `drawConnections()` 的 `scatterData.forEach(...)` 完成后恢复当前高亮，确保缩放和拖动重绘不丢失状态：

```javascript
if(activeCity){
  svgLayer.querySelectorAll('path[data-city]').forEach(function(path){
    var matches = path.dataset.city === activeCity;
    path.classList.toggle('is-active',matches);
    path.classList.toggle('is-muted',!matches);
  });
}
```

- [ ] **Step 4: 运行联动契约测试**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract.MapContractTest.test_svg_and_linkage_contract -v
```

Expected: `PASS`。

- [ ] **Step 5: 提交联动交互**

```powershell
git add generate_map.py 录取去向地图.html tests/test_map_contract.py
git commit -m "feat：联动城市卡曲线与散点"
```

## Task 6: 加入初始化保护和海外信息条

**Files:**
- Modify: `generate_map.py:150-180,260-430`
- Modify: `录取去向地图.html:95-300`
- Test: `tests/test_map_contract.py`

- [ ] **Step 1: 添加错误和海外契约测试**

加入：

```python
    def test_error_and_overseas_contract(self):
        for token in (
            'class="overseas-strip"',
            "window.echarts",
            "echarts.getMap('china')",
            'class="map-error"',
        ):
            self.assertIn(token, OUTPUT)
```

- [ ] **Step 2: 运行测试并确认失败**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract.MapContractTest.test_error_and_overseas_contract -v
```

Expected: `FAIL`，缺少 `overseas-strip`。

- [ ] **Step 3: 生成海外信息条**

```python
def render_overseas_strip(overseas):
    if not overseas:
        return ""
    items = "".join(
        f'<span><b>{esc(name)}</b>{esc(university)}</span>'
        for name, university in overseas
    )
    return f'<div class="overseas-strip"><strong>海外</strong>{items}</div>'


overseas_strip_html = render_overseas_strip(overseas)
```

将 `__OVERSEAS_STRIP__` 放在三栏主体上方，并在替换链中写入该变量。

- [ ] **Step 4: 在图表初始化前检查本地脚本**

将图表启动代码包进：

```javascript
function initDestinationMap(){
  var mapElement = document.getElementById('map');
  if(!window.echarts || !echarts.getMap('china')){
    mapElement.innerHTML = '<div class="map-error">地图资源加载失败，请检查 assets/v6 目录。</div>';
    return;
  }

  // 现有 chart 初始化、SVG 绘制和联动代码放在这里。
}

initDestinationMap();
```

加入：

```css
.overseas-strip{display:flex;align-items:center;gap:12px;margin:0 0 10px;padding:8px 12px;border:1px solid rgba(231,111,81,.5);color:#9babc0;font-size:11px;}
.overseas-strip strong{color:#e76f51;}
.overseas-strip span{display:flex;gap:5px;}
.overseas-strip b{color:#e0e1dd;}
.map-error{height:100%;display:grid;place-items:center;color:#e76f51;font-size:13px;}
```

- [ ] **Step 5: 运行全部契约测试**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract -v
```

Expected: 6 tests `PASS`。

- [ ] **Step 6: 提交保护和海外信息**

```powershell
git add generate_map.py 录取去向地图.html tests/test_map_contract.py
git commit -m "feat：补充海外信息与地图错误状态"
```

## Task 7: 完成静态与浏览器验证

**Files:**
- Modify: `generate_map.py`
- Modify: `录取去向地图.html`
- Test: `tests/test_map_contract.py`

- [ ] **Step 1: 运行 Python 与 JavaScript 语法检查**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -c "compile(open('generate_map.py', encoding='utf-8').read(), 'generate_map.py', 'exec')"
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe' -e "const fs=require('fs');const s=fs.readFileSync('录取去向地图.html','utf8');const m=s.match(/<script>\\s*([\\s\\S]*?)<\\/script>\\s*<\\/body>/);if(!m)throw new Error('inline script not found');new Function(m[1])"
```

Expected: 两条命令退出码均为 0。

- [ ] **Step 2: 运行全部契约测试**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_map_contract -v
```

Expected: 全部 `PASS`。

- [ ] **Step 3: 启动离线预览**

Run:

```powershell
& 'C:\Users\Sheldon\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m http.server 8000 --bind 127.0.0.1
```

Open:

```text
http://127.0.0.1:8000/%E5%BD%95%E5%8F%96%E5%8E%BB%E5%90%91%E5%9C%B0%E5%9B%BE.html
```

- [ ] **Step 4: 验证三个桌面视口**

用浏览器自动化依次设置 `1440x900`、`1280x900`、`1024x768`，每个视口验证：

```text
左栏城市数 = 8
右栏城市数 = 8
document.body.scrollWidth <= window.innerWidth
控制台 error 数 = 0
```

截图检查 16 张城市卡均未互相覆盖，城市名、姓名和院校没有溢出。

- [ ] **Step 5: 验证曲线和悬停**

在 `1280x900` 视口执行：

```text
悬停“北京”卡片 -> 北京卡、北京曲线、北京散点高亮
移开 -> 全部恢复默认
地图放大两级 -> 北京曲线终点仍落在北京散点
拖动地图 -> 所有当前可见散点的曲线终点同步移动
```

截图保存当前状态，确认曲线不穿过左右城市卡文字。

- [ ] **Step 6: 验证小视口回归**

在 `390x844` 验证：

```text
左右城市列不可见
SVG 曲线不可见
地图可见
下方录取明细可见
document.body.scrollWidth <= window.innerWidth
控制台 error 数 = 0
```

- [ ] **Step 7: 检查生成器同步限制**

当前 Codex Python 环境没有 `pyecharts`。不要安装依赖或伪造完整生成结果。执行：

```powershell
git diff --check
git status --short
```

确认 `generate_map.py` 和 `录取去向地图.html` 的模板代码保持同步，并在交付说明中记录未运行 Excel 到 HTML 的完整生成流程。

- [ ] **Step 8: 提交验证修正**

如浏览器验证产生代码修正：

```powershell
git add generate_map.py 录取去向地图.html tests/test_map_contract.py
git commit -m "fix：完成三栏地图桌面回归"
```

如果没有代码修正，不创建空提交。
