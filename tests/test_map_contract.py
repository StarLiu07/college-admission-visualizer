import html
import json
from pathlib import Path
import re
import unittest


ROOT = Path(__file__).resolve().parents[1]
GENERATOR = (ROOT / "generate_map.py").read_text(encoding="utf-8")
OUTPUT = (ROOT / "录取去向地图.html").read_text(encoding="utf-8")


def scatter_data():
    match = re.search(r"var scatterData = (.*?);\s*var maxCount", OUTPUT, re.S)
    if not match:
        raise AssertionError("generated scatter data is missing")
    return json.loads(match.group(1))


def desktop_cards():
    cards = re.findall(
        r'<article class="destination-card" data-city="([^"]+)"[^>]*>(.*?)</article>',
        OUTPUT,
        re.S,
    )
    return {html.unescape(city): body for city, body in cards}


class MapContractTest(unittest.TestCase):
    def test_current_summary_and_class_label(self):
        self.assertIn("江西师大附中赣江院高三(22)班", OUTPUT)
        self.assertRegex(OUTPUT, r'<span class="num">33</span><span class="label">位同学</span>')
        self.assertRegex(OUTPUT, r'<span class="num">20</span><span class="label">个国内去向</span>')
        self.assertRegex(OUTPUT, r'<span class="num">2</span><span class="label">位海外</span>')

    def test_student_names_are_masked_but_teacher_names_are_not(self):
        for original, masked in (("叶钊勇", "叶*勇"), ("刘欣", "刘*")):
            self.assertIn(masked, OUTPUT)
            self.assertNotIn(original, OUTPUT)
        self.assertIn('<span class="teacher-name">梁泉</span>', OUTPUT)
        self.assertNotIn('<span class="teacher-name">梁权</span>', OUTPUT)

    def test_generated_output_has_no_placeholders(self):
        placeholders = re.findall(r"__[A-Z_]+__", OUTPUT)
        self.assertEqual(placeholders, [])

    def test_domestic_data_matches_desktop_and_mobile_views(self):
        data = scatter_data()
        cards = desktop_cards()
        self.assertEqual(len(data), 20)
        self.assertEqual(set(cards), {item["cityKey"] for item in data})
        self.assertEqual(sum(item["value"][2] for item in data), 31)

        details = re.search(r'<div class="city-list">(.*?)</div>\s*</section>', OUTPUT, re.S)
        self.assertIsNotNone(details)
        detail_html = details.group(1)
        for item in data:
            card = cards[item["cityKey"]]
            self.assertIn(html.escape(item["name"]), card)
            for person in item["people"]:
                encoded_name = html.escape(person)
                self.assertIn(encoded_name, card)
                self.assertIn(encoded_name, detail_html)

    def test_overseas_data_appears_in_strip_and_details(self):
        strip = re.search(r'<div class="overseas-strip">(.*?)</div>', OUTPUT, re.S)
        self.assertIsNotNone(strip)
        details = re.search(
            r'<div class="city-card overseas">(.*?)</ul></div>', OUTPUT, re.S
        )
        self.assertIsNotNone(details)
        for name, university in (
            ("邝*霏", "厦门大学马来西亚分校"),
            ("叶*文", "奥克兰大学"),
        ):
            self.assertIn(name, strip.group(1))
            self.assertIn(university, strip.group(1))
            self.assertIn(name, details.group(1))
            self.assertIn(university, details.group(1))

    def test_inline_json_is_html_safe(self):
        match = re.search(r"var scatterData = (.*?);\s*var maxCount", OUTPUT, re.S)
        self.assertIsNotNone(match)
        encoded = match.group(1)
        for unsafe in ("&", "<", ">"):
            self.assertNotIn(unsafe, encoded)
        self.assertIn("def json_for_script(value):", GENERATOR)
        self.assertIn('html_lib.escape(str(s), quote=True)', GENERATOR)

    def test_generator_writes_beside_itself(self):
        self.assertIn('os.path.dirname(os.path.abspath(__file__))', GENERATOR)
        self.assertNotIn('OUT = r"D:\\\\虔竹大学图', GENERATOR)
        self.assertIn('"录取去向地图.html"', GENERATOR)

    def test_three_column_route_and_keyboard_contract(self):
        tokens = (
            'class="destination-stage"',
            'class="city-column city-column-left"',
            'class="city-column city-column-right"',
            'id="connection-layer"',
            "route-group",
            "route-line",
            "route-terminal-card",
            "route-terminal-map",
            "chart.convertToPixel({geoIndex:0}",
            "chart.on('georoam'",
            "chart.on('finished'",
            "requestAnimationFrame",
            "{passive:true}",
            "addEventListener('mouseenter'",
            "addEventListener('focus'",
            "addEventListener('blur'",
            "dispatchAction({type:'highlight'",
            "dispatchAction({type:'downplay'",
        )
        for token in tokens:
            self.assertIn(token, OUTPUT)

    def test_responsive_accessibility_and_failure_contract(self):
        tokens = (
            "@media (max-width:1023px)",
            "@media (prefers-reduced-motion:reduce)",
            "@media (forced-colors:active)",
            ":focus-visible",
            "prefers-reduced-motion:reduce",
            "if(!window.echarts || !echarts.getMap('china'))",
            "地图资源加载失败",
            "aria-label=",
            'tabindex="0"',
        )
        for token in tokens:
            self.assertIn(token, OUTPUT)

    def test_desktop_cards_fit_without_scroll_and_map_labels_are_hidden(self):
        self.assertIn("flex:var(--card-weight,1.65) 1 0", OUTPUT)
        self.assertIn("overflow:hidden;scrollbar-width:none", OUTPUT)
        self.assertIn('style="--card-weight:', OUTPUT)
        self.assertRegex(
            OUTPUT,
            r"type:'effectScatter',[\s\S]+?label:\{\s*show:false,",
        )
        self.assertNotIn("label:{show:true,formatter:fmtLabel}", OUTPUT)

    def test_notice_precedes_destination_stage(self):
        self.assertLess(GENERATOR.index("__WARN__"), GENERATOR.index('<main class="destination-stage">'))

    def test_teacher_band_and_cartoon_assets_are_generated(self):
        self.assertIn("TEACHERS = [", GENERATOR)
        self.assertIn('class="teacher-band"', OUTPUT)
        self.assertEqual(OUTPUT.count('class="teacher-slot"'), 8)
        self.assertIn("课任老师", OUTPUT)
        for subject, name in (
            ("语文", "黄东"),
            ("数学", "曾艳"),
            ("英语", "易灵"),
            ("物理", "钟铮"),
            ("化学", "钟海英"),
            ("生物", "梁泉"),
            ("地理", "王善平"),
            ("体育", "卢和春"),
        ):
            self.assertIn(f'<span class="teacher-subject">{subject}</span>', OUTPUT)
            self.assertIn(f'<span class="teacher-name">{name}</span>', OUTPUT)
        self.assertIn("assets/school-badge.jpg", OUTPUT)
        self.assertTrue((ROOT / "assets/school-badge.jpg").is_file())
        for asset in (
            "assets/stickers/graduate-mascot.svg",
            "assets/stickers/books-pencil.svg",
            "assets/stickers/paper-plane.svg",
            "assets/stickers/sparkles.svg",
        ):
            self.assertIn(asset, OUTPUT)
            self.assertTrue((ROOT / asset).is_file(), asset)

    def test_page_uses_only_local_runtime_assets(self):
        sources = re.findall(r'<script\s+src="([^"]+)"', OUTPUT)
        self.assertEqual(sources, ["assets/v6/echarts.min.js", "assets/v6/maps/china.js"])
        output_without_svg_namespace = OUTPUT.replace(
            "http://www.w3.org/2000/svg", ""
        )
        self.assertNotRegex(output_without_svg_namespace, r"https?://")
        self.assertNotIn("@import", OUTPUT)
        self.assertNotIn("fonts.googleapis", OUTPUT)

    def test_reference_poster_art_assets_are_local(self):
        self.assertIn('href="assets/poster.css"', OUTPUT)
        self.assertTrue((ROOT / "assets/poster.css").is_file())
        self.assertIn('class="food-rail food-rail-left"', OUTPUT)
        self.assertIn('class="food-rail food-rail-right"', OUTPUT)
        for asset in (
            "assets/food/items/tanghulu.png",
            "assets/food/items/roujiamo.png",
            "assets/food/items/biangbiang-noodles.png",
            "assets/food/items/xiaolongbao.png",
            "assets/food/items/steamed-fish.png",
            "assets/food/items/dongpo-pork.png",
            "assets/food/items/copper-hotpot.png",
            "assets/food/items/guilin-noodles.png",
            "assets/food/items/lamb-skewers.png",
            "assets/food/items/cantonese-dim-sum.png",
            "assets/food/items/jiangxi-rice-noodles.png",
            "assets/food/items/beijing-roast-duck.png",
        ):
            self.assertTrue((ROOT / asset).is_file(), asset)
            self.assertIn(asset, OUTPUT)
        self.assertNotIn("food-rail-left.svg", OUTPUT)
        self.assertNotIn("food-rail-right.svg", OUTPUT)


if __name__ == "__main__":
    unittest.main()
