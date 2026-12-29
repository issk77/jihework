"""检查静态路由与脚本加载顺序、便携包资源清单、图表容器、报告筛选和缺库提示，并扫描远程资源引用。"""
from html.parser import HTMLParser
import re
import unittest

from build_portable import ASSETS, ROOT
from server import STATIC_PATHS


class Scripts(HTMLParser):
    def __init__(self):
        super().__init__()
        self.tags = []

    def handle_starttag(self, tag, attrs):
        if tag == "script":
            self.tags.append(dict(attrs))


class DashboardTest(unittest.TestCase):
    def test_local_scripts(self):
        scripts = Scripts()
        scripts.feed((ROOT / "web/index.html").read_text(encoding="utf-8"))
        scripts.close()
        self.assertEqual(STATIC_PATHS["/"][0], "index.html")
        routes = ["/vendor/echarts-6.1.0.min.js", "/dashboard.js", "/report.js", "/app.js"]
        self.assertEqual([tag.get("src") for tag in scripts.tags], routes)
        for tag in scripts.tags:
            route = tag["src"]
            with self.subTest(route=route):
                self.assertIn("defer", tag)
                self.assertNotIn("async", tag)
                self.assertIn(route, STATIC_PATHS)
                path, mime = STATIC_PATHS[route]
                self.assertEqual("/" + path, route)
                self.assertIn("javascript", mime)
                self.assertIn("web/" + path, ASSETS)
                self.assertGreater((ROOT / "web" / path).stat().st_size, 0)
        for notice in ("LICENSE", "LICENSE-d3", "NOTICE"):
            path = f"web/vendor/echarts-{notice}.txt"
            self.assertIn(path, ASSETS)
            self.assertGreater((ROOT / path).stat().st_size, 0)

    def test_report_wiring(self):
        dashboard = (ROOT / "web/dashboard.js").read_text(encoding="utf-8")
        report = (ROOT / "web/report.js").read_text(encoding="utf-8")
        # 报告挂载整个面板，四个图表容器由 dashboardPanel 生成。
        self.assertIn("dashboardPanel()", report)
        self.assertIn("bindDashboard()", report)
        self.assertIn("dashboard.update(visible)", report)
        self.assertIn('$("#metric-dashboard")', report)
        for name in ("metric-dashboard", "monthly-comparison", "filter-status", "clear-filters"):
            owner = report if name in ("filter-status", "clear-filters") else dashboard
            self.assertEqual(owner.count(f'id="{name}"'), 1, name)
            self.assertIn(f'$("#{name}")', dashboard)
        self.assertEqual(dashboard.count('id="chart-${id}"'), 1)
        self.assertEqual(len(re.findall(r'\$\("#chart-"\s*\+\s*id\)', dashboard)), 2)
        panels = re.findall(r'\bpanel\(\s*"([^"]+)"', dashboard)
        self.assertCountEqual(panels, ["trend", "units", "waterfall", "heat"])
        # 趋势与品类共用循环，瀑布图和热力图直接调用 plot。
        loop = re.search(r'for\s*\(const\s*\[id,\s*key\]\s+of\s+([^)]+)\)', dashboard)
        self.assertIsNotNone(loop)
        drawn = re.findall(r'\[\s*"([^"]+)"\s*,', loop[1])
        drawn += re.findall(r'\bplot\(\s*"([^"]+)"', dashboard)
        self.assertEqual(set(drawn), set(panels))
        self.assertCountEqual(re.findall(r'\bchoose\(\s*"([^"]+)"', dashboard), ["trend", "waterfall"])
        self.assertRegex(dashboard, r'!window\.echarts\s*\?\s*"本地图表库未加载，请查看对账明细。"')

    def test_no_cdn(self):
        # 保留文档链接、许可声明和可选模型 API，检查仓库各处的 CDN 与远程静态资源。
        remote = re.compile(
            rb"//(?:[\w-]+\.)*(?:[\w-]*cdn[\w-]*|jsdelivr|unpkg|cloudfront|googleapis|gstatic)\."
            rb"""|//[\w.-]+(?::\d+)?/[^\s"'<>]*?\.(?:m?js|css|woff2?|ttf)\b"""
            rb"""|(?:\b(?:src|href)\s*=|url\(|@import\s+)\s*["']?(?:https?:)?//""", re.I)
        ignored = {".git", ".deps", ".tmp", ".edge-test", "data", "reports"}
        for folder, dirs, files in ROOT.walk():
            if folder == ROOT:
                dirs[:] = [d for d in dirs if d not in ignored]
            for name in files:
                path = folder / name
                if path.suffix.lower() in {".pyc", ".xlsx", ".xls", ".xlsb", ".sqlite3", ".zip", ".whl"}:
                    continue
                if hit := remote.search(path.read_bytes()):
                    self.fail(f"{path.relative_to(ROOT)} 含远程资源引用 {hit.group()!r}")


if __name__ == "__main__":
    unittest.main(verbosity=2)
