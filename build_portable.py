"""校验嵌入版 Python 与 wheel 的 SHA-256 及干净 `metrics.json`，仅按白名单组装 Windows x64 便携 ZIP。"""
import argparse
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile, ZIP_DEFLATED

ROOT = Path(__file__).resolve().parent
FILES = """agent_adapters agent_review audit audit_summary baseline_mapping baselines cloud_profiles
cloud_workbook contributions datasets definition_checks diagnostics evidence excel_export history_store
metric_config metric_drafts metric_registry model model_numbers operations report_md reproduction run_comparison server source_manifest standards
workbook_layout workbook_profile workbook_reader self_test""".split()
ASSETS = ["web/app.js", "web/report.js", "web/style.css", "web/index.html", "启动看板.cmd", "登录稽核 Codex.cmd",
          "web/dashboard.js", "web/vendor/echarts-6.1.0.min.js", "web/vendor/echarts-LICENSE.txt",
          "web/vendor/echarts-NOTICE.txt", "web/vendor/echarts-LICENSE-d3.txt",
          "docs/images/dashboard.png", "docs/images/report.png",
          "README.md", "LICENSE", "metrics.json", "requirements.txt"]
ARCHIVES = {
    "python-3.14.11-embed-amd64.zip": "52b9775fe08eb7344068fb2ea161482cd78fdccbbe921603271cd60aaaec5964",
    "wheels/openpyxl-3.1.5-py2.py3-none-any.whl": "5282c12b107bffeef825f4617dc029afaf41d0ea60823bbb665ef3079dc79de2",
    "wheels/et_xmlfile-2.0.0-py3-none-any.whl": "7a91720bc756843502c3b7504c77b8fe44217c85c537d85037f0f536151b2caa",
    "wheels/python_calamine-0.10.0-cp314-cp314-win_amd64.whl": "bfc613caf2486f4bcd956ea3dadb033e09fe921e77a6d4dd2e023f2e3d5a2075",
}


def build(inputs, destination):
    for name in ASSETS:
        path = ROOT / name
        if not path.is_file() or not path.stat().st_size:
            raise ValueError(f"便携包文件缺失或为空，已停止构建：{name}")
    # Local approvals may contain private SQL. Require the reviewed stock configuration.
    config = (ROOT / "metrics.json").read_bytes()
    if sha256(config.replace(b"\r\n", b"\n")).hexdigest() != "3a326627d2e94d6060c979d0acc21edfc45c8a34d5b0d96a234dbfa675cf4437":
        raise ValueError("当前指标配置与发行模板不同，禁止携带个人口径打包。请使用干净源码。")
    destination.mkdir(parents=True, exist_ok=True)
    target = destination / "MetricAudit-Windows-x64.zip"
    with TemporaryDirectory(dir=destination) as temp:
        archive = Path(temp) / target.name
        with ZipFile(archive, "w", ZIP_DEFLATED) as out:
            for name in [*ASSETS, *(f+".py" for f in FILES)]:
                data = config if name == "metrics.json" else (ROOT / name).read_bytes()
                out.writestr("MetricAudit/" + name, data)
            for name, expected in ARCHIVES.items():
                path = inputs / name
                if sha256(path.read_bytes()).hexdigest() != expected:
                    raise ValueError(f"请核实发行文件指纹 {name}")
                with ZipFile(path) as src:
                    prefix = "runtime/" if path.suffix == ".zip" else "packages/"
                    for member in src.namelist():
                        content = src.read(member)
                        if member == "python314._pth":
                            content = b"python314.zip\r\n.\r\n..\\packages\r\n..\r\n"
                        out.writestr("MetricAudit/" + prefix + member, content)
        with ZipFile(archive) as package:
            if package.testzip():
                raise ValueError("压缩包校验失败。")
            print("Unpacked bytes", sum(i.file_size for i in package.infolist()))
        archive.replace(target)
    checksum = sha256(target.read_bytes()).hexdigest()
    target.with_suffix(".zip.sha256").write_text(checksum + "  " + target.name + "\n", encoding="ascii")
    print(target, target.stat().st_size, checksum)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("inputs", type=Path)
    parser.add_argument("destination", type=Path)
    args = parser.parse_args()
    build(args.inputs, args.destination)
