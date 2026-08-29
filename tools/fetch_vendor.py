"""下载 PD01 打印驱动（TiMini-Print）源码到 vendor/。

timiniprint 没有发布到 PyPI，必须 vendored 使用。仓库里不存第三方源码，
改由本脚本按需获取，保持仓库轻量。

用法：
    python tools/fetch_vendor.py
"""

from __future__ import annotations

import io
import shutil
import sys
import urllib.request
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
VENDOR = ROOT / "vendor"

# 上游仓库（Apache-2.0）
UPSTREAM_ZIP = "https://codeload.github.com/Dejniel/TiMini-Print/zip/refs/heads/master"
# 兜底镜像（主站 zip 包）
FALLBACK_ZIP = "https://github.com/Dejniel/TiMini-Print/archive/refs/heads/master.zip"

# 需要从上游拷贝的目录
WANTED_PKG = "timiniprint"


def download(url: str, timeout: int = 120) -> bytes:
    print(f"下载 {url} ...")
    with urllib.request.urlopen(url, timeout=timeout) as r:
        data = r.read()
    print(f"  收到 {len(data) / 1024:.0f} KB")
    return data


def main() -> int:
    if (VENDOR / WANTED_PKG / "data" / "printer_models.json").exists():
        print(f"vendor/{WANTED_PKG} 已存在，跳过。如需更新请先删除该目录。")
        return 0

    raw = None
    for url in (UPSTREAM_ZIP, FALLBACK_ZIP):
        try:
            raw = download(url)
            break
        except Exception as e:
            print(f"  失败：{e}")
    if raw is None:
        print("下载失败。请手动下载 TiMini-Print 源码，")
        print(f"把其中的 timiniprint/ 目录放到 {VENDOR / WANTED_PKG}")
        return 1

    VENDOR.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(io.BytesIO(raw)) as z:
        names = z.namelist()
        prefix = names[0].split("/")[0] + "/"   # 形如 TiMini-Print-master/
        src = f"{prefix}{WANTED_PKG}/"
        members = [n for n in names if n.startswith(src)]
        if not members:
            print(f"压缩包里找不到 {src}")
            return 1
        print(f"解压 {len(members)} 个文件 ...")
        z.extractall(VENDOR, members=members)
        # 连同 LICENSE / NOTICE 一起带上，满足 Apache-2.0 署名要求
        for extra in ("LICENSE", "NOTICE"):
            if f"{prefix}{extra}" in names:
                z.extract(f"{prefix}{extra}", VENDOR)

    # 解压后是 vendor/TiMini-Print-master/timiniprint，提到 vendor/timiniprint
    extracted = VENDOR / prefix.rstrip("/")
    pkg_dst = VENDOR / WANTED_PKG
    if pkg_dst.exists():
        shutil.rmtree(pkg_dst)
    shutil.move(str(extracted / WANTED_PKG), str(pkg_dst))
    for extra in ("LICENSE", "NOTICE"):
        f = extracted / extra
        if f.exists():
            shutil.move(str(f), str(pkg_dst / extra))
    shutil.rmtree(extracted, ignore_errors=True)

    data = pkg_dst / "data"
    ok = (data / "printer_models.json").exists()
    print()
    print("完成：" + (f"vendor/{WANTED_PKG} 就绪" if ok else "未找到 data/printer_models.json"))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
