#!/usr/bin/env python3
"""
scripts/rollback.py - 查看或回退 P Studio 子项目到指定历史快照
用法:
  python3 scripts/rollback.py --list
  python3 scripts/rollback.py --app <app-id> --to v1.0.0
"""
import argparse
import datetime
import json
import pathlib
import shutil
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
MANIFEST_PATH = ROOT / "apps" / "manifest.json"
VERSION_PATH = ROOT / "version.json"


def list_snapshots():
    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    apps = manifest.get("apps", [])
    if not apps:
        print("当前工作台尚无子项目。")
        return
    for app in apps:
        print(f"📦 {app.get('id')} — {app.get('title', '')} (当前 v{app.get('version', '1.0.0')})")
        for v in app.get("versions", []):
            print(f"   - v{v.get('version')} [{v.get('label', '')}] {v.get('note', '')}")


def rollback_app(app_id: str, to_ver: str):
    clean_ver = to_ver.lstrip("vV")
    app_dir = ROOT / "apps" / app_id
    snap_dir = app_dir / "snapshots" / f"v{clean_ver}"
    if not snap_dir.is_dir():
        print(f"❌ 未找到快照目录: {snap_dir}", file=sys.stderr)
        sys.exit(1)

    for item in app_dir.iterdir():
        if item.name == "snapshots":
            continue
        if item.is_dir():
            shutil.rmtree(item)
        else:
            item.unlink()

    for item in snap_dir.iterdir():
        dest = app_dir / item.name
        if item.is_dir():
            shutil.copytree(item, dest)
        else:
            shutil.copy2(item, dest)

    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    for app in manifest.get("apps", []):
        if app.get("id") == app_id:
            app["version"] = clean_ver
            app["updatedAt"] = datetime.datetime.now().astimezone().isoformat(timespec="seconds")

    MANIFEST_PATH.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    vdata = json.loads(VERSION_PATH.read_text(encoding="utf-8"))
    now_iso = datetime.datetime.now().astimezone().isoformat(timespec="seconds")
    vdata["build"] = int(vdata.get("build", 1)) + 1
    parts = str(vdata.get("version", "1.0.0")).split(".")
    if len(parts) == 3 and parts[2].isdigit():
        parts[2] = str(int(parts[2]) + 1)
        vdata["version"] = ".".join(parts)
    vdata["activeAppId"] = app_id
    vdata["silent"] = False
    vdata["summary"] = f"回退项目 {app_id} 至快照 v{clean_ver}"
    vdata["announcement"] = f"已按要求将应用回退至历史版本 v{clean_ver}。"
    vdata["updatedAt"] = now_iso
    vdata.setdefault("history", []).insert(0, {
        "version": vdata["version"],
        "build": vdata["build"],
        "appId": app_id,
        "summary": vdata["summary"],
        "updatedAt": now_iso
    })
    vdata["history"] = vdata["history"][:25]
    VERSION_PATH.write_text(json.dumps(vdata, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"✅ 已回退 {app_id} 至 v{clean_ver} 并更新 version.json (build {vdata['build']})")


def main():
    parser = argparse.ArgumentParser(description="Rollback a P Studio app to a saved snapshot")
    parser.add_argument("--list", action="store_true", help="List available snapshots")
    parser.add_argument("--app", help="App ID")
    parser.add_argument("--to", help="Target snapshot version, e.g. v1.0.0")
    args = parser.parse_args()

    if args.list:
        list_snapshots()
        return
    if not args.app or not args.to:
        parser.error("请使用 --list，或同时提供 --app <app-id> --to v<ver>")
    rollback_app(args.app, args.to)


if __name__ == "__main__":
    main()
