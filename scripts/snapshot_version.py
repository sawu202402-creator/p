#!/usr/bin/env python3
"""
scripts/snapshot_version.py - 保存子项目可运行历史快照至 apps/<app-id>/snapshots/v<ver>/
用法:
  python3 scripts/snapshot_version.py --app <app-id> --version <ver> --label "<标签>" --note "<更新说明>"
"""
import argparse
import datetime
import json
import pathlib
import shutil
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
MANIFEST_PATH = ROOT / "apps" / "manifest.json"


def main():
    parser = argparse.ArgumentParser(description="Create a runnable snapshot for a P Studio app")
    parser.add_argument("--app", required=True, help="App ID under apps/<app-id>")
    parser.add_argument("--version", required=True, help="Snapshot version, e.g. 1.0.0")
    parser.add_argument("--label", default="稳定快照", help="Short label")
    parser.add_argument("--note", default="", help="Change description")
    args = parser.parse_args()

    app_dir = ROOT / "apps" / args.app
    if not app_dir.is_dir():
        print(f"❌ 找不到项目目录: {app_dir}", file=sys.stderr)
        sys.exit(1)

    clean_ver = args.version.lstrip("vV")
    snap_dir = app_dir / "snapshots" / f"v{clean_ver}"
    if snap_dir.exists():
        shutil.rmtree(snap_dir)
    snap_dir.parent.mkdir(parents=True, exist_ok=True)

    def ignore_snapshots(src, names):
        if pathlib.Path(src).resolve() == app_dir.resolve() and "snapshots" in names:
            return ["snapshots"]
        return []

    shutil.copytree(app_dir, snap_dir, ignore=ignore_snapshots)

    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    apps = manifest.get("apps", [])
    target = next((a for a in apps if a.get("id") == args.app), None)
    if target is None:
        print(f"❌ manifest.json 中未注册项目 {args.app}", file=sys.stderr)
        sys.exit(1)

    versions = target.setdefault("versions", [])
    versions = [v for v in versions if str(v.get("version", "")).lstrip("vV") != clean_ver]
    versions.insert(0, {
        "version": clean_ver,
        "label": args.label,
        "note": args.note,
        "createdAt": datetime.datetime.now().astimezone().isoformat(timespec="seconds")
    })
    target["versions"] = versions[:30]
    MANIFEST_PATH.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"✅ 已保存快照: apps/{args.app}/snapshots/v{clean_ver}/")


if __name__ == "__main__":
    main()
