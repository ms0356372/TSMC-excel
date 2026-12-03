"""程式入口；支援無 GUI 的 --self-test。"""
from __future__ import annotations
import argparse
import sys
from pathlib import Path
from self_check import run_self_check, write_result_file


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--self-test", action="store_true")
    parser.add_argument("--result-file", type=Path)
    parser.add_argument("--check-drag-drop", action="store_true", help="同時檢查桌面拖放功能")
    args = parser.parse_args()
    if args.check_drag_drop and not args.self_test:
        parser.error("--check-drag-drop 必須搭配 --self-test")
    if args.self_test:
        results = run_self_check()
        if args.check_drag_drop:
            from file_drop import verify_file_drop

            try:
                message = f"已註冊 TkDND {verify_file_drop()} 檔案拖放"
            except Exception as exc:
                results.append({"name": "Excel 拖放", "status": "FAIL", "message": str(exc)})
            else:
                results.append({"name": "Excel 拖放", "status": "PASS", "message": message})
        failed = any(item["status"] == "FAIL" for item in results)
        lines=[f"[{x['status']}] {x['name']}: {x['message']}" for x in results]
        if args.result_file:
            write_result_file(args.result_file, results)
        if sys.stdout is not None:
            passed = sum(item["status"] != "FAIL" for item in results)
            print("SELF TEST\n" + "\n".join(lines)
                  + f"\nRESULT: {'FAIL' if failed else 'PASS'}\n{passed} / {len(results)} checks passed")
        return int(failed)
    from gui import launch_with_splash
    launch_with_splash();return 0

if __name__=="__main__":raise SystemExit(main())
