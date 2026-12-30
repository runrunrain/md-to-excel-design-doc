"""Structured command protocol used by the portable console shim."""
import argparse
import contextlib
import io
import json
from pathlib import Path
import os
import tempfile
import sys

from converter import convert, inspect_source, output_path
from local_batch import dispatch
from release_manager import ROOT, VERSION, check, change, previous, file_version

SKILL = "mdxlsx-desktop"
MARK = "<!-- mdxlsx-desktop:managed -->"


def cli_path(target):
    cli = target.parent / "mdxlsx.exe"
    if not cli.exists():
        payload = ROOT / "mdxlsx.exe"
        with cli.open("xb") as f:
            f.write(payload.read_bytes())
    return cli


def skill(target, install=False, base=None):
    folder = Path(base or Path.home()/".agents"/"skills") / SKILL
    path = folder / "SKILL.md"
    source = (ROOT/"skills"/SKILL/"SKILL.md").read_text(encoding="utf-8")
    content = source.replace("MDXLSX_CLI_PATH", str(target.with_name("mdxlsx.exe")).replace("'", "''")) + "\n"+MARK+"\n"
    if install:
        cli_path(target)
        if path.exists() and MARK not in path.read_text(encoding="utf-8"):
            raise ValueError(f"目录已有其他来源的 skill：{path}")
        folder.mkdir(parents=True,exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=folder,delete=False) as f:
            tmp=Path(f.name)
            f.write(content.encode("utf-8"))
        try:os.replace(tmp,path)
        finally:tmp.unlink(missing_ok=True)
    return {"installed":path.is_file(),"current":path.is_file() and path.read_text(encoding="utf-8")==content,"path":str(path)}


def parser():
    p=argparse.ArgumentParser(prog="mdxlsx", description="本地转换标准设计文档；业务命令输出 UTF-8 JSON。")
    sub=p.add_subparsers(dest="command",required=True)
    sub.add_parser("version",help="查看应用版本")
    for name in ("check","convert"):
        cmd=sub.add_parser(name,help="检查 MD 与配图" if name=="check" else "导出可编辑工作簿")
        cmd.add_argument("files",nargs="+",type=Path)
        if name=="convert":cmd.add_argument("-o","--output",required=True,type=Path)
    publish = sub.add_parser("publish", help="预检或替换飞书电子表格（整簿）")
    publish.add_argument("workbook", type=Path, help="转换完成的 XLSX")
    publish.add_argument("--url", required=True, help="飞书知识库或电子表格链接")
    mode = publish.add_mutually_exclusive_group()
    mode.add_argument("--yes", action="store_true", help="备份并替换全部页签")
    mode.add_argument("--dry-run", action="store_true", help="只读预检（默认）")
    publish.add_argument("--backup-dir", type=Path, help="本地备份目录，默认在工作簿旁的飞书备份")
    publish.add_argument("--expected-revision", type=int, help="锁定预检得到的飞书版本")
    publish.add_argument("--expected-sha256", help="锁定预检得到的本地工作簿")
    u=sub.add_parser("update",help="检查、安装或回退版本").add_subparsers(dest="action",required=True)
    for a in ("status","check","apply","rollback"):
        cmd=u.add_parser(a)
        if a in ("check","apply"):cmd.add_argument("source",help="本地或 HTTPS release.json")
        if a=="apply":cmd.add_argument("--expected-sha256",help="锁定已检查的发布包")
    sk=sub.add_parser("skill",help="管理应用 skill").add_subparsers(dest="action",required=True)
    for a in ("status","install"):
        sk.add_parser(a).add_argument("--skills-dir",type=Path,help="自定义 skills 父目录")
    return p


def execute(args,target):
    if args.command == "publish":
        from feishu import Publication
        task = Publication(args.workbook, args.url)
        if args.expected_revision is not None and args.expected_revision != task.original["revision"]:
            raise ValueError("飞书版本已变化，请重新预检")
        if args.expected_sha256 is not None and args.expected_sha256 != task.digest:
            raise ValueError("本地工作簿已变化，请重新预检")
        return (task.publish(args.backup_dir) if args.yes else task.preview()), 0
    if args.command=="version":return {"version":VERSION,"platform":"windows-x64"},0
    if args.command=="skill":return skill(target,args.action=="install",args.skills_dir),0
    if args.command=="update":
        if args.action=="check":return check(args.source,file_version(target)),0
        if args.action=="status":
            old=previous(target)
            return {"current":file_version(target),"backup":file_version(old) if old.exists() else None},0
        return change(target,getattr(args,"source",None),getattr(args,"expected_sha256",None)),0
    if args.command == "convert":
        from collections import Counter
        results = [{"input": str(path.resolve())} for path in args.files]
        targets = [output_path(path.resolve(), args.output) for path in args.files]
        counts = Counter(targets)
        jobs = {}
        for index, path in enumerate(args.files):
            if counts[targets[index]] > 1:
                results[index].update(ok=False, error="输出文件重名，请分开转换到不同目录")
            else:
                jobs[index] = (path, args.output)
        for index, result, error in dispatch(convert, jobs):
            if error is not None:
                results[index].update(ok=False, error=str(error))
            else:
                output, warnings = result
                results[index].update(ok=True, output=str(output), warnings=warnings)
        ok = all(item["ok"] for item in results)
        return {"ok": ok, "results": results}, 0 if ok else 1
    results=[]
    for path in args.files:
        item={"input":str(path.resolve())}
        try:
            spec,warnings=inspect_source(path)
            blocks=[b for sheet in spec["sheets"] for b in sheet["blocks"]]
            item.update(sheets=len(spec["sheets"]),tables=sum(b.get("type")=="table" for b in blocks),
                        images=sum(b.get("type")=="image" for b in blocks))
            item.update(ok=True,warnings=warnings)
        except Exception as exc:item.update(ok=False,error=str(exc))
        results.append(item)
    ok=all(item["ok"] for item in results)
    return {"ok":ok,"results":results},0 if ok else 1


def run_worker(argv):
    target,report,*args=argv
    stream=io.StringIO()
    try:
        with contextlib.redirect_stderr(stream),contextlib.redirect_stdout(stream):
            options=parser().parse_args(args)
        data,code=execute(options,Path(target).resolve())
        text=json.dumps(data,ensure_ascii=False)
    except SystemExit as e:
        code=int(e.code or 0);text=stream.getvalue() if not code else json.dumps({"error":stream.getvalue()},ensure_ascii=False)
    except Exception as e:
        text=json.dumps({"error":str(e)},ensure_ascii=False);code=1
    Path(report).write_text(text.rstrip()+"\n",encoding="utf-8")
    return code
