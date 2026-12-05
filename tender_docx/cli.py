"""JSON-only command interface; keep all DOCX behavior in the core API."""

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .core import TenderError, check_docx, modify_docx
from .generate import generate_docx


def _unique_object(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError("JSON contains duplicate keys")
        result[key] = value
    return result


def _load_json(path):
    value = Path(path)
    if value.stat().st_size > 2_000_000:
        raise ValueError("JSON exceeds 2 MB")
    return json.loads(value.read_text(encoding="utf-8"), object_pairs_hook=_unique_object)


def _emit(value):
    sys.stdout.write(json.dumps(value, ensure_ascii=False, indent=2) + "\n")


def main(argv=None):
    parser = argparse.ArgumentParser(prog="tender-docx", description="离线标书检查、修订与目录应答表生成；输出 JSON")
    parser.add_argument("--version", action="version", version=__version__)
    sub = parser.add_subparsers(dest="command", required=True)
    check = sub.add_parser("check", help="只读检查，输出问题及可定位的文档清单")
    check.add_argument("--input", required=True)
    check.add_argument("--config", required=True)
    check.add_argument("--report", help="可选的新 JSON 文件，禁止覆盖")
    modify = sub.add_parser("modify", help="根据配置和明确编辑生成新目录，保留原件快照")
    modify.add_argument("--input", required=True)
    modify.add_argument("--config", required=True)
    modify.add_argument("--expected-sha256", required=True, help="check 返回的 source.sha256")
    modify.add_argument("--edits", help="可选的源 SHA256 绑定编辑计划 JSON")
    modify.add_argument("--output-dir", required=True, help="必须尚不存在的输出目录")
    generate = sub.add_parser("generate", help="读取技术标题注和招标文件星号条款，生成目录与应答表")
    generate.add_argument("--technical", required=True, help="已保存的技术标 DOCX")
    generate.add_argument("--solicitation", required=True, help="含 ★ 必答项的招标文件 DOCX")
    generate.add_argument("--output-dir", required=True, help="必须尚不存在的输出目录")
    generate.add_argument("--config", help="可选的生成配置 JSON，含引用模板和明确证据映射")
    args = parser.parse_args(argv)
    try:
        if args.command == "generate":
            config = _load_json(args.config) if args.config else None
            _emit(generate_docx(args.technical, args.solicitation, args.output_dir, config=config))
            return 0
        profile = _load_json(args.config)
        if args.command == "check":
            if args.report and (Path(args.report).exists() or Path(args.report).is_symlink()):
                raise ValueError("Report path already exists; choose a new path")
            result = check_docx(args.input, profile)
            if args.report:
                with Path(args.report).open("x", encoding="utf-8") as target:
                    json.dump(result, target, ensure_ascii=False, indent=2)
                    target.write("\n")
                _emit({"schema_version": 1, "source": result["source"], "summary": result["summary"],
                       "report": str(Path(args.report).resolve())})
            else:
                _emit(result)
            return 1 if result["summary"]["error"] else 0
        edits = _load_json(args.edits) if args.edits else None
        result = modify_docx(args.input, profile, args.output_dir,
                             expected_sha256=args.expected_sha256, edits=edits)
        _emit(result)
        return 0
    except TenderError as exc:
        _emit({"schema_version": 1, "error": {"code": exc.code, "message": str(exc)}})
        return 2
    except (OSError, ValueError, TypeError) as exc:
        _emit({"schema_version": 1, "error": {"code": "INVALID_REQUEST", "message": str(exc)}})
        return 2
