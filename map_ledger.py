"""Review a header mapping once and reuse it locally."""
import argparse
import json
import os
from pathlib import Path

from core.data_io import read_path
from core.header_mapping import confirm_mapping, convert_ledger, load_mapping, suggest_mapping


def _online(name, data):
    from dotenv import load_dotenv
    from openai import OpenAI, OpenAIError
    load_dotenv(Path(__file__).resolve().with_name('.env'), override=False)
    if not os.getenv('OPENAI_API_KEY') or not os.getenv('MODEL_NAME'):
        raise ValueError('请设置 OPENAI_API_KEY 和 MODEL_NAME。')
    try:
        with OpenAI(base_url=os.getenv('OPENAI_BASE_URL') or None, timeout=45, max_retries=1) as client:
            return suggest_mapping(name, data, client=client, model=os.environ['MODEL_NAME'])
    except OpenAIError:
        raise ValueError('模型初始化失败，请检查配置。') from None


def main(argv=None):
    parser = argparse.ArgumentParser(description='非标余额表首行映射，输出文件须为新 JSON 文件。')
    sub = parser.add_subparsers(dest='action', required=True)
    for command in ('suggest', 'confirm', 'apply'):
        p = sub.add_parser(command)
        p.add_argument('source', type=Path)
        if command == 'suggest':
            p.add_argument('--model', action='store_true', help='确认首行无敏感信息后，仅发送列名给模型')
        else:
            p.add_argument('mapping', type=Path)
        if command == 'confirm':
            p.add_argument('--yes', action='store_true', help='已人工核对列号、借贷方向及期间口径')
        p.add_argument('output', type=Path)
    args = parser.parse_args(argv)
    try:
        if args.output.suffix.lower() != '.json' or args.output.exists():
            raise ValueError('请指定新的 .json 输出路径。')
        name, data = args.source.name, read_path(args.source)
        if args.action == 'suggest':
            result = _online(name, data) if args.model else suggest_mapping(name, data)
        else:
            mapping = load_mapping(read_path(args.mapping))
            if args.action == 'confirm':
                result = confirm_mapping(name, data, mapping, approved=args.yes)
            else:
                result = convert_ledger(name, data, mapping)
        with args.output.open('xb') as stream:
            stream.write(result if isinstance(result, bytes) else json.dumps(result, ensure_ascii=False, indent=2).encode())
    except ValueError as exc:
        parser.error(str(exc))
    except OSError:
        parser.error('无法读写文件，请检查路径和输出是否已存在。')


if __name__ == '__main__':
    main()
