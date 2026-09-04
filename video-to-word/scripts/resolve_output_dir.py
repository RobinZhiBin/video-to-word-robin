#!/usr/bin/env python3

import argparse
import json
import os
from pathlib import Path
from urllib.parse import unquote


DEFAULT_OBSIDIAN_CONFIG = Path.home() / "Library/Application Support/obsidian/obsidian.json"
DEFAULT_ARTICLE_FOLDER = "60 视频提取文章"
DEFAULT_OBSIDIAN_APPS = (Path("/Applications/Obsidian.app"), Path.home() / "Applications/Obsidian.app")


def obsidian_app_installed(app_paths=DEFAULT_OBSIDIAN_APPS):
    return any(Path(path).is_dir() for path in app_paths)


def discover_obsidian_vault(config_path=DEFAULT_OBSIDIAN_CONFIG, require_app=True, app_paths=DEFAULT_OBSIDIAN_APPS):
    if require_app and not obsidian_app_installed(app_paths):
        return None
    config_path = Path(config_path).expanduser()
    if not config_path.is_file():
        return None
    try:
        payload = json.loads(config_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None
    vaults = payload.get("vaults", {})
    if not isinstance(vaults, dict):
        return None
    candidates = []
    for item in vaults.values():
        if not isinstance(item, dict) or not item.get("path"):
            continue
        vault = Path(unquote(str(item["path"]))).expanduser()
        if not vault.is_dir() or not os.access(vault, os.W_OK):
            continue
        has_article_folder = (vault / DEFAULT_ARTICLE_FOLDER).is_dir()
        try:
            timestamp = int(item.get("ts") or 0)
        except (TypeError, ValueError):
            timestamp = 0
        candidates.append((has_article_folder, bool(item.get("open")), timestamp, vault))
    if not candidates:
        return None
    candidates.sort(key=lambda value: (value[0], value[1], value[2]), reverse=True)
    return candidates[0][3]


def resolve_output_dir(
    word_output,
    explicit_dir=None,
    env=None,
    obsidian_config=DEFAULT_OBSIDIAN_CONFIG,
    require_obsidian_app=True,
    obsidian_app_paths=DEFAULT_OBSIDIAN_APPS,
):
    if explicit_dir:
        return Path(explicit_dir).expanduser().resolve(), "explicit"
    vault = discover_obsidian_vault(obsidian_config, require_app=require_obsidian_app, app_paths=obsidian_app_paths)
    if vault:
        return (vault / DEFAULT_ARTICLE_FOLDER).resolve(), "obsidian-vault"
    env = os.environ if env is None else env
    configured = env.get("VIDEO_TO_WORD_OBSIDIAN_DIR")
    if configured:
        return Path(configured).expanduser().resolve(), "environment"
    return Path(word_output).expanduser().resolve().parent, "word-output"


def main():
    parser = argparse.ArgumentParser(description="Resolve the Markdown output directory for video-to-word.")
    parser.add_argument("--word-output", required=True, type=Path)
    parser.add_argument("--output-dir", type=Path)
    parser.add_argument("--obsidian-config", type=Path, default=DEFAULT_OBSIDIAN_CONFIG)
    parser.add_argument("--value", action="store_true", help="Print only the resolved path for shell use.")
    args = parser.parse_args()
    path, source = resolve_output_dir(args.word_output, args.output_dir, obsidian_config=args.obsidian_config)
    if args.value:
        print(path)
    else:
        print(json.dumps({"path": str(path), "source": source}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
