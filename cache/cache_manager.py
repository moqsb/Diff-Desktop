from __future__ import annotations

import json
import os
import shutil
from pathlib import Path
from typing import Any, Optional


def default_cache_root() -> Path:
    configured = os.environ.get("DIFF_DESKTOP_CACHE_DIR")
    if configured:
        return Path(configured).expanduser()
    return Path.home() / ".diff_desktop_cache"


class CacheManager:
    def __init__(self, root: Optional[Path] = None) -> None:
        self.root = root or default_cache_root()
        self.index_dir = self.root / "indexes"
        self.tmp_dir = self.root / "tmp"
        self.meta_dir = self.root / "meta"
        self._ensure_dirs()

    def _ensure_dirs(self) -> None:
        self.index_dir.mkdir(parents=True, exist_ok=True)
        self.tmp_dir.mkdir(parents=True, exist_ok=True)
        self.meta_dir.mkdir(parents=True, exist_ok=True)

    def manifest_path(self, path_key: str) -> Path:
        return self.meta_dir / f"{path_key}.json"

    def load_manifest(self, path_key: str) -> Optional[dict[str, Any]]:
        manifest_file = self.manifest_path(path_key)
        if not manifest_file.exists():
            return None
        try:
            return json.loads(manifest_file.read_text(encoding="utf-8"))
        except Exception:
            return None

    def save_manifest(self, path_key: str, manifest: dict[str, Any]) -> None:
        manifest_file = self.manifest_path(path_key)
        previous = self.load_manifest(path_key)
        if previous:
            preserve = {
                str(manifest.get("offsets_path", "")),
                str(manifest.get("hashes_path", "")),
            }
            self._cleanup_previous_artifacts(previous, preserve=preserve)
        manifest_file.write_text(json.dumps(manifest, ensure_ascii=True), encoding="utf-8")

    def _cleanup_previous_artifacts(self, manifest: dict[str, Any], preserve: set[str]) -> None:
        for key in ("offsets_path", "hashes_path"):
            path_value = manifest.get(key)
            if not path_value:
                continue
            artifact = Path(path_value)
            if str(artifact) in preserve:
                continue
            if artifact.exists():
                try:
                    artifact.unlink()
                except OSError:
                    pass

    def create_index_paths(self, cache_key: str) -> tuple[Path, Path]:
        offsets_path = self.index_dir / f"{cache_key}.offsets.bin"
        hashes_path = self.index_dir / f"{cache_key}.hashes.bin"
        return offsets_path, hashes_path

    def cleanup_tmp(self) -> None:
        if not self.tmp_dir.exists():
            return
        for entry in self.tmp_dir.iterdir():
            try:
                if entry.is_file() or entry.is_symlink():
                    entry.unlink()
                elif entry.is_dir():
                    shutil.rmtree(entry, ignore_errors=True)
            except OSError:
                continue
