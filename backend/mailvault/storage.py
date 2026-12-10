"""Local open-format storage (.eml.zst + SHA-256 deduplicated attachment blobs)."""

from __future__ import annotations

import hashlib
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path

import zstandard as zstd


@dataclass(frozen=True)
class StoredEml:
    rel_path: str
    sha256: str
    raw_size: int
    compressed_size: int


@dataclass(frozen=True)
class StoredBlob:
    sha256: str
    rel_path: str
    size_bytes: int
    deduplicated: bool


class VaultStorage:
    """Manages compressed RFC 5322 .eml files and content-addressed attachment blobs."""

    def __init__(self, root_dir: str | Path) -> None:
        self.root = Path(root_dir).expanduser().resolve()
        self.eml_dir = self.root / "eml"
        self.blobs_dir = self.root / "blobs"
        self.eml_dir.mkdir(parents=True, exist_ok=True)
        self.blobs_dir.mkdir(parents=True, exist_ok=True)
        self._compressor = zstd.ZstdCompressor(level=3)
        self._decompressor = zstd.ZstdDecompressor()

    @staticmethod
    def sha256_bytes(data: bytes) -> str:
        return hashlib.sha256(data).hexdigest()

    def save_eml(self, message_id: str, raw_mime: bytes, received_at: datetime | None = None) -> StoredEml:
        """Compress and persist raw MIME bytes under eml/YYYY/MM/<message_id>.eml.zst."""
        dt = (received_at or datetime.now(timezone.utc)).astimezone(timezone.utc)
        subdir = self.eml_dir / f"{dt.year:04d}" / f"{dt.month:02d}"
        subdir.mkdir(parents=True, exist_ok=True)

        filename = f"{message_id}.eml.zst"
        full_path = subdir / filename
        sha256 = self.sha256_bytes(raw_mime)
        compressed = self._compressor.compress(raw_mime)

        # Atomic write via temp file to prevent partial/corrupted archives
        tmp_path = full_path.with_suffix(".eml.zst.tmp")
        tmp_path.write_bytes(compressed)
        tmp_path.replace(full_path)

        rel_path = full_path.relative_to(self.root).as_posix()
        return StoredEml(
            rel_path=rel_path,
            sha256=sha256,
            raw_size=len(raw_mime),
            compressed_size=len(compressed),
        )

    def read_eml(self, rel_path: str) -> bytes:
        """Decompress and return original raw MIME bytes."""
        full_path = self.root / rel_path
        return self._decompressor.decompress(full_path.read_bytes())

    def verify_eml(self, rel_path: str, expected_sha256: str) -> bool:
        """Verify integrity of an archived .eml.zst file."""
        full_path = self.root / rel_path
        if not full_path.exists():
            return False
        raw = self.read_eml(rel_path)
        return self.sha256_bytes(raw) == expected_sha256

    def save_blob(self, data: bytes) -> StoredBlob:
        """Store attachment bytes using SHA-256 content-addressable deduplication."""
        sha256 = self.sha256_bytes(data)
        subdir = self.blobs_dir / sha256[:2]
        subdir.mkdir(parents=True, exist_ok=True)
        full_path = subdir / sha256
        rel_path = full_path.relative_to(self.root).as_posix()

        if full_path.exists():
            return StoredBlob(
                sha256=sha256,
                rel_path=rel_path,
                size_bytes=len(data),
                deduplicated=True,
            )

        tmp_path = full_path.with_suffix(".tmp")
        tmp_path.write_bytes(data)
        tmp_path.replace(full_path)
        return StoredBlob(
            sha256=sha256,
            rel_path=rel_path,
            size_bytes=len(data),
            deduplicated=False,
        )
