"""Build host archives with stable bytes and with no machine-specific metadata."""
from pathlib import Path
import gzip
import sys
import tarfile

source, output = map(Path, sys.argv[1:])
with output.open("wb") as raw, gzip.GzipFile(filename="",mode="wb",fileobj=raw,mtime=0) as stream, tarfile.open(fileobj=stream,mode="w",format=tarfile.USTAR_FORMAT) as pkg:
    for file in sorted(source.rglob("*")):
        if file.is_symlink():
            raise ValueError(f"Unexpected symlink {file.relative_to(source)}")
        if not file.is_file():
            continue
        relative = file.relative_to(source)
        if ".DS_Store" in relative.parts or "__pycache__" in relative.parts or file.suffix in {".pyc",".map"}:
            raise ValueError(f"Development artifact in {relative}")
        if file.suffix in {".py",".mjs",".js",".cjs",".html",".json",".yaml"}:
            data = file.read_bytes()
            if b"/var/folders/" in data or (str(Path.home())+"/").encode() in data or b"1.0.2-local.5" in data:
                raise ValueError(f"Workstation reference in {relative}")
        info = tarfile.TarInfo("package/"+relative.as_posix())
        info.size = file.stat().st_size
        info.mode = 0o755 if file.stat().st_mode & 0o111 else 0o644
        with file.open("rb") as content:
            pkg.addfile(info,content)
