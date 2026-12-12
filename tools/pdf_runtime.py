"""Stage Windows text rendering DLLs from the official MSYS2 UCRT64 index."""
import hashlib
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path, PurePosixPath
import tarfile
from urllib.request import urlopen
import zstandard

base = "https://repo.msys2.org/mingw/ucrt64/"
cache = Path("build/pdf")
dest = cache / "runtime"
cache.mkdir(parents=True, exist_ok=True)


def fetch(name, digest=None):
    if Path(name).name != name:
        raise ValueError(name)
    path = cache / name
    if not path.exists():
        with urlopen(base + name, timeout=90) as response:
            data = response.read()
        if digest and hashlib.sha256(data).hexdigest() != digest:
            raise ValueError(name)
        path.write_bytes(data)
    if digest and hashlib.sha256(path.read_bytes()).hexdigest() != digest:
        raise ValueError(name)
    return path


def members(path):
    with path.open("rb") as f, zstandard.ZstdDecompressor().stream_reader(f) as stream:
        with tarfile.open(fileobj=stream, mode="r|") as archive:
            for info in archive:
                if info.isfile():
                    yield PurePosixPath(info.name), archive.extractfile(info)


def stage(meta):
    name = meta["%FILENAME%"]
    path = fetch(name, meta["%SHA256SUM%"])
    for rel, f in members(path):
        if rel.is_absolute() or ".." in rel.parts or ":" in str(rel):
            continue
        if rel.match("ucrt64/bin/*.dll") or rel.parts[:3] == ("ucrt64", "share", "licenses"):
            target = dest.joinpath(*rel.parts[1:])
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(f.read())
    print(name, flush=True)


if __name__ == "__main__":
    index = {}
    for path, src in members(fetch("ucrt64.db")):
        if path.name == "desc":
            record = dict(line.split("\n", 1) for line in src.read().decode().strip().split("\n\n") if "\n" in line)
            index[record["%NAME%"].removeprefix("mingw-w64-ucrt-x86_64-")] = record
    names = """pango glib2 cairo harfbuzz fontconfig freetype fribidi libthai libdatrie
        libffi libpng pixman brotli pcre2 zlib bzip2 expat graphite2 gettext-runtime
        libiconv libgcc libstdc++ libwinpthread zstd""".split()
    with ThreadPoolExecutor(max_workers=5) as pool:
        list(pool.map(stage, [index[name] for name in names]))
    (dest / "packages.txt").write_text("\n".join(
        base + index[n]["%FILENAME%"] + " " + index[n]["%SHA256SUM%"] for n in names))
