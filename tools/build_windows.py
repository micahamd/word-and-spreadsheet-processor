"""Build from a clean Windows venv. Never collect profiles, settings or history."""
from pathlib import Path
import os
import shutil
import subprocess
import sys
import zipfile

import imageio_ffmpeg

root = Path(__file__).resolve().parents[1]
os.chdir(root)
if os.name != "nt" or sys.prefix == sys.base_prefix or sys.maxsize < 2**32:
    raise SystemExit("Use a dedicated x64 Windows virtual environment.")
out = root / "dist" / "NoteProcessor"
runtime = out / "runtime"
base = Path(sys.base_prefix)
python = runtime / "python.exe"


def project():
    paths = subprocess.check_output(["git", "ls-files", "-z"]).decode().split("\0")
    for name in paths:
        if (name.startswith(("core/", "qt_app/")) or
                ("/" not in name and name.endswith(".py") and not name.startswith("test_")) or
                name in ("README.md", "requirements.txt", "tools/windows_smoke.py", "tools/print_check.py")):
            target = out / name
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(name, target)
    # Remove superseded preview files from older portable builds on refresh.
    for obsolete in ("WordPreview.cs", "WordPreview.exe", "word_preview.py"):
        (out / "qt_app" / obsolete).unlink(missing_ok=True)
    for asset in (out / "qt_app/assets/editor/assets").glob("index-*"):
        if asset.is_file() and not (root / asset.relative_to(out)).exists():
            asset.unlink()
    shutil.copytree("build/pdf/runtime", runtime / "pdf", dirs_exist_ok=True)
    (runtime / "pdf/fonts.conf").write_text(
        '<fontconfig><dir>WINDOWSFONTDIR</dir><cachedir prefix="xdg">fontconfig</cachedir></fontconfig>')
    compiler = Path(os.environ["WINDIR"]) / "Microsoft.NET/Framework64/v4.0.30319/csc.exe"
    subprocess.run([compiler, "/nologo", "/target:winexe", "/out:" + str(out / "NoteProcessor.exe"),
                    "/reference:System.Windows.Forms.dll", root / "tools/Launcher.cs"], check=True)


def bundle():
    subprocess.run([sys.executable, "-m", "pip", "check"], check=True)
    runtime.mkdir(parents=True, exist_ok=False)
    for name in ("python.exe", "pythonw.exe", "LICENSE.txt", "*.dll"):
        for path in base.glob(name):
            shutil.copy2(path, runtime)
    for folder in ("DLLs", "tcl", "Lib"):
        shutil.copytree(base / folder, runtime / folder,
                        ignore=shutil.ignore_patterns("__pycache__", "*.pyc", "site-packages", "test"))
    shutil.copytree(Path(sys.prefix) / "Lib/site-packages", runtime / "Lib/site-packages",
                    ignore=shutil.ignore_patterns("__pycache__", "*.pyc", "pip", "pip-*.dist-info"))
    shutil.copy2(imageio_ffmpeg.get_ffmpeg_exe(), runtime / "ffmpeg.exe")
    (out / "components.txt").write_bytes(subprocess.check_output(
        [sys.executable, "-m", "pip", "list", "--format=freeze"]))


def archive():
    with zipfile.ZipFile(out.with_suffix(".zip"), "x", zipfile.ZIP_DEFLATED, compresslevel=1) as z:
        for path in sorted(out.rglob("*")):
            if path.is_file():
                z.write(path, path.relative_to(out.parent))


if __name__ == "__main__":
    if "--refresh" not in sys.argv:
        bundle()
    project()
    env = dict(os.environ, PATH=str(runtime) + os.pathsep + os.environ["PATH"])
    # Populate bytecode for the neural speech and STT imports before launching with -B.
    subprocess.run([
        python, "-E", "-s", "-c",
        "from reverb_tts import TTS, Voice; "
        "import core.stt_engine, silero_vad, onnxruntime, sounddevice; "
        "core.stt_engine._load_vendor_earlybird_class(); "
        "from transformers import AutoConfig, AutoTokenizer, MoonshineStreamingForConditionalGeneration",
    ], cwd=out, env=env, check=True, timeout=240)
    subprocess.run([python, "-E", "-s", "-B", "tools/windows_smoke.py"],
                   cwd=out, env=env, check=True, timeout=300)
    subprocess.run([python, "-E", "-s", "-B", "tools/print_check.py"],
                   cwd=out, env=env, check=True, timeout=150)
    if "--zip" in sys.argv:
        archive()
