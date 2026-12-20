import os
import sys
from pathlib import Path

from dotenv import load_dotenv


def check_python() -> tuple[bool, str]:
    major, minor = sys.version_info[:2]
    if major != 3 or minor < 11:
        return False, f"Python 3.11+ required, found {major}.{minor}"
    return True, f"Python {major}.{minor}"


def check_voice() -> tuple[bool, str]:
    try:
        import edge_tts  # noqa: F401
    except ImportError:
        return False, "edge-tts is not installed. Run: pip install -r requirements.txt"
    return True, "Free neural voices available"


def check_ffmpeg() -> tuple[bool, str]:
    try:
        from ppt_pipeline import resolve_media_tool

        ffmpeg = resolve_media_tool("ffmpeg")
        ffprobe = resolve_media_tool("ffprobe")
        return True, f"ffmpeg: {ffmpeg} | ffprobe: {ffprobe}"
    except Exception as exc:
        return False, str(exc)


def check_powerpoint() -> tuple[bool, str]:
    try:
        import win32com.client

        app = win32com.client.Dispatch("PowerPoint.Application")
        app.Quit()
        return True, "PowerPoint COM available"
    except Exception as exc:
        return False, f"PowerPoint COM unavailable: {exc}"


def main() -> int:
    workspace = Path(__file__).resolve().parents[1]
    os.chdir(workspace)
    if str(workspace) not in sys.path:
        sys.path.insert(0, str(workspace))
    load_dotenv(workspace / ".env")

    checks = [
        ("Python", check_python),
        ("Voice", check_voice),
        ("FFmpeg", check_ffmpeg),
        ("PowerPoint", check_powerpoint),
    ]

    failed = False
    for label, fn in checks:
        ok, msg = fn()
        marker = "[OK]" if ok else "[FAIL]"
        print(f"{marker} {label}: {msg}")
        failed = failed or (not ok)

    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
