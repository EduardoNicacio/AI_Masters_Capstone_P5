"""Download and verify the Project Gutenberg text of Grimms' Fairy Tales.

Source: https://www.gutenberg.org/ebooks/2591.txt.utf-8
eBook:  Project Gutenberg #2591, "Grimms' Fairy Tales" by Jacob and Wilhelm
        Grimm, English translation by Edgar Taylor and Marian Edwardes.
File:   data/grimms_fairy_tales.txt (plain text, UTF-8, 560,164 bytes)

The file is downloaded once, byte-for-byte, and its SHA-256 digest is
recorded in data/grimms_fairy_tales.sha256. If the file already exists, the
script verifies its SHA-256 and does not download it again. A mismatch is an
error: the script stops without replacing the file.

Run from the repository root:
    .venv\\Scripts\\python.exe scripts\\fetch_data.py
"""

import hashlib
import sys
import urllib.request
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = REPO_ROOT / "data"
TEXT_PATH = DATA_DIR / "grimms_fairy_tales.txt"
HASH_PATH = DATA_DIR / "grimms_fairy_tales.sha256"

URL = "https://www.gutenberg.org/ebooks/2591.txt.utf-8"

# SHA-256 of the unmodified download (see notes.md, Section 2).
EXPECTED_SHA256 = "377ebb8ca06cd8bc0b1015ddb54766c44f50dece731c53bb030f1cc00f54092a"


def sha256_of_file(path: Path, chunk_size: int = 1 << 20) -> str:
    """Return the SHA-256 hex digest of a file, read in chunks."""
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(chunk_size), b""):
            digest.update(chunk)
    return digest.hexdigest()


def download(url: str, destination: Path) -> None:
    """Stream the file to a temporary path and move it into place."""
    partial = destination.with_suffix(".txt.part")
    request = urllib.request.Request(
        url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/126.0 Safari/537.36"
            ),
            "Accept": "*/*",
        },
    )
    with urllib.request.urlopen(request) as response, partial.open("wb") as out:
        total = int(response.headers.get("Content-Length", 0) or 0)
        done = 0
        while True:
            chunk = response.read(1 << 16)
            if not chunk:
                break
            out.write(chunk)
            done += len(chunk)
        print(f"  downloaded {done} bytes (Content-Length header: {total})", flush=True)
    partial.replace(destination)


def main() -> int:
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    if TEXT_PATH.exists():
        actual = sha256_of_file(TEXT_PATH)
        print(f"File already present: {TEXT_PATH}")
        print(f"SHA-256: {actual}")
        if actual != EXPECTED_SHA256:
            print(
                "SHA-256 MISMATCH: the existing file does not match the expected "
                f"digest {EXPECTED_SHA256}. Nothing was downloaded or changed.",
                file=sys.stderr,
            )
            return 1
        print("SHA-256 matches the expected digest; nothing downloaded.")
        HASH_PATH.write_text(
            f"{actual}  {TEXT_PATH.name}\n", encoding="ascii", newline="\n"
        )
        return 0

    print(f"Downloading {URL}")
    download(URL, TEXT_PATH)

    actual = sha256_of_file(TEXT_PATH)
    print(f"Downloaded {TEXT_PATH.stat().st_size} bytes to {TEXT_PATH}")
    print(f"SHA-256: {actual}")
    if actual != EXPECTED_SHA256:
        print(
            "SHA-256 MISMATCH: expected "
            f"{EXPECTED_SHA256}, found {actual}. The downloaded file was left in "
            "place unmodified for inspection; stopping.",
            file=sys.stderr,
        )
        return 1
    print("SHA-256 matches the expected digest.")

    HASH_PATH.write_text(f"{actual}  {TEXT_PATH.name}\n", encoding="ascii", newline="\n")
    print(f"Recorded digest in {HASH_PATH}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
