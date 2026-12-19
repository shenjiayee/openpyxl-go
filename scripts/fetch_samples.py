"""Fetch the public Apache POI spreadsheet regression corpus, verifying each file.

下载 Apache POI 公开的电子表格回归样本并逐个校验。
"""
import argparse
from hashlib import sha256
from pathlib import Path
from urllib.request import urlopen

BASE = "https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/"


def fetch(folder):
    folder.mkdir(parents=True, exist_ok=True)
    manifest = Path(__file__).with_name("poi.sha256")
    for entry in manifest.read_text(encoding="ascii").splitlines():
        expected, name = entry.split()
        if Path(name).name != name or not name.endswith(".xlsx"):
            raise ValueError(name)
        path = folder / name
        if path.exists():
            data = path.read_bytes()
        else:
            with urlopen(BASE + name, timeout=30) as response:
                data = response.read(100001)
        if sha256(data).hexdigest() != expected:
            raise ValueError(f"Checksum mismatch for {name}. Review upstream changes.")
        if not path.exists():
            with path.open("xb") as output:
                output.write(data)
        print(name, "OK")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", type=Path)
    fetch(parser.parse_args().folder)
