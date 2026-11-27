from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


def main() -> None:
    path = Path(sys.argv[1])
    with zipfile.ZipFile(path) as archive:
        author_root = ET.fromstring(archive.read("ppt/commentAuthors.xml"))
        authors = {
            item.attrib["id"]: item.attrib.get("name", "") for item in author_root
        }
        print(f"AUTHORS: {authors}")
        names = sorted(
            (
                name
                for name in archive.namelist()
                if re.fullmatch(r"ppt/comments/comment\d+\.xml", name)
            ),
            key=lambda name: int(re.search(r"\d+", name).group()),
        )
        for name in names:
            print(f"\n{name}")
            root = ET.fromstring(archive.read(name))
            for comment in root:
                position = next(
                    (child.attrib for child in comment if child.tag.endswith("}pos")), {}
                )
                text = "".join(
                    child.text or ""
                    for child in comment
                    if child.tag.endswith("}text")
                )
                print(
                    f"  author={authors.get(comment.attrib.get('authorId'))!r} "
                    f"dt={comment.attrib.get('dt')!r} idx={comment.attrib.get('idx')!r} "
                    f"pos={position} text={text!r}"
                )


if __name__ == "__main__":
    main()
