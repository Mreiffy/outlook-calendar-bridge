"""Check whether the packaged helper can load on the declared macOS version."""

from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory

from PyInstaller.archive.readers import CArchiveReader


MACH_O_HEADERS = {
    b"\xfe\xed\xfa\xce", b"\xce\xfa\xed\xfe", b"\xfe\xed\xfa\xcf", b"\xcf\xfa\xed\xfe",
    b"\xca\xfe\xba\xbe", b"\xbe\xba\xfe\xca", b"\xca\xfe\xba\xbf", b"\xbf\xba\xfe\xca",
}


def version_tuple(value):
    return tuple(int(part) for part in value.split(".") + ["0"] * (3 - value.count(".") - 1))


def minimum_versions(binary):
    result = subprocess.run(
        ["/usr/bin/otool", "-arch", "all", "-l", str(binary)],
        capture_output=True, text=True, check=True,
    )
    for command in result.stdout.split("Load command"):
        if "LC_BUILD_VERSION" in command:
            field = "minos"
        elif "LC_VERSION_MIN_MACOSX" in command:
            field = "version"
        else:
            continue
        match = re.search(rf"^\s*{field}\s+([\d.]+)\s*$", command, re.M)
        if match:
            yield match[1]


def main():
    helper = Path(sys.argv[1])
    target = sys.argv[2]
    allowed = version_tuple(target)
    archive = CArchiveReader(str(helper))
    incompatible = []

    def check(name, binary):
        for minimum in minimum_versions(binary):
            if version_tuple(minimum) > allowed:
                incompatible.append(f"{name} requires macOS {minimum}")

    check(helper.name, helper)
    with TemporaryDirectory() as directory:
        binary = Path(directory) / "runtime-component"
        for name, entry in archive.toc.items():
            if entry[-1] == "b":
                data = archive.extract(name)
                if data[:4] in MACH_O_HEADERS:
                    binary.write_bytes(data)
                    check(name, binary)
    if incompatible:
        raise SystemExit(f"Runtime is incompatible with macOS {target}.\n" + "\n".join(sorted(set(incompatible))))
    print(f"Packaged runtime deployment targets support macOS {target}.")


if __name__ == "__main__":
    main()
