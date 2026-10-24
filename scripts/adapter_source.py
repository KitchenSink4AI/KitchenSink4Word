"""The pinned public source and published wheel of the shared Community license adapter.

This repository carries kitchensink4-license-community in-tree (packages/) for its own build
and tests, but it never publishes it. The one publisher is the license repository, KitchenSink4AI/kitchensink4-license-community.
This module pins that publisher's reviewed public release and the exact wheel it put on PyPI:

    python scripts/adapter_source.py --public-pin       repository, commit, path and digest
    python scripts/adapter_source.py --check-tree DIR    the in-tree adapter must be byte-identical
                                                         to DIR (the pinned public source the
                                                         release gate checked out) and match
                                                         COMMUNITY_DIGEST
    python scripts/adapter_source.py --fetch-wheel DIR   download the exact published wheel into
                                                         DIR and check its sha256

A release never rebuilds the adapter for PyPI: a rebuild carries the build backend of its day,
so its bytes could differ from the published wheel's. The pins below are set in a reviewed
edit from the values the publisher's post-verify job prints; while they are empty, every pin
refuses. Standard library only.
"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
COMMUNITY_POLICY_DIST = "kitchensink4-license-community"
IN_TREE = ROOT / "packages" / COMMUNITY_POLICY_DIST

#: Content digest of the Community adapter package: the same algorithm and value as
#: COMMUNITY_DIGEST in the Excel and PowerPoint resolvers.
COMMUNITY_DIGEST = "ce7c493e264397b127fe07a0529469ea662f0b7f470af1f418afcd4d1ea2e1c5"

#: The publisher's reviewed public release commit (full 40-character SHA).
PUBLIC_ADAPTER_REPOSITORY = "KitchenSink4AI/kitchensink4-license-community"
PUBLIC_ADAPTER_COMMIT = "c33f1a4cda744bd4f95234993e37f03c27705278"

#: The exact kitchensink4-license-community wheel on PyPI that releases require.
COMMUNITY_WHEEL_FILENAME = "kitchensink4_license_community-0.2.0-py3-none-any.whl"
COMMUNITY_WHEEL_SHA256 = "4ad5bf6ae2a677a2b51b9c62b7f1a44464940350f8e8c9ce04635a91ea73ff81"
PYPI_JSON_URL = "https://pypi.org/pypi/{name}/{version}/json"
PYPI_FILES_HOST = "files.pythonhosted.org"


class AdapterSourceError(RuntimeError):
    """The pinned public adapter source or wheel is missing or not what was pinned."""


def _files(package: Path) -> dict[str, bytes]:
    """Every file of an adapter package, by posix path, as tree_digest sees them."""
    if not package.is_dir():
        raise AdapterSourceError(f"{package} is not a directory")
    return {path.relative_to(package).as_posix(): path.read_bytes()
            for path in sorted(package.rglob("*"))
            if path.is_file() and "__pycache__" not in path.parts and path.suffix != ".pyc"}


def tree_digest(source: Path) -> str:
    """The resolvers' content digest over source/kitchensink4-license-community."""
    parts = [(f"{COMMUNITY_POLICY_DIST}/{rel}", hashlib.sha256(data).hexdigest())
             for rel, data in _files(source / COMMUNITY_POLICY_DIST).items()]
    if not parts:
        raise AdapterSourceError(f"No adapter files found under {source}")
    return hashlib.sha256(repr(sorted(parts)).encode()).hexdigest()


def public_pin() -> dict:
    """Where the release gate checks the public adapter source out from. Refuses unless pinned."""
    if not re.fullmatch(r"[0-9a-f]{40}", PUBLIC_ADAPTER_COMMIT):
        raise AdapterSourceError(
            "PUBLIC_ADAPTER_COMMIT is not a full 40-character commit SHA; set it to the "
            f"reviewed {PUBLIC_ADAPTER_REPOSITORY} release commit in a reviewed edit.")
    return {"repository": PUBLIC_ADAPTER_REPOSITORY, "commit": PUBLIC_ADAPTER_COMMIT,
            "path": f"packages/{COMMUNITY_POLICY_DIST}", "digest": COMMUNITY_DIGEST}


def check_tree(pinned_package: Path) -> None:
    """The in-tree adapter equals the pinned public source byte for byte, and its digest."""
    mine, theirs = _files(IN_TREE), _files(pinned_package)
    if mine != theirs:
        differ = sorted(p for p in set(mine) | set(theirs) if mine.get(p) != theirs.get(p))
        raise AdapterSourceError(
            f"the in-tree {COMMUNITY_POLICY_DIST} differs from the pinned public source: {differ[:10]}")
    found = tree_digest(IN_TREE.parent)
    if found != COMMUNITY_DIGEST:
        raise AdapterSourceError(f"adapter digest {found} != COMMUNITY_DIGEST {COMMUNITY_DIGEST}")


def pinned_wheel() -> dict:
    """The exact published adapter wheel a release requires. Refuses unless pinned."""
    m = re.fullmatch(r"kitchensink4_license_community-([0-9]+(?:\.[0-9]+)*)-py3-none-any\.whl",
                     COMMUNITY_WHEEL_FILENAME)
    if not m or not re.fullmatch(r"[0-9a-f]{64}", COMMUNITY_WHEEL_SHA256):
        raise AdapterSourceError(
            "COMMUNITY_WHEEL_FILENAME and COMMUNITY_WHEEL_SHA256 are not set. Releases require "
            "the exact kitchensink4-license-community wheel its publisher put on PyPI; pin the "
            "values its post-verify job printed, in a reviewed edit.")
    return {"filename": COMMUNITY_WHEEL_FILENAME, "sha256": COMMUNITY_WHEEL_SHA256,
            "version": m.group(1)}


def _https_get(url: str) -> bytes:
    import urllib.request
    request = urllib.request.Request(url, headers={"User-Agent": "ks4-adapter-source/2"})
    with urllib.request.urlopen(request, timeout=60) as response:  # noqa: S310 (https only)
        return response.read()


def fetch_pinned_wheel(destination: Path, get=_https_get) -> Path:
    """Download the pinned wheel from PyPI into destination; refuse any other bytes."""
    import json
    import urllib.parse
    pin = pinned_wheel()
    meta = json.loads(get(PYPI_JSON_URL.format(name=COMMUNITY_POLICY_DIST, version=pin["version"])))
    entries = [f for f in meta.get("urls", []) if f.get("filename") == pin["filename"]]
    if len(entries) != 1:
        raise AdapterSourceError(
            f"{pin['filename']} is not a file of {COMMUNITY_POLICY_DIST} {pin['version']} on PyPI")
    url = entries[0].get("url", "")
    parsed = urllib.parse.urlparse(url)
    if parsed.scheme != "https" or parsed.hostname != PYPI_FILES_HOST:
        raise AdapterSourceError(f"unexpected download URL {url!r}")
    if (entries[0].get("digests") or {}).get("sha256") != pin["sha256"]:
        raise AdapterSourceError("PyPI lists a different sha256 for the pinned wheel")
    data = get(url)
    if hashlib.sha256(data).hexdigest() != pin["sha256"]:
        raise AdapterSourceError("the downloaded wheel does not match COMMUNITY_WHEEL_SHA256")
    destination.mkdir(parents=True, exist_ok=True)
    target = destination / pin["filename"]
    target.write_bytes(data)
    return target


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--public-pin", action="store_true")
    group.add_argument("--check-tree", metavar="DIR")
    group.add_argument("--fetch-wheel", metavar="DIR")
    args = parser.parse_args(argv)
    try:
        if args.public_pin:
            for key, value in public_pin().items():
                print(f"{key}={value}")
        elif args.check_tree:
            check_tree(Path(args.check_tree))
            print(f"in-tree {COMMUNITY_POLICY_DIST} equals the pinned public source")
        else:
            print(fetch_pinned_wheel(Path(args.fetch_wheel)))
    except AdapterSourceError as e:
        print(f"ADAPTER PIN FAILED: {e}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
