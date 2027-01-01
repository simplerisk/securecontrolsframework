#!/usr/bin/env python3
"""Find a new SCF release and download what build_requirements.py needs. See tools/README.md.

    find_release.py detect releases.json [--version 2026.4]
    find_release.py fetch 2026.4 releases.json folder

releases.json is GitHub's list of the SCF's releases, newest first. Everything downloaded is
untrusted: it goes to a new folder outside the repository, and is only ever read as data.
"""

import argparse
import json
import os
import re
import subprocess
import sys
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from multiprocessing import Pool
from pathlib import Path

TOOLS = Path(__file__).resolve().parent
SCF_REPOSITORY = "securecontrolsframework/securecontrolsframework"
PDF_FOLDER = "https://content.securecontrolsframework.com/strm/"
PDF_NAME = re.compile(r"scf-strm-[A-Za-z0-9._-]+\.pdf")
BRANCH = "requirement-list-"
MAX_BYTES = 100 * 1024 * 1024
MAX_MISSING = 0.1  # a larger share of absent PDFs means they moved


class ReleaseError(Exception):
    """A release can't be built automatically, and a person must look."""


# --- Detecting -------------------------------------------------------------

def version_key(version):
    return [int(part) for part in version.split(".")]


def workbook_of(release):
    """(version, asset) of a release's spreadsheet.

    The version is the one in the file's name, as SimpleRisk reads it. Tags differ: 2025.3 holds 2025.3.1.
    """
    books = [asset for asset in release["assets"] if asset["name"].lower().endswith(".xlsx")]
    if len(books) != 1:
        raise ReleaseError(f"release {release['tag_name']!r} has {len(books)} spreadsheets instead of one")
    found = re.search(r"(\d{4})[.\-](\d+(?:[.\-]\d+)*)", books[0]["name"])
    if not found:
        raise ReleaseError(f"no version in the spreadsheet's name {books[0]['name']!r}")
    return f"{found[1]}.{found[2].replace('-', '.')}", books[0]


def public_releases(releases):
    return sorted((release for release in releases if not release["draft"] and not release["prerelease"]),
                  key=lambda release: release["published_at"], reverse=True)


def find_release(releases, version):
    """The release whose spreadsheet has this version."""
    for release in public_releases(releases):
        try:
            if workbook_of(release)[0] == version:
                return release
        except ReleaseError:
            continue
    raise ReleaseError(f"the SCF has no release with a {version} spreadsheet")


def detect(releases, index, branches, version=None, current="main"):
    """(version to build or None, why). Without a version, looks at the latest release only.

    current: the branch the workflow runs from. From a list's own branch, that list is built again.
    """
    if current.startswith(BRANCH):
        version = version or current.removeprefix(BRANCH)
        if current != branch_for(version):
            raise ReleaseError(f"run {version} from main or from {branch_for(version)}, not from {current}")
    elif current != "main":
        raise ReleaseError(f"run this from main or from a {BRANCH}* branch, not from {current}")
    if version:
        if not re.fullmatch(r"\d{4}(\.\d+)+", version):
            raise ReleaseError("the version must look like 2026.4")
        find_release(releases, version)
    else:
        latest = public_releases(releases)
        if not latest:
            raise ReleaseError("the SCF has no releases")
        version = workbook_of(latest[0])[0]
    if current == branch_for(version):
        return version, f"building {version} again for its branch"
    if version in index:
        return None, f"requirements/index.json already has {version}"
    if branch_for(version) in branches:
        return None, f"the branch {branch_for(version)} already exists, so {version} is waiting for review"
    return version, f"{version} has no requirement list yet"


def branch_for(version):
    return BRANCH + version


# --- Downloading -----------------------------------------------------------

class NoRedirects(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *args):
        return None


def download(url, path, attempts=3):
    """Save a PDF. False if the server says there is none; any other trouble is an error."""
    opener = urllib.request.build_opener(NoRedirects)
    request = urllib.request.Request(url, headers={"User-Agent": "scf-requirement-lists/1.0"})
    for attempt in range(1, attempts + 1):
        try:
            with opener.open(request, timeout=120) as response:
                content = response.read(MAX_BYTES + 1)
                whole = len(content) == int(response.headers.get("Content-Length") or len(content))
            break
        except urllib.error.HTTPError as error:
            if error.code == 404:
                return False
            problem = f"HTTP {error.code}"
        except OSError as error:
            problem = str(error)
        if attempt == attempts:
            raise ReleaseError(f"could not download {url}: {problem}")
    if len(content) > MAX_BYTES:
        raise ReleaseError(f"{url} is larger than {MAX_BYTES} bytes")
    if not whole or not content.startswith(b"%PDF"):
        raise ReleaseError(f"{url} is not a whole PDF")
    path.write_bytes(content)
    return True


def wanted_pdfs(frameworks, overrides):
    """(PDF names to download, those a supplement override also needs from an earlier release)."""
    wanted, earlier = set(), set()
    for framework in frameworks:
        override = overrides.get(framework.header, {})
        name = override["pdf_file"]["file"] if "pdf_file" in override else framework.pdf_file
        if PDF_NAME.fullmatch(name):
            wanted.add(name)
            if "supplement" in override:
                earlier.add(name)
    return sorted(wanted), sorted(earlier)


def choose_earlier(names, trees):
    """{PDF name: (tag, path)} from the newest earlier release that has each. trees: [(tag, [path])], newest first."""
    found = {}
    for tag, paths in trees:
        for path in paths:
            name = path.rsplit("/", 1)[-1]
            if name in names and name not in found:
                found[name] = (tag, path)
    return found


def printed_version(path):
    import pdfplumber
    with pdfplumber.open(path) as pdf:
        return version_in(pdf.pages[0].extract_text() or "")


def version_in(text):
    found = re.search(r"\(SCF\)\s+version\s+(\d{4}(?:\.\d+)+)", text)
    return found and found[1]


def check_pdfs(version, wanted, missing, printed):
    """Stop unless the PDFs are this release's. Each release overwrites them at the same address.

    printed: {PDF name: SCF version on its first page, or None}
    """
    from build_requirements import is_version
    if len(missing) > MAX_MISSING * len(wanted):
        raise ReleaseError(f"{len(missing)} of {len(wanted)} mapping PDFs are not at {PDF_FOLDER}, "
                           f"for example {missing[0] if missing else 'none'}")
    stale = [f"{name} ({marked or 'no version'})" for name, marked in sorted(printed.items())
             if not marked or not is_version(marked, version)]
    if not printed or stale:
        raise ReleaseError(f"{len(stale)} of {len(printed)} mapping PDFs are not marked as SCF {version}, so the SCF "
                           f"may still be publishing them, or has published a later release: {', '.join(stale[:20])}")


def gh(*arguments):
    return subprocess.run(["gh", *arguments], check=True, capture_output=True, text=True, encoding="utf-8").stdout


def fetch(version, releases, folder):
    """Download to folder/scf.xlsx, folder/pdfs and folder/earlier."""
    from build_requirements import read_overrides, read_workbook
    folder = folder.resolve()
    if folder.is_relative_to(TOOLS.parent):
        raise ReleaseError("download outside the repository, so nothing can be committed or run from there")
    for name in ("pdfs", "earlier"):
        (folder / name).mkdir(parents=True)

    release = find_release(releases, version)
    gh("release", "download", release["tag_name"], "--repo", SCF_REPOSITORY,
       "--pattern", workbook_of(release)[1]["name"], "--output", str(folder / "scf.xlsx"))
    frameworks = read_workbook(folder / "scf.xlsx", version)
    wanted, supplemented = wanted_pdfs(frameworks, read_overrides(TOOLS / "overrides", frameworks))
    if not wanted:
        raise ReleaseError("the spreadsheet names no mapping PDFs")

    with ThreadPoolExecutor(4) as pool:
        found = list(pool.map(lambda name: download(PDF_FOLDER + name, folder / "pdfs" / name), wanted))
    missing = [name for name, there in zip(wanted, found) if not there]
    with Pool() as pool:
        paths = sorted((folder / "pdfs").iterdir())
        printed = dict(zip((path.name for path in paths), pool.map(printed_version, paths)))
    check_pdfs(version, wanted, missing, printed)
    print(f"{len(printed)} of {len(wanted)} mapping PDFs, all marked as SCF {version}. Missing: {missing or 'none'}")

    chosen = {}
    for earlier in public_releases(releases):
        if set(chosen) == set(supplemented):
            break
        if earlier["published_at"] < release["published_at"]:
            tag = earlier["tag_name"]
            tree = json.loads(gh("api", f"repos/{SCF_REPOSITORY}/git/trees/{urllib.parse.quote(tag)}?recursive=1"))
            paths = [entry["path"] for entry in tree["tree"] if entry["type"] == "blob"]
            chosen = {**choose_earlier(supplemented, [(tag, paths)]), **chosen}
    for name, (tag, path) in sorted(chosen.items()):
        url = f"https://raw.githubusercontent.com/{SCF_REPOSITORY}/{urllib.parse.quote(tag)}/{urllib.parse.quote(path)}"
        download(url, folder / "earlier" / name)
        print(f"earlier {name}: from {tag}")
    for name in sorted(set(supplemented) - set(chosen)):
        print(f"earlier {name}: no earlier release still has it")


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    commands = parser.add_subparsers(dest="command", required=True)
    command = commands.add_parser("detect", help="print the version to build, if any")
    command.add_argument("releases", type=Path)
    command.add_argument("--version", help="a release to build, instead of the latest")
    command.add_argument("--branches", default="", help="this repository's branches, separated by spaces")
    command.add_argument("--current", default="main", help="the branch the workflow runs from")
    command = commands.add_parser("fetch", help="download a release's spreadsheet and mapping PDFs")
    command.add_argument("version")
    command.add_argument("releases", type=Path)
    command.add_argument("folder", type=Path, help="a new folder outside the repository")
    args = parser.parse_args()

    releases = json.loads(args.releases.read_text(encoding="utf-8"))
    try:
        if args.command == "fetch":
            return fetch(args.version, releases, args.folder)
        index = json.loads((TOOLS.parent / "requirements" / "index.json").read_text(encoding="utf-8"))
        version, reason = detect(releases, index, args.branches.split(), args.version, args.current)
    except ReleaseError as error:
        sys.exit(f"Stopped: {error}")
    print(reason)
    if "GITHUB_OUTPUT" in os.environ:
        with open(os.environ["GITHUB_OUTPUT"], "a", encoding="utf-8") as output:
            output.write(f"version={version or ''}\n")


if __name__ == "__main__":
    main()
