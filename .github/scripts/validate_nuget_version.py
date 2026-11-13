import re
import subprocess
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

PROJECT_FILE = Path(
    "Xp.DvtReportWorkbookToolkit/Xp.DvtReportWorkbookToolkit.vbproj"
)
NUSPEC_FILE = Path(
    "Xp.DvtReportWorkbookToolkit/Xp.DvtReportWorkbookToolkit.nuspec"
)

VERSION_PATTERN = re.compile(r"^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$")


def parse_version(version):
    match = VERSION_PATTERN.fullmatch(version)

    if not match:
        raise ValueError(
            f"Invalid package version '{version}'. "
            "Expected MAJOR.MINOR.PATCH."
        )

    return tuple(int(part) for part in match.groups())


def get_project_version():
    root = ET.parse(PROJECT_FILE).getroot()

    element = next(
        (
            item
            for item in root.iter()
            if item.tag.split("}")[-1] == "Version"
        ),
        None,
    )

    if element is None or not element.text:
        raise ValueError("Version element not found in project file.")

    return element.text.strip()


def get_nuspec_version():
    root = ET.parse(NUSPEC_FILE).getroot()
    element = root.find("./metadata/version")

    if element is None or not element.text:
        raise ValueError("Version element not found in NuGet specification.")

    return element.text.strip()


def get_latest_release():
    result = subprocess.run(
        ["git", "tag", "--list", "v*"],
        check=True,
        capture_output=True,
        text=True,
    )

    releases = []

    for tag in result.stdout.splitlines():
        version = tag.removeprefix("v")

        try:
            releases.append((parse_version(version), tag))
        except ValueError:
            continue

    if not releases:
        raise ValueError("No valid release tags were found.")

    return max(releases)


def main():
    project_version = get_project_version()
    nuspec_version = get_nuspec_version()

    print(f"Project version: {project_version}")
    print(f"NuGet specification version: {nuspec_version}")

    if project_version != nuspec_version:
        raise ValueError("Project and NuGet specification versions do not match.")

    current_version = parse_version(project_version)
    latest_version, latest_tag = get_latest_release()

    print(f"Latest release tag: {latest_tag}")

    if current_version <= latest_version:
        raise ValueError(
            f"Version {project_version} must be greater than {latest_tag}."
        )

    print(f"Version validation successful: {project_version}")


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print(f"Version validation failed: {error}", file=sys.stderr)
        sys.exit(1)
