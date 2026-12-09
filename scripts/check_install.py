#!/usr/bin/env python3
"""Install officeagent beside officeagent-mcp from a wheels folder, then upgrade the pair.

Checks that both packages share one engine, that pip keeps them consistent through an
upgrade, and that the library still talks to the engine afterwards. Needs no network:
every wheel comes from the folder.

    python scripts/check_install.py --wheels dist --version 1.4.0 --upgrade-to 1.5.0 --outside 1.3.2
"""
from __future__ import annotations

import argparse
import subprocess
import sys
import tempfile
import venv
from pathlib import Path

PROBE = """
import officeagent, officeagent_engine, officeagent_mcp
assert officeagent_mcp.executable() == officeagent_engine.executable(), "two engines installed"
with officeagent.Client() as client:
    print(officeagent_engine.__version__, client.contract_version)
"""


class CheckError(Exception):
    pass


def run(python: Path, *args: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run([str(python), *args], capture_output=True, text=True, check=False)


def pip(python: Path, wheels: Path, *requirements: str) -> subprocess.CompletedProcess[str]:
    return run(python, "-m", "pip", "install", "--no-index", "--find-links", str(wheels),
               "--disable-pip-version-check", *requirements)


def installed(python: Path, step: str) -> tuple[str, str]:
    checked = run(python, "-m", "pip", "check")
    if checked.returncode:
        raise CheckError(f"{step}: pip check failed:\n{checked.stdout}{checked.stderr}")
    probe = run(python, "-c", PROBE)
    if probe.returncode:
        raise CheckError(f"{step}: the library could not use the engine:\n{probe.stderr[-2000:]}")
    engine, contract = probe.stdout.split()
    return engine, contract


def check(wheels: Path, version: str, upgrade_to: str | None, outside: str | None) -> None:
    with tempfile.TemporaryDirectory(prefix="officeagent-install-", ignore_cleanup_errors=True) as temporary:
        environment = Path(temporary) / "venv"
        venv.EnvBuilder(with_pip=True).create(environment)
        python = environment / ("Scripts/python.exe" if sys.platform == "win32" else "bin/python")

        first = pip(python, wheels, "officeagent", f"officeagent-mcp=={version}")
        if first.returncode:
            raise CheckError(f"officeagent with officeagent-mcp {version} did not install:\n{first.stderr[-2000:]}")
        engine, contract = installed(python, "install")
        if engine != version:
            raise CheckError(f"install: expected engine {version}, pip chose {engine}")
        print(f"co-install=passed engine={engine} contract={contract}")

        if upgrade_to:
            upgraded = pip(python, wheels, "--upgrade", f"officeagent-mcp=={upgrade_to}")
            if upgraded.returncode:
                raise CheckError(f"officeagent-mcp did not upgrade to {upgrade_to}:\n{upgraded.stderr[-2000:]}")
            engine, contract = installed(python, "upgrade")
            if engine != upgrade_to:
                raise CheckError(f"upgrade: the engine stayed at {engine}, expected {upgrade_to}")
            print(f"upgrade=passed engine={engine} contract={contract}")

        if outside:
            # pip installs a launcher whose pinned engine is outside the library's range, with only a
            # warning about the installed officeagent. pip check must name the conflict.
            pip(python, wheels, f"officeagent-mcp=={outside}")
            checked = run(python, "-m", "pip", "check")
            if checked.returncode == 0:
                raise CheckError(f"pip check accepted officeagent-mcp {outside} beside officeagent")
            if "officeagent" not in checked.stdout or "officeagent-engine" not in checked.stdout:
                raise CheckError(f"pip check failed for another reason:\n{checked.stdout}{checked.stderr}")
            print(f"range=passed flagged={outside}")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--wheels", type=Path, required=True,
                        help="folder with the officeagent, officeagent-mcp and officeagent-engine wheels")
    parser.add_argument("--version", required=True, help="engine release to install first")
    parser.add_argument("--upgrade-to", help="engine release to upgrade officeagent-mcp to")
    parser.add_argument("--outside", help="engine release in the folder that is outside the library's range")
    args = parser.parse_args()
    try:
        check(args.wheels.resolve(), args.version, args.upgrade_to, args.outside)
    except CheckError as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
