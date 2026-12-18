import json
import os
import subprocess
import sys

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
SCRIPTS = os.path.join(ROOT, "skills", "csv-to-ics-converter", "scripts")
FIX = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fixtures")
sys.path.insert(0, SCRIPTS)


def fx(name):
    return os.path.join(FIX, name)


def run(script, *args, check=True):
    p = subprocess.run([sys.executable, os.path.join(SCRIPTS, script), *args], capture_output=True, text=True)
    if check and p.returncode != 0:
        raise AssertionError(f"{script} {args} exited {p.returncode}: {p.stderr}")
    return p


def run_json(script, *args):
    return json.loads(run(script, *args, "--json").stdout)


def tmp(name):
    import tempfile
    d = tempfile.mkdtemp(prefix="ics-test-")
    return os.path.join(d, name)


def write(path, text, encoding="utf-8"):
    with open(path, "w", encoding=encoding, newline="") as f:
        f.write(text)
    return path


def events_of(path):
    """Parse an .ics written by the scripts with the skill's own reader: {summary: CalEvent}."""
    from icskit import read_calendar_file, calendar_events
    cals, problems, warns, _ = read_calendar_file(path)
    assert not problems, problems
    out = []
    for c in cals:
        out += calendar_events(c, path, [])
    return out


def read(path, mode="r"):
    if "b" in mode:
        with open(path, mode) as f:
            return f.read()
    with open(path, mode, encoding="utf-8") as f:
        return f.read()
