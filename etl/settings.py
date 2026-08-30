#!/usr/bin/env python3
"""
Creating the settings files on first run, from the examples shipped with the app.

WHY THE EXAMPLES ARE NOT THE REAL FILES
---------------------------------------
`etl/*.json` are two things at once: the shape the app expects, and everything the lab has
entered. If the app shipped them directly, then every update the author published would
arrive as a change to a file holding somebody's salaries - and `git pull` would ask them to
resolve a merge conflict in their own payroll.

So the app ships `etl/examples/*.json` and never touches them again. The live files are
created from those on first run and belong to the lab from that moment on. An update can
add an example, change an example, remove an example - and none of it reaches a file
anyone has typed into.

The consequence to keep in mind: a NEW setting cannot be introduced by editing an example,
because existing installs already have the live file and will not be re-seeded. New
settings have to read as optional, with the code supplying the default. Everything here
already works that way.
"""
import hashlib
import json
import os
import shutil

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXAMPLES = os.path.join(ROOT, "etl", "examples")
LIVE = os.path.join(ROOT, "etl")
SCHEMA = os.path.join(ROOT, "db", "schema.sql")


def schema_hash():
    """A fingerprint of db/schema.sql as it stands on disk, or None if it is unreadable.

    The database is derived data and deliberately does not sync between machines - each
    builds its own from the spreadsheets and etl/*.json. That makes a schema change easy
    to miss: `git pull` brings a new table, this machine's database is still the old
    shape, and the first sign of it is a tab that will not draw ("no such table: ...").

    So extract.py records this hash in `db_build` as it builds, and serve.py compares it
    against the file at launch. Both sides must compute it the same way, which is why it
    lives here rather than being written out twice.
    """
    try:
        with open(SCHEMA, "rb") as f:
            return hashlib.sha256(f.read()).hexdigest()[:16]
    except OSError:
        return None


def ensure_settings(verbose=False):
    """Create any missing settings file from its example. Never overwrites.

    Returns the list of files created, so a first run can say what it did rather than
    silently producing files the user did not ask for.
    """
    if not os.path.isdir(EXAMPLES):
        return []
    made = []
    for name in sorted(os.listdir(EXAMPLES)):
        if not name.endswith(".json"):
            continue
        dst = os.path.join(LIVE, name)
        if os.path.exists(dst):
            continue
        try:
            shutil.copyfile(os.path.join(EXAMPLES, name), dst)
            made.append(name)
        except OSError:
            continue
    if made and verbose:
        print(f"  created {len(made)} settings file(s) from etl/examples: "
              + ", ".join(made))
    return made


def example_names():
    if not os.path.isdir(EXAMPLES):
        return []
    return sorted(f for f in os.listdir(EXAMPLES) if f.endswith(".json"))


def missing_live():
    """Examples with no live counterpart - what ensure_settings would create."""
    return [n for n in example_names() if not os.path.exists(os.path.join(LIVE, n))]


def load(name, default=None):
    """Read a settings file, falling back to its example and then to `default`."""
    for path in (os.path.join(LIVE, name), os.path.join(EXAMPLES, name)):
        if os.path.exists(path):
            try:
                return json.load(open(path))
            except (OSError, ValueError):
                pass
    return {} if default is None else default


if __name__ == "__main__":
    made = ensure_settings(verbose=True)
    print(f"{len(made)} file(s) created" if made else "nothing missing")
