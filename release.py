"""
release.py - build a self-contained release zip for one skill in this repository.

    python release.py ia-programme 2.4          -> dist/skill-ia-programme-2.4.zip
    python release.py ia-extract 1.0            -> dist/skill-ia-extract-1.0.zip
    python release.py zipper 1.3                -> dist/skill-zipper-1.3.zip
    python release.py all                       -> every ia-* skill, each at the version in its CHANGELOG.md

What goes into the zip: the skill folder as it is in the repository, plus whatever it needs to run on its own
(users only ever have the zip, never the repository):
  - ia-programme and ia-learn                  get a copy of ia-lib/ as <skill>/lib/ (the content libraries they read)
  - ia-learn and ia-document                   get a copy of ia-programme/scripts/awp.py (their engine)
  - ia-programme, ia-document and ia-learn     get ia-template/agent/planner.txt as ref/agent-instructions.txt (their Copilot agent's instructions)
The zip unpacks to a single folder named after the skill; SKILL.md is its entry point.
In the zip, the description in SKILL.md starts with the version ("v2.4 - Build ...") so that a skills list shows which release is installed.
Also writes dist/copilot-<skill>-<version>.zip for Microsoft 365 Copilot Agent Builder's "Upload skill": the same files
with SKILL.md at the zip root, no directory entries and no Unix attributes (Agent Builder rejects zips that have them).
Also writes an extension-less 7z copy named YYYYMMDD<letter> when py7zr is installed (for chats that strip extensions).
"""
import os, sys, shutil, zipfile, datetime as dt

ROOT = os.path.dirname(os.path.abspath(__file__))

def build(skill, version):
    src = os.path.join(ROOT, skill)
    if not os.path.isdir(src) or not os.path.exists(os.path.join(src, 'SKILL.md')): raise SystemExit(f'{skill}: no such skill folder with a SKILL.md')
    stage = os.path.join(ROOT, 'dist', '_stage'); shutil.rmtree(stage, ignore_errors=True)
    dst = os.path.join(stage, skill); shutil.copytree(src, dst, ignore=shutil.ignore_patterns('__pycache__', '*.pyc', '.DS_Store'))
    md = os.path.join(dst, 'SKILL.md'); txt = open(md, encoding='utf-8').read()          # the version leads the description, so a skills list that shows only the description shows which release is installed
    head, sep, rest = txt.partition('\ndescription: ')
    if not sep or not head.startswith('---'): raise SystemExit(f'{skill}/SKILL.md: front matter with a "description:" line not found')
    open(md, 'w', encoding='utf-8', newline='\n').write(f'{head}{sep}v{version} - {rest}')
    if skill in ('ia-programme', 'ia-learn'):                           # the two skills that read the content libraries
        shutil.copytree(os.path.join(ROOT, 'ia-lib'), os.path.join(dst, 'lib'), ignore=shutil.ignore_patterns('README.md'))
    if skill in ('ia-programme', 'ia-document', 'ia-learn'):            # the planner's instructions travel with the work-programme skills
        shutil.copy(os.path.join(ROOT, 'ia-template', 'agent', 'planner.txt'), os.path.join(dst, 'ref', 'agent-instructions.txt'))
    if skill in ('ia-learn', 'ia-document'):
        shutil.copy(os.path.join(ROOT, 'ia-programme', 'scripts', 'awp.py'), os.path.join(dst, 'scripts', 'awp.py'))
    os.makedirs(os.path.join(ROOT, 'dist'), exist_ok=True)
    out = os.path.join(ROOT, 'dist', f'skill-{skill}-{version}.zip')
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for folder, _, files in os.walk(dst):
            for f in sorted(files):
                p = os.path.join(folder, f); z.write(p, os.path.relpath(p, stage))
    flat = os.path.join(ROOT, 'dist', f'copilot-{skill}-{version}.zip')
    names = sorted(os.path.relpath(os.path.join(folder, f), dst).replace(os.sep, '/') for folder, _, files in os.walk(dst) for f in files)
    names.sort(key=lambda n: n != 'SKILL.md')
    with zipfile.ZipFile(flat, 'w', zipfile.ZIP_DEFLATED) as z:
        for n in names:
            zi = zipfile.ZipInfo(n, dt.datetime.now().timetuple()[:6]); zi.compress_type = zipfile.ZIP_DEFLATED; zi.create_system = 0; zi.external_attr = 0o600 << 16  # as in the zip Agent Builder accepted (copilot-ia-programme-2.1)
            with open(os.path.join(dst, n), 'rb') as fh: z.writestr(zi, fh.read())
    seven = None
    try:
        import py7zr
        seven = os.path.join(ROOT, 'dist', dt.date.today().strftime('%Y%m%d') + {'ia-programme': 'a', 'ia-learn': 'b', 'etcmail': 'c', 'ia-document': 'd'}.get(skill, 'z'))
        with py7zr.SevenZipFile(seven, 'w') as z: z.writeall(dst, skill)
    except ImportError: pass
    shutil.rmtree(stage, ignore_errors=True)
    n = len(zipfile.ZipFile(out).namelist())
    print(f'{out}  ({n} files)\n{flat}  (same files, flat, for Copilot Agent Builder)' + (f'\n{seven}  (same content, 7z, no extension)' if seven else ''))
    return out

def changelog_version(skill):
    """The newest version in <skill>/CHANGELOG.md: the first table row after the header, second column."""
    path = os.path.join(ROOT, skill, 'CHANGELOG.md')
    if not os.path.exists(path): raise SystemExit(f'{skill}: no CHANGELOG.md to take the version from')
    rows = [l for l in open(path, encoding='utf-8').read().splitlines() if l.startswith('|') and not set(l) <= set('|- ')]
    if len(rows) < 2: raise SystemExit(f'{skill}/CHANGELOG.md: no version row found')
    return rows[1].split('|')[2].strip()

if __name__ == '__main__':
    if len(sys.argv) == 2 and sys.argv[1] == 'all':
        for s in sorted(d for d in os.listdir(ROOT) if d.startswith('ia-') and os.path.exists(os.path.join(ROOT, d, 'SKILL.md'))):
            build(s, changelog_version(s))
        sys.exit(0)
    if len(sys.argv) != 3: print(__doc__); sys.exit(1)
    build(sys.argv[1], sys.argv[2])
