"""sync_from_github.py: bring the FAO skills and scripts on this PC up to date from GitHub (28 Nov 2026).

GitHub (fdefoglio/FAO_part2_LTJ) is the source of truth; a plugin copy goes stale. This script copies
  skills/<name>/**            -> C:\\Users\\User\\.claude\\skills\\<name>\\      (user-level skills, read from disk by Claude Code)
  tools/** (not data/)        -> C:\\Temp\\Research-LE\\_tools\\
  docs/FAO_series_defaults.md -> C:\\Temp\\Research-LE\\FAO_series_defaults.md
  docs/job_template/**        -> C:\\Temp\\Research-LE\\_template\\       (files of a new job folder)
  FAO_single_run_manuscript_procedure_JWGD.md -> ...\\skills\\fao-manuscript-editing\\references\\final-check-jwgd.md
Only files that differ are replaced; the old copy goes to C:\\Temp\\Research-LE\\_sync_backup\\<timestamp>\\ (never inside a skill folder). Dry run by default.

  python -I -X utf8 sync_from_github.py                    (shows what would change, branch main)
  python -I -X utf8 sync_from_github.py --apply [--branch fao-pre-export-cleanup]
No login is needed (public repository). Fetch this script itself with:
  curl -sSLf -o sync_from_github.py https://raw.githubusercontent.com/fdefoglio/FAO_part2_LTJ/main/tools/sync_from_github.py
After syncing, remove any plugin copy of fao-manuscript-editing or fao-pre-export-cleanup, or two versions are loaded."""
import argparse, json, os, shutil, sys, time, urllib.request

REPO = 'fdefoglio/FAO_part2_LTJ'
SKILLS = os.path.join(os.path.expanduser('~'), '.claude', 'skills')
JOBS = r'C:\Temp\Research-LE'


def _gh_token():
    try:
        import subprocess
        r = subprocess.run(['gh', 'auth', 'token'], capture_output=True, text=True, timeout=15)
        return r.stdout.strip() if r.returncode == 0 else ''
    except Exception:
        return ''


def get(url):
    h = {'User-Agent': 'fao-sync'}
    tok = os.environ.get('GITHUB_TOKEN') or _gh_token()
    if tok and 'api.github.com' in url:
        h['Authorization'] = 'Bearer ' + tok  # lifts the anonymous limit of 60 calls an hour
    req = urllib.request.Request(url, headers=h)
    return urllib.request.urlopen(req, timeout=60).read()


def target(path):
    parts = path.split('/')
    if parts[0] == 'skills' and len(parts) > 2:
        return os.path.join(SKILLS, *parts[1:]), os.path.join(SKILLS, parts[1])
    if parts[0] == 'tools' and len(parts) > 1 and parts[1] not in ('data', 'README.md'):
        return os.path.join(JOBS, '_tools', *parts[1:]), os.path.join(JOBS, '_tools')
    if path == 'FAO_single_run_manuscript_procedure_JWGD.md':   # single master of the final check (Phase 10)
        return (os.path.join(SKILLS, 'fao-manuscript-editing', 'references', 'final-check-jwgd.md'),
                os.path.join(SKILLS, 'fao-manuscript-editing'))
    if path == 'docs/FAO_series_defaults.md':
        return os.path.join(JOBS, 'FAO_series_defaults.md'), JOBS
    if parts[0] == 'docs' and len(parts) > 2 and parts[1] == 'job_template':   # new-job template (VGGT retro row 25)
        return os.path.join(JOBS, '_template', *parts[2:]), JOBS
    return None, None


def main():
    a = argparse.ArgumentParser(); a.add_argument('--branch', default='main'); a.add_argument('--apply', action='store_true')
    a = a.parse_args()
    tree = json.loads(get(f'https://api.github.com/repos/{REPO}/git/trees/{a.branch}?recursive=1'))
    stamp = time.strftime('%Y%m%d_%H%M%S'); new = changed = same = 0
    for e in tree['tree']:
        if e['type'] != 'blob':
            continue
        dst, root = target(e['path'])
        if not dst:
            continue
        data = get(f'https://raw.githubusercontent.com/{REPO}/{a.branch}/{e["path"]}')
        if os.path.exists(dst):
            if open(dst, 'rb').read().replace(b'\r\n', b'\n') == data.replace(b'\r\n', b'\n'):  # line endings are not a change
                same += 1; continue
            changed += 1; tag = 'CHANGED'
        else:
            new += 1; tag = 'NEW'
        print(f'{tag:8} {dst}')
        if a.apply:
            if tag == 'CHANGED':
                bk = os.path.join(JOBS, '_sync_backup', stamp, os.path.relpath(dst, os.path.dirname(root) if root.startswith(SKILLS) else JOBS))
                os.makedirs(os.path.dirname(bk), exist_ok=True); shutil.copy2(dst, bk)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            open(dst, 'wb').write(data)
    print(f'{new} new, {changed} changed, {same} unchanged on branch {a.branch}.' + ('' if a.apply else ' Dry run: add --apply to write.'))


if __name__ == '__main__':
    main()

