"""Remember folders and discover dated inputs without mixing source and PSI."""
import json
import os
import re
from pathlib import Path

def display_path(value):
    return str(value).strip().strip('"').replace('\\', '/')

def settings_file():
    return Path(os.environ.get('LOCALAPPDATA', str(Path.home()))) / 'SL_PSI_Auto' / 'settings.json'

def load_settings():
    try:
        data = json.loads(settings_file().read_text(encoding='utf-8'))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}

def save_settings(data):
    p = settings_file()
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix('.tmp')
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    tmp.replace(p)

def plan_matches(path, day, kind):
    token = '-s2' if kind=='source' else 's7'
    return path.suffix.lower() in ('.xls','.xlsx') and bool(re.fullmatch(
        day.strftime('%m%d') + token + r'(?:\s*\(\d+\))?', path.stem, re.I))

def plan_list_filename(day):
    return f'PLAN_LIST({day:%Y%m%d})S2,S7,STK_DFZ.xls'


def plan_list_matches(path, day):
    return path.suffix.lower() == '.xls' and bool(re.fullmatch(
        r'PLAN_LIST\s*\(' + day.strftime('%Y%m%d') +
        r'\)\s*S2\s*,\s*S7\s*,\s*STK_DFZ(?:\s*\(\d+\))?', path.stem, re.I))


def discover(day, folders, kind):
    seen = set()
    for folder in folders:
        p = Path(display_path(folder))
        if str(p) in seen:
            continue
        seen.add(str(p))
        try:
            candidates = [f for f in p.iterdir() if f.is_file() and not f.name.startswith('~$')]
            if kind in ('source','s7'):
                candidates = [f for f in candidates if plan_matches(f,day,kind)]
            elif kind == 'plan':
                candidates = [f for f in candidates if plan_list_matches(f, day)]
            else:
                candidates = [f for f in candidates if f.suffix.lower() == '.xlsx'
                              and re.fullmatch(r'SL전자.*PSI.*' + day.strftime('%Y%m%d'), f.stem, re.I)]
            if candidates:
                return display_path(max(candidates, key=lambda f: f.stat().st_mtime))
        except OSError:
            continue
    return ''

def output_name(day):
    return f'SL전자_PSI_{day:%Y%m%d}.xlsx'

def discover_previous_psi(day, folders, output_dir=None):
    from datetime import date
    roots = [Path(display_path(f)) for f in folders if f]
    if output_dir:
        output = Path(display_path(output_dir))
        roots.append(output)
        try:
            roots.extend(p for p in output.iterdir() if p.is_dir()
                         and re.fullmatch(r"[0-9]{8}_[0-9]{6}_[a-f0-9]{6}", p.name))
        except OSError:
            pass
    best = None
    for root in dict.fromkeys(roots):
        try:
            for path in root.iterdir():
                match = re.fullmatch(r"SL전자[_ ]+PSI[_ ]+([0-9]{8})[.]xlsx", path.name, re.I)
                if not match:
                    continue
                d = match[1]
                try:
                    file_day = date(int(d[:4]), int(d[4:6]), int(d[6:]))
                    if file_day >= day or not path.is_file():
                        continue
                    rank = (file_day, path.stat().st_mtime_ns)
                except (ValueError, OSError):
                    continue
                if best is None or rank > best[0]:
                    best = (rank, path)
        except OSError:
            continue
    return display_path(best[1]) if best else ""
