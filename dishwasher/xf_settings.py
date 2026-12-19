"""Portable path display and settings shared across program updates."""
import json
import ntpath
import os
from pathlib import Path, PureWindowsPath

PATH_KEYS = ('plan', 'bom', 's7', 'template', 'output')

def normalize_path(value, base):
    value = str(value or '').strip()
    if len(value)>1 and value[0]==value[-1] and value[0] in ('"', "'"):
        value=value[1:-1].strip()
    if not value:
        return ''
    if PureWindowsPath(value).is_absolute():
        return ntpath.normpath(value).replace('\\','/')
    p=Path(value).expanduser()
    if not p.is_absolute():p=Path(base)/p
    return p.resolve().as_posix()

def normalize_paths(paths, base):
    return {key:normalize_path(value,base) for key,value in paths.items() if key in PATH_KEYS}

def user_settings_path(base):
    root=os.environ.get('LOCALAPPDATA')
    return Path(root)/'XF_식세기PSI'/'설정.json' if root else Path(base)/'설정.json'

def load_settings(base, shared=None):
    shared=Path(shared) if shared else user_settings_path(base)
    for path in dict.fromkeys((shared,Path(base)/'설정.json')):
        try:
            data=json.loads(path.read_text(encoding='utf-8'))
            if isinstance(data,dict):return normalize_paths(data,base)
        except (OSError, ValueError):pass
    return {}

def save_settings(paths, base, shared=None):
    """Store bundled defaults relative to the current program, not old folders."""
    base=Path(base)
    paths=normalize_paths(paths,base)
    for key,name in (('bom','BOM_LIST1.xlsx'),('template','XF_식세기PSI_양식.xlsx'),('output','결과')):
        if paths.get(key)==normalize_path(base/name,base):paths[key]=name
    text=json.dumps(paths,ensure_ascii=False,indent=2)
    shared=Path(shared) if shared else user_settings_path(base)
    errors=[]
    for target in dict.fromkeys((shared,base/'설정.json')):
        try:
            target.parent.mkdir(parents=True,exist_ok=True)
            temp=target.with_suffix('.json.tmp')
            temp.write_text(text,encoding='utf-8')
            temp.replace(target)
            return
        except OSError as exc:errors.append(exc)
    raise OSError('경로 설정을 저장하지 못했습니다: '+str(errors[-1]))
