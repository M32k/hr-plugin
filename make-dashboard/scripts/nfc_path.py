"""한글 경로 찾기 — 맥은 한글 폴더·파일 이름을 NFD로, 스크립트·터미널은 보통 NFC로 쓴다.
이름의 정규화(NFC/NFD) 차이를 무시하고 실제 디스크에 있는 경로를 찾는다.
make-dashboard의 build_dashboard.py, check_inputs.py, check_output.py가 함께 쓴다.
(hr-risk에도 같은 이름의 파일이 있지만 서로의 폴더를 참조하지 않고 스킬마다 따로 가진다.)
"""
import os
import unicodedata as u


def nfc(s):
    """NFC 표기. 화면 출력, 시트·열 이름·셀 글자 비교에 쓴다."""
    return u.normalize('NFC', str(s))


def resolve(path):
    """경로의 각 부분(폴더·파일)을 NFC 기준으로 비교해 실제 이름으로 바꾼 경로를 돌려준다.
    os.path.exists로 먼저 확인하지 않고 항상 상위 폴더의 실제 목록에서 고른다
    (일부 마운트에서는 정규화가 다른 이름에 exists가 참을 돌려주고 그 뒤 접근이 실패하기 때문).
    찾지 못한 부분부터는 주어진 이름 그대로 둔다 (없는 경로면 os.path.exists가 False)."""
    path = os.path.normpath(os.path.expanduser(str(path)))
    parts = path.split(os.sep)
    cur = os.sep if path.startswith(os.sep) else ''
    for i, part in enumerate(parts):
        if part in ('', '.'):
            continue
        if part == '..':
            cur = os.path.join(cur, part) if cur else part
            continue
        try:
            names = os.listdir(cur or '.')
        except OSError:
            names = []
        hit = part if part in names else next((p for p in names if nfc(p) == nfc(part)), None)
        if hit is None:  # 못 찾으면 나머지는 그대로 붙인다
            return os.path.join(cur, *parts[i:]) if cur else os.path.join(*parts[i:])
        cur = os.path.join(cur, hit) if cur else hit
    return cur or '.'


def ensure_dir(path):
    """정규화 차이를 무시하고 폴더를 찾고, 없으면 만든다. 실제 경로를 돌려준다.
    이미 NFD로 있는 '출력' 폴더 옆에 NFC '출력' 폴더를 새로 만들지 않기 위해 쓴다."""
    p = resolve(path)
    os.makedirs(p, exist_ok=True)
    return p
