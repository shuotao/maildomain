# -*- coding: utf-8 -*-
"""safety_gate.py — 提交與推送前的去敏安全閘門。

目的：這個 repo 只放方法與工具。任何內部資料（郵件、人名、信箱、公司與專案名稱、金鑰）
在進版控之前要被擋下來。clone 之後先執行一次 `install-hook`，之後每次 commit／push 會自動檢查。

檢查項目
  1. 禁止的檔案類型與路徑（郵件、Office 文件、知識庫內容…）
  2. 通用樣式：非範例網域的電子信箱、含使用者名稱的本機路徑
  3. 你的私有詞庫 safety-terms.local.txt（每行一個正規表示式；本檔被 .gitignore 排除，不會外流）
  4. 金鑰與密碼：使用開源的 detect-secrets（Yelp, Apache-2.0）；未安裝時會提示並略過這一項
     安裝：python -m pip install --user detect-secrets

用法
  python tools/safety_gate.py scan --staged        檢查已 git add 的內容（pre-commit 用）
  python tools/safety_gate.py scan --tracked       檢查所有已追蹤檔案（pre-push 用）
  python tools/safety_gate.py scan <檔案或資料夾…>  檢查指定路徑
  python tools/safety_gate.py sanitize <來源> <目的> --map alias-map.local.json
                                                   依代稱對照表產生去識別化副本，再對結果做 scan
  python tools/safety_gate.py install-hook         安裝 git pre-commit 與 pre-push 掛鉤
  python tools/safety_gate.py init                 建立私有詞庫範例檔

誤判處理：在 .safety-allow（可進版控）每行寫一個正規表示式，命中的字串會被放行。
結束碼：0 通過；1 有發現；2 用法或環境錯誤。
"""
import sys, os, re, json, subprocess, argparse, shutil

TERMS_FILE = 'safety-terms.local.txt'
ALLOW_FILE = '.safety-allow'

BLOCKED_PATH = [
    r'(^|/)mail/', r'(^|/)reports/', r'(^|/)status-export/', r'(^|/)reference/',
    r'(^|/)knowledge/(?!README\.md$)', r'(^|/)mail-status_.*\.json$',
    r'\.(msg|eml|pst|ost|docx?|xlsx?|pptx?|pdf|zip|7z)$', r'\.local\.(json|md|txt)$',
]
GENERIC = [
    ('電子信箱', r'[A-Za-z0-9._%+-]+@(?!example\\?\.(?:com|org|net)\b)(?!users\.noreply\.github\.com\b)[A-Za-z0-9-]+(?:\\?\.[A-Za-z0-9-]+)+'),
    ('本機使用者路徑', r'[A-Za-z]:\\+Users\\+(?!<|Public\b|\$|%)[^\\\s`"\'<>|]+'),
    ('本機使用者路徑', r'/(?:home|Users)/(?!<|\$)[A-Za-z0-9._-]+/'),
]
TEXT_EXT = {'.md', '.txt', '.ps1', '.psm1', '.py', '.json', '.yml', '.yaml', '.html', '.js', '.css', '.csv', '.cfg', '.ini', '.sh', ''}


def repo_root():
    try:
        return subprocess.run(['git', 'rev-parse', '--show-toplevel'], capture_output=True, text=True, check=True).stdout.strip()
    except Exception:
        return os.getcwd()


def load_lines(path):
    if not os.path.exists(path):
        return []
    out = []
    for line in open(path, encoding='utf-8-sig'):
        line = line.rstrip('\n')
        if line.strip() and not line.lstrip().startswith('#'):
            out.append(line)
    return out


def git_lines(args):
    r = subprocess.run(['git'] + args, capture_output=True)
    return [x for x in r.stdout.decode('utf-8', 'replace').split('\0') if x]


def collect(args, root):
    """回傳 [(顯示路徑, bytes)]"""
    items = []
    if args.staged:
        for p in git_lines(['diff', '--cached', '--name-only', '--diff-filter=ACMR', '-z']):
            b = subprocess.run(['git', 'show', ':' + p], capture_output=True).stdout
            items.append((p, b))
    elif args.tracked:
        for p in git_lines(['ls-files', '-z']):
            fp = os.path.join(root, p)
            if os.path.isfile(fp):
                items.append((p, open(fp, 'rb').read()))
    else:
        for target in args.paths or ['.']:
            if os.path.isfile(target):
                items.append((target.replace('\\', '/'), open(target, 'rb').read()))
                continue
            for d, dirs, files in os.walk(target):
                dirs[:] = [x for x in dirs if x not in ('.git', '__pycache__')]
                for f in files:
                    fp = os.path.join(d, f)
                    items.append((os.path.relpath(fp, target).replace('\\', '/'), open(fp, 'rb').read()))
    if not (args.staged or args.tracked):
        # 指定路徑模式：略過被 .gitignore 排除的本機檔（例如私有詞庫本身）
        try:
            names = [p for p, _ in items]
            r = subprocess.run(['git', 'check-ignore', '-z', '--stdin'], input='\0'.join(names).encode('utf-8'), capture_output=True)
            ignored = set(x for x in r.stdout.decode('utf-8', 'replace').split('\0') if x)
            items = [(p, b) for p, b in items if p not in ignored]
        except Exception:
            pass
    return items


def scan_items(items, root, quiet=False):
    terms = [(t, re.compile(t)) for t in load_lines(os.path.join(root, TERMS_FILE))]
    allow = [re.compile(t) for t in load_lines(os.path.join(root, ALLOW_FILE))]
    generic = [(n, re.compile(p)) for n, p in GENERIC]
    blocked = [re.compile(p, re.I) for p in BLOCKED_PATH]
    findings = []

    def allowed(s):
        return any(a.search(s) for a in allow)

    for path, data in items:
        norm = path.replace('\\', '/')
        if os.path.basename(norm).upper().startswith(('LICENSE', 'COPYING')):
            continue  # 授權檔的著作權人本來就是公開資訊
        if any(b.search(norm) for b in blocked):
            findings.append((path, 0, '禁止的檔案或路徑', norm))
            continue
        if os.path.splitext(norm)[1].lower() not in TEXT_EXT:
            continue
        try:
            text = data.decode('utf-8-sig')
        except UnicodeDecodeError:
            findings.append((path, 0, '非 UTF-8 文字檔（無法檢查）', ''))
            continue
        for kind, rx in generic + [('私有詞庫', r) for _, r in terms]:
            for m in rx.finditer(text):
                s = m.group(0)
                if allowed(s):
                    continue
                findings.append((path, text.count('\n', 0, m.start()) + 1, kind, s))
    # 金鑰：detect-secrets（開源）
    ds_note = ''
    try:
        from detect_secrets import SecretsCollection
        from detect_secrets.settings import default_settings
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            sc = SecretsCollection()
            with default_settings():
                for i, (path, data) in enumerate(items):
                    if os.path.splitext(path)[1].lower() not in TEXT_EXT:
                        continue
                    fp = os.path.join(td, '%d_%s' % (i, os.path.basename(path)))
                    open(fp, 'wb').write(data)
                    before = len(list(sc))
                    sc.scan_file(fp)
                    for fn, secret in list(sc)[before:]:
                        if not allowed(secret.type):
                            findings.append((path, secret.line_number, '疑似金鑰（detect-secrets）', secret.type))
    except ImportError:
        ds_note = '（未安裝 detect-secrets，已略過金鑰檢查：python -m pip install --user detect-secrets）'
    if not quiet:
        if not terms:
            print('提醒：找不到私有詞庫 %s，只做通用檢查。執行 `python tools/safety_gate.py init` 建立。' % TERMS_FILE)
        if ds_note:
            print('提醒：' + ds_note)
        if findings:
            print('安全閘門未通過：%d 處' % len(findings))
            for p, ln, kind, s in findings[:200]:
                print('  %s:%s  [%s]  %s' % (p, ln or '-', kind, s))
            print('處理方式：移除或改成代稱；確定是誤判就把樣式加到 %s。' % ALLOW_FILE)
        else:
            print('安全閘門通過：檢查 %d 個檔案。%s' % (len(items), ds_note))
    return findings


def cmd_scan(args):
    root = repo_root()
    return 1 if scan_items(collect(args, root), root) else 0


def cmd_sanitize(args):
    root = repo_root()
    amap = json.load(open(args.map, encoding='utf-8-sig'))  # [[正規表示式, 取代字串], …] 依序套用
    if os.path.exists(args.dst) and os.listdir(args.dst):
        print('目的資料夾不是空的：' + args.dst); return 2
    out = []
    for d, dirs, files in os.walk(args.src):
        dirs[:] = [x for x in dirs if x not in ('.git', '__pycache__')]
        for f in files:
            sp = os.path.join(d, f)
            rel = os.path.relpath(sp, args.src)
            data = open(sp, 'rb').read()
            if os.path.splitext(f)[1].lower() in TEXT_EXT:
                bom = data.startswith(b'\xef\xbb\xbf')
                text = data.decode('utf-8-sig')
                for pat, rep in amap:
                    text = re.sub(pat, rep, text)
                data = (b'\xef\xbb\xbf' if bom else b'') + text.encode('utf-8')
            out.append((rel.replace('\\', '/'), data))
    if scan_items(out, root):
        print('去識別化後仍有發現，未輸出任何檔案。請補充對照表後重試。'); return 1
    for rel, data in out:
        dp = os.path.join(args.dst, rel)
        os.makedirs(os.path.dirname(dp), exist_ok=True)
        open(dp, 'wb').write(data)
    print('已輸出 %d 個檔案到 %s' % (len(out), args.dst)); return 0


HOOK = '''#!/bin/sh
# 由 tools/safety_gate.py install-hook 產生
python tools/safety_gate.py scan %s || {
  echo "已中止：安全閘門未通過。"; exit 1; }
'''


def cmd_install(args):
    root = repo_root()
    hooks = os.path.join(root, '.git', 'hooks')
    if not os.path.isdir(hooks):
        print('這裡不是 git 工作目錄'); return 2
    for name, mode in (('pre-commit', '--staged'), ('pre-push', '--tracked')):
        p = os.path.join(hooks, name)
        open(p, 'w', encoding='utf-8', newline='\n').write(HOOK % mode)
        try:
            os.chmod(p, 0o755)
        except OSError:
            pass
        print('已安裝 ' + p)
    return 0


def cmd_init(args):
    p = os.path.join(repo_root(), TERMS_FILE)
    if os.path.exists(p):
        print('已存在：' + p); return 0
    open(p, 'w', encoding='utf-8').write(
        '# 私有詞庫：每行一個正規表示式，命中就擋下。本檔不進版控。\n'
        '# 建議列入：公司與部門名稱、專案代號、案號樣式、同事與客戶姓名、內部網域、工號樣式。\n'
        '# 範例（請刪除並換成你的）：\n'
        '# (?i)acme\n# 王小明\n# (?i)proj-?x\\d+\n')
    print('已建立：' + p + '（請填入你的詞彙）'); return 0


def main():
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    ap = argparse.ArgumentParser(description='提交與推送前的去敏安全閘門')
    sub = ap.add_subparsers(dest='cmd')
    s = sub.add_parser('scan'); s.add_argument('--staged', action='store_true'); s.add_argument('--tracked', action='store_true'); s.add_argument('paths', nargs='*')
    z = sub.add_parser('sanitize'); z.add_argument('src'); z.add_argument('dst'); z.add_argument('--map', required=True)
    sub.add_parser('install-hook'); sub.add_parser('init')
    a = ap.parse_args()
    fn = {'scan': cmd_scan, 'sanitize': cmd_sanitize, 'install-hook': cmd_install, 'init': cmd_init}.get(a.cmd)
    if not fn:
        ap.print_help(); sys.exit(2)
    sys.exit(fn(a))


if __name__ == '__main__':
    main()
