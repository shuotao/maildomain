r"""從 Edge localStorage（LevelDB .log 複本）讀出閱讀頁的 mailstate 最新值，輸出成「匯出狀態」同格式，再交給 Import-Status.ps1。唯讀。
用法：先把 %LOCALAPPDATA%\Microsoft\Edge\User Data\Profile 7\Local Storage\leveldb 複製到暫存資料夾，再執行 python -I tools\read_edge_state.py <複本資料夾> <輸出.json>
"""
import sys, struct, json, os, datetime

src_dir, out = sys.argv[1], sys.argv[2]

def varint(b, i):
    r = s = 0
    while True:
        c = b[i]; i += 1
        r |= (c & 0x7f) << s; s += 7
        if c < 0x80: return r, i

def log_records(data):
    i, buf = 0, b''
    while i + 7 <= len(data):
        blk_left = 32768 - (i % 32768)
        if blk_left < 7: i += blk_left; continue
        ln, typ = struct.unpack_from('<HB', data, i + 4)
        payload = data[i + 7:i + 7 + ln]; i += 7 + ln
        if typ == 1: yield payload
        elif typ == 2: buf = payload
        elif typ == 3: buf += payload
        elif typ == 4: buf += payload; yield buf; buf = b''
        elif typ == 0: break

def decode_val(v):
    if not v: return ''
    if v[0] == 0: return v[1:].decode('utf-16-le')
    return v[1:].decode('latin-1')

found = []
for fn in sorted(os.listdir(src_dir)):
    if not fn.endswith('.log'): continue
    for rec in log_records(open(os.path.join(src_dir, fn), 'rb').read()):
        if len(rec) < 12: continue
        seq = struct.unpack_from('<Q', rec, 0)[0]; i = 12
        try:
            while i < len(rec):
                tag = rec[i]; i += 1
                kl, i = varint(rec, i); key = rec[i:i + kl]; i += kl
                val = None
                if tag == 1:
                    vl, i = varint(rec, i); val = rec[i:i + vl]; i += vl
                if b'mailstate' in key:
                    found.append((seq, key, val))
                seq += 1
        except IndexError:
            pass

if not found:
    print('no mailstate in .log'); sys.exit(1)
seq, key, val = max(found, key=lambda x: x[0])
print('key:', key, 'seq:', seq, 'versions:', len(found))
state = json.loads(decode_val(val))
items = {k: v for k, v in state.items() if v and (v.get('s') or v.get('n') or v.get('kind'))}
json.dump({'exported': datetime.datetime.now().isoformat(), 'page': 'edge-localStorage', 'items': items},
          open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
print('items:', len(items))
