r"""read_edge_state.py 找不到時（mailstate 已被壓進 .ldb）改用這支：python -I tools\read_edge_ldb.py <複本\xxxxxx.ldb> <輸出.json>。內建 snappy 解壓，唯讀。"""
import sys, struct, json, datetime
src, out = sys.argv[1], sys.argv[2]
d = open(src, 'rb').read()
def varint(b, i):
    r = s = 0
    while True:
        c = b[i]; i += 1; r |= (c & 0x7f) << s; s += 7
        if c < 0x80: return r, i
def unsnappy(b):
    n, i = varint(b, 0); o = bytearray()
    while i < len(b):
        t = b[i]; i += 1; k = t & 3
        if k == 0:
            l = t >> 2
            if l >= 60:
                nb = l - 59; l = int.from_bytes(b[i:i+nb], 'little'); i += nb
            l += 1; o += b[i:i+l]; i += l; continue
        if k == 1: l = ((t >> 2) & 7) + 4; off = ((t >> 5) << 8) | b[i]; i += 1
        elif k == 2: l = (t >> 2) + 1; off = int.from_bytes(b[i:i+2], 'little'); i += 2
        else: l = (t >> 2) + 1; off = int.from_bytes(b[i:i+4], 'little'); i += 4
        for _ in range(l): o.append(o[-off])
    return bytes(o)
# footer: last 48 bytes; metaindex handle, index handle
f = d[-48:]; _, p = varint(f, 0); _, p = varint(f, p); io, p = varint(f, p); isz, p = varint(f, p)
def block(off, sz):
    raw = d[off:off+sz]; t = d[off+sz]
    return unsnappy(raw) if t == 1 else raw
def entries(b):
    nr = struct.unpack_from('<I', b, len(b)-4)[0]; end = len(b) - 4 - 4*nr; i = 0; key = b''
    while i < end:
        sh, i = varint(b, i); ns, i = varint(b, i); vl, i = varint(b, i)
        key = key[:sh] + b[i:i+ns]; i += ns; v = b[i:i+vl]; i += vl
        yield key, v
found = []
for k, h in entries(block(io, isz)):
    bo, q = varint(h, 0); bs, q = varint(h, q)
    for key, v in entries(block(bo, bs)):
        if b'mailstate' in key:
            seq = struct.unpack_from('<Q', key, len(key)-8)[0] >> 8; typ = key[-8]
            found.append((seq, typ, v))
seq, typ, v = max(found)
print('versions', len(found), 'seq', seq, 'type', typ)
val = v[1:].decode('utf-16-le') if v[0] == 0 else v[1:].decode('latin-1')
state = json.loads(val)
items = {k: x for k, x in state.items() if x and (x.get('s') or x.get('n') or x.get('kind'))}
json.dump({'exported': datetime.datetime.now().isoformat(), 'page': 'edge-localStorage', 'items': items}, open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
print('items', len(items))
