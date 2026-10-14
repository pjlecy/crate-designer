import struct, olefile
def decompress(d):
    from oletools.olevba import decompress_stream
    return bytes(decompress_stream(bytearray(d)))
def compress(data):
    # valid MS-OVBA container using literal-only tokens
    out = bytearray(b'\x01')
    for c in range(0, len(data), 4096):
        chunk = data[c:c+4096]
        body = bytearray()
        for t in range(0, len(chunk), 8):
            body.append(0); body += chunk[t:t+8]
        size = len(body) + 2
        hdr = (size - 3) | (0b011 << 12) | (1 << 15)
        out += struct.pack('<H', hdr) + body
    return bytes(out)
def parse_dir(d):
    recs=[];i=0
    while i < len(d):
        rid, sz = struct.unpack_from('<HI', d, i)
        if rid == 0x0009: sz = 6
        recs.append([rid, d[i+6:i+6+sz]]); i += 6+sz
    return recs
def build_dir(recs):
    out=bytearray()
    for rid,p in recs:
        sz = 4 if rid==0x0009 else len(p)
        out += struct.pack('<HI', rid, sz) + p
    return bytes(out)

def _bits(pos):
    # pos = decompressed position within chunk (>=1)
    bc = max((pos-1).bit_length(), 4)
    return 16-bc  # length bits
def compress(data):
    out = bytearray(b'\x01')
    for c in range(0, len(data), 4096):
        ch = data[c:c+4096]
        body = bytearray(); i = 0; n = len(ch)
        heads = {}
        def add(p):
            if p+3 <= n: heads.setdefault(ch[p:p+3], []).append(p)
        while i < n:
            flag = 0; toks = bytearray(); fpos = len(body); body.append(0)
            for b in range(8):
                if i >= n: break
                best_len = 0; best_off = 0
                if i > 0:
                    lbits = _bits(i); maxlen = (1 << lbits) + 2
                    for p in reversed(heads.get(ch[i:i+3], [])[-64:]):
                        L = 0
                        while i+L < n and L < maxlen and ch[p+L] == ch[i+L]: L += 1
                        if L > best_len: best_len, best_off = L, i-p
                        if L == maxlen: break
                if best_len >= 3:
                    lbits = _bits(i)
                    tok = ((best_off-1) << lbits) | (best_len-3)
                    toks += struct.pack('<H', tok); flag |= (1 << b)
                    for k in range(best_len): add(i+k)
                    i += best_len
                else:
                    toks.append(ch[i]); add(i); i += 1
            body[fpos] = flag; body += toks
        if len(body) > 4096:
            raise ValueError('incompressible chunk')
        size = len(body) + 2
        out += struct.pack('<H', (size-3) | (0b011 << 12) | (1 << 15)) + body
    return bytes(out)
