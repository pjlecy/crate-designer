import struct
ENDOFCHAIN=0xFFFFFFFE; FREESECT=0xFFFFFFFF; FATSECT=0xFFFFFFFD; NOSTREAM=0xFFFFFFFF
def write_cfb(path, tree):
    """tree: dict name -> bytes (stream) or dict (storage). Root is the tree."""
    entries=[]  # dicts: name,type,children,data
    def add(name, node):
        e={'name':name}
        entries.append(e); idx=len(entries)-1
        if isinstance(node, dict):
            e['type']=1; e['kids']=[add(k,v) for k,v in node.items()]
        else:
            e['type']=2; e['data']=node
        return idx
    root={'name':'Root Entry','type':5}; entries.append(root)
    root['kids']=[add(k,v) for k,v in tree.items()]
    # mini stream
    mini=bytearray(); minifat=[]
    for e in entries:
        if e['type']==2 and len(e['data'])<4096:
            n=(len(e['data'])+63)//64
            if n==0: e['start']=ENDOFCHAIN; continue
            s=len(minifat); e['start']=s
            minifat += [s+i+1 for i in range(n-1)]+[ENDOFCHAIN]
            mini += e['data'] + b'\0'*(n*64-len(e['data']))
    root['data']=bytes(mini)
    sectors=[]; fat=[]
    def alloc(data):
        n=(len(data)+511)//512
        if n==0: return ENDOFCHAIN
        s=len(sectors)
        for i in range(n): sectors.append(data[i*512:(i+1)*512].ljust(512,b'\0'))
        fat.extend([s+i+1 for i in range(n-1)]+[ENDOFCHAIN]); return s
    for e in entries:
        if e['type']==2 and len(e['data'])>=4096: e['start']=alloc(e['data'])
    root['start']=alloc(root['data']) if mini else ENDOFCHAIN
    mfb=struct.pack('<%dI'%len(minifat),*minifat)
    mf_start=alloc(mfb) if minifat else ENDOFCHAIN; mf_n=(len(mfb)+511)//512
    # red-black tree: use simple balanced BST, all black
    def cmpkey(n): return (len(n), n.upper())
    for e in entries: e['l']=e['r']=e['c']=NOSTREAM
    def build(ids):
        if not ids: return NOSTREAM
        ids=sorted(ids,key=lambda i:cmpkey(entries[i]['name'])); m=len(ids)//2
        entries[ids[m]]['l']=build(ids[:m]); entries[ids[m]]['r']=build(ids[m+1:]); return ids[m]
    for e in entries:
        if e['type'] in (1,5): e['c']=build(e['kids'])
    d=bytearray()
    for e in entries:
        nm=e['name'].encode('utf-16-le')+b'\0\0'
        size=len(e.get('data',b'')) if e['type']!=1 else 0
        start=e.get('start',0) if e['type']!=1 else 0
        if e['type']==2 and size==0: start=ENDOFCHAIN
        d+=nm.ljust(64,b'\0')+struct.pack('<HBBIII',len(nm),e['type'],1,e['l'],e['r'],e['c'])+b'\0'*16+struct.pack('<I',0)+b'\0'*16+struct.pack('<IQ',start,size)
    while len(d)%512: d+=(b'\0'*64+struct.pack('<HBBIII',0,0,0,NOSTREAM,NOSTREAM,NOSTREAM)+b'\0'*52)
    dir_start=alloc(bytes(d))
    # FAT sectors
    nfat=1
    while True:
        total=len(sectors)+nfat
        if (total+127)//128<=nfat: break
        nfat+=1
    assert nfat<=109
    fat_start=len(sectors)
    fat += [FATSECT]*nfat
    fat += [FREESECT]*(nfat*128-len(fat))
    fb=struct.pack('<%dI'%len(fat),*fat)
    for i in range(nfat): sectors.append(fb[i*512:(i+1)*512])
    difat=[fat_start+i for i in range(nfat)]+[FREESECT]*(109-nfat)
    hdr=bytes.fromhex('D0CF11E0A1B11AE1')+b'\0'*16+struct.pack('<HHHHH',0x3E,3,0xFFFE,9,6)+b'\0'*6
    hdr+=struct.pack('<IIIIIIIII',0,nfat,dir_start,0,4096,mf_start,mf_n,ENDOFCHAIN,0)
    hdr+=struct.pack('<109I',*difat)
    assert len(hdr)==512
    open(path,'wb').write(hdr+b''.join(sectors))
