import os
W=os.environ.get('REVAI_WORK','.')
import olefile, struct, ovba, os
o=olefile.OleFileIO(os.environ['REVAI_WORK']+'/wb/xl/vbaProject.bin')
d=ovba.decompress(o.openstream('VBA/dir').read())
recs=ovba.parse_dir(d)
os.makedirs(W+'/src',exist_ok=True)
mods=[];cur=None
for rid,p in recs:
    if rid==0x1a: cur={'stream':p.decode('latin1')}
    if rid==0x31: cur['off']=struct.unpack('<I',p)[0]
    if rid in (0x21,0x22): cur['type']=rid
    if rid==0x2b: mods.append(cur)
for m in mods:
    raw=o.openstream('VBA/'+m['stream']).read()
    src=ovba.decompress(raw[m['off']:])
    open(W+'/src/'+m['stream']+'.txt','wb').write(src)
    print(m, len(src))
print(o.openstream('PROJECT').read().decode('latin1'))
