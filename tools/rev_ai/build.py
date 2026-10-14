import os
W=os.environ.get('REVAI_WORK','.')
import olefile, struct, ovba, cfb, sys
src=os.environ['REVAI_WORK']+'/wb/xl/vbaProject.bin'
o=olefile.OleFileIO(src)
recs=ovba.parse_dir(ovba.decompress(o.openstream('VBA/dir').read()))
# new module records cloned from SWExport block
out=[]; i=0; blk=None; cur=[]
for rid,p in recs:
    if rid==0x0F: p=struct.pack('<H',struct.unpack('<H',p)[0]+1)
    if rid==0x31: p=struct.pack('<I',0)
    if rid==0x19: cur=[]
    cur.append([rid,p])
    if rid==0x2B and cur[0][1]==b'SWExport': blk=[list(x) for x in cur]
    if rid==0x10:
        nb=[]
        for r,q in blk:
            if r in (0x19,0x1A): q=b'SWWeldment'
            if r in (0x47,0x32): q='SWWeldment'.encode('utf-16-le')
            nb.append([r,q])
        out.extend(nb)
    out.append([rid,p])
dirb=ovba.build_dir(out)
mods={}
for rid,p in out:
    if rid==0x1A: mods[p.decode('latin1')]=None
for m in mods:
    if m=='SWWeldment': s=open(W+'/src_new_SWWeldment.txt','rb').read()
    elif m=='UIHelpers': s=open(W+'/src_new_UIHelpers.txt','rb').read()
    else: s=open(W+'/src/%s.txt'%m,'rb').read()
    mods[m]=ovba.compress(s)
proj=o.openstream('PROJECT').read().decode('latin1')
proj=proj.replace('Module=CrateOptions\r\n','Module=CrateOptions\r\nModule=SWWeldment\r\n',1)
proj=proj.replace('CrateOptions=234, 234, 1822, 911, \r\n','CrateOptions=234, 234, 1822, 911, \r\nSWWeldment=260, 260, 1848, 937, \r\n',1)
assert proj.count('SWWeldment')==2
wm=o.openstream('PROJECTwm').read()
assert wm.endswith(b'\0\0')
wm=wm[:-2]+b'SWWeldment\0'+'SWWeldment'.encode('utf-16-le')+b'\0\0'+b'\0\0'
vba={'dir':ovba.compress(dirb),'_VBA_PROJECT':b'\xCC\x61\xFF\xFF\x00\x00\x00'}
vba.update(mods)
cfb.write_cfb(sys.argv[1],{'PROJECT':proj.encode('latin1'),'PROJECTwm':wm,'VBA':vba})
print('built')
