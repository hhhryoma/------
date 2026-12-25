import zipfile,glob,random,re,os,sys
srcdir,dst=sys.argv[1]+'/',sys.argv[2]+'/'; os.makedirs(dst,exist_ok=True)
random.seed(7); src=sorted(glob.glob(srcdir+'*.xls[xm]'))
def rich(f):
    try: z=zipfile.ZipFile(f); t=b''.join(z.read(x) for x in z.namelist() if x.endswith('.xml'))
    except Exception: return -1
    if 'xl/styles.xml' not in z.namelist(): return -1
    return sum(k in t for k in (b'dataValidation ',b'cfRule',b'extLst',b'cm="',b'indexed="',b'phoneticPr',b'xfComplement',b'dxfId',b'hyperlink ',b'textlink',b'legacyDrawing',b'definedName '))
fs=sorted([f for f in src if rich(f)>=0],key=rich,reverse=True)[:24]
hexs=lambda:'%06X'%random.randrange(1<<24)
n=0
for f in fs:
    for v in range(2):
        z=zipfile.ZipFile(f); n+=1; o=zipfile.ZipFile(dst+'m%02d_%s'%(n,os.path.basename(f)[4:]),'w',zipfile.ZIP_DEFLATED)
        m=random.randrange(16)
        for i in z.namelist():
            b=z.read(i)
            if i.startswith('xl/theme/') and m&1:
                t=b.decode('utf-8-sig'); a,c=t.split('</a:clrScheme>',1) if '</a:clrScheme>' in t else (t,None)
                if c is not None:
                    a=re.sub(r'(srgbClr val=")[0-9A-Fa-f]{6}',lambda q:q[1]+(hexs() if random.random()<.6 else q[0][-6:]),a); t=a+'</a:clrScheme>'+c
                if m&2: t=re.sub(r'(<a:latin typeface=")[^"]*',lambda q:q[1]+'Font%d'%random.randrange(4),t)
                b=t.encode()
            if i=='xl/styles.xml':
                t=b.decode('utf-8-sig')
                if m&4: t=re.sub(r'<color rgb="[0-9A-F]{8}"/>',lambda q:random.choice([q[0],'<color theme="%d"/>'%random.randrange(10),'<color indexed="%d"/>'%random.randrange(64),'<color theme="4" tint="0.4"/>']),t)
                if m&2: t=re.sub(r'(<font>(?:(?!</font>).)*?)(</font>)',lambda q:q[1]+(random.choice(['','<scheme val="minor"/>','<scheme val="major"/>']) if 'scheme' not in q[1] else '')+q[2],t)
                if m&8:
                    pal='<colors><indexedColors>'+''.join('<rgbColor rgb="00%s"/>'%(hexs() if random.random()<.3 else '000000') for _ in range(64))+'</indexedColors></colors>'
                    t=re.sub(r'<colors>.*?</colors>',pal,t) if '<colors>' in t else re.sub(r'(<tableStyles[^>]*?/>|</tableStyles>|</dxfs>|<dxfs[^>]*/>)(?!.*(?:<tableStyles[^>]*?/>|</tableStyles>))',lambda q:q[1]+pal,t,count=1)
                # xf の並びを入れ替え、番号が食い違うようにする
                if random.random()<.5:
                    s=re.search(r'(<fills[^>]*>)(.*?)(</fills>)',t,re.S)
                    if s: t=t[:s.end(2)]+'<fill><patternFill patternType="solid"><fgColor theme="5"/><bgColor indexed="64"/></patternFill></fill>'+t[s.end(2):]
                    t=re.sub(r'(<xf [^>]*fillId=")0(")',lambda q:q[1]+(str(random.choice([0,len(re.findall('<fill>',t))-1])))+q[2],t)
                if random.random()<.3: t=re.sub(r'(<xf (?:(?!/>|>).)*)/>',lambda q:q[0] if random.random()<.8 else q[1]+'><extLst><ext uri="{x}"><q xmlns="urn:x"/></ext></extLst></xf>',t)
                b=t.encode()
            o.writestr(i,b)
        o.close()
print(n)
import xml.dom.minidom
for f in glob.glob(dst+'*'):
    z=zipfile.ZipFile(f); xml.dom.minidom.parseString(z.read('xl/styles.xml'))
