from pathlib import Path
import sys,json,hashlib,re
root=Path(__file__).resolve().parent.parent
version=(root/'VERSION').read_text().strip()
assert re.fullmatch(r'(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)',version)
v=tuple(map(int,version.split('.')))+(0,)
assert max(v)<=65535
if sys.argv[1]=='resource':
    (root/'build').mkdir(exist_ok=True)
    strings={'ProductName':'md-to-excel-design-doc','FileDescription':'设计文档转换器','FileVersion':version,'ProductVersion':version,'OriginalFilename':'MD-to-Excel.exe'}
    entries=','.join(f'StringStruct({k!r},{val!r})' for k,val in strings.items())
    text=f"VSVersionInfo(ffi=FixedFileInfo(filevers={v},prodvers={v},mask=63,flags=0,OS=262148,fileType=1,subtype=0,date=(0,0)),kids=[StringFileInfo([StringTable('040904B0',[{entries}])]),VarFileInfo([VarStruct('Translation',[1033,1200])])])"
    (root/'build/version.txt').write_text(text,encoding='utf-8')
else:
    asset=root/'MD-to-Excel.exe'
    m=dict(product='md-to-excel-design-doc',version=version,asset=asset.name,sha256=hashlib.sha256(asset.read_bytes()).hexdigest(),notes=(root/'release-notes.txt').read_text(encoding='utf-8').strip())
    (root/'release.json').write_text(json.dumps(m,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    from zipfile import ZipFile, ZIP_STORED
    import tempfile, os
    dist=root/"dist"
    dist.mkdir(exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=dist,delete=False) as f:
        temp=Path(f.name)
    try:
        with ZipFile(temp,"w",compression=ZIP_STORED) as archive:
            for name in ("MD-to-Excel.exe","mdxlsx.exe","release.json","README.md","THIRD-PARTY-NOTICES.txt"):
                archive.write(root/name,name)
        os.replace(temp,dist/f"md-to-excel-{version}-windows-x64.zip")
    finally:
        temp.unlink(missing_ok=True)
