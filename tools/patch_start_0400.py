"""Change exactly the applied and field-work preset start times in the v3.3 package."""
from pathlib import Path
import sys, zipfile, re, hashlib

src,dst=map(Path,sys.argv[1:])
old_digest="aa6323741eba7a1335438c8f3382321c6f5ddc6b4cdb03b3c0cae2a644a477f0"
assert hashlib.sha256(src.read_bytes()).hexdigest()==old_digest, "Unexpected starting release"
part="xl/worksheets/sheet1.xml"
with zipfile.ZipFile(src) as z, zipfile.ZipFile(dst,"w") as out:
    for item in z.infolist():
        data=z.read(item.filename)
        if item.filename==part:
            original=data
            for coord,style in (("B4","7"),("F5","23")):
                old=f'<c r="{coord}" s="{style}"><v>0.25</v></c>'.encode()
                new=old.replace(b">0.25<",b">0.16666666666666666<")
                assert data.count(old)==1,(coord,"old value not unique")
                data=data.replace(old,new)
            assert data.count(b'<c r="G5" s="23"><v>0.25</v></c>')==1
        out.writestr(item,data)
with zipfile.ZipFile(src) as z, zipfile.ZipFile(dst) as out:
    assert out.testzip() is None
    assert z.namelist()==out.namelist()
    assert [n for n in z.namelist() if z.read(n)!=out.read(n)]==[part]
    restored=out.read(part)
    for coord,style in (("B4","7"),("F5","23")):
        new=f'<c r="{coord}" s="{style}"><v>0.16666666666666666</v></c>'.encode()
        assert restored.count(new)==1
        restored=restored.replace(new,new.replace(b">0.16666666666666666<",b">0.25<"))
    assert restored==z.read(part)
    assert hashlib.sha256(out.read("xl/vbaProject.bin")).hexdigest()=="3eb08f3ee076ff1e28594bdeb2ede3a703262e1a07fc6448beffc7412880afbb"
print("EXACT_TWO_CELL_CHANGE",hashlib.sha256(dst.read_bytes()).hexdigest(),dst.stat().st_size)
