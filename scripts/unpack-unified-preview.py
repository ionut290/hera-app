#!/usr/bin/env python3
"""Deploy the exact accepted review artifact, to a non-production Netlify context only."""
import hashlib,json,os,shutil,stat,sys,zipfile
from pathlib import Path,PurePosixPath
root=Path(__file__).resolve().parents[1]
archive=root/'unified-portal/accepted-review.zip'
expected='ebe204ddb5e29a0ad05c47b10272b7024d2be2ffb82f06aaa15b4d4747e570d3'
sha=lambda b:hashlib.sha256(b).hexdigest()
assert sha(archive.read_bytes())==expected,'Accepted artifact digest mismatch'
verify=sys.argv[1:]==['--verify-only']
assert verify or len(sys.argv)==1
if not verify:
    assert os.environ.get('SITE_ID')=='59d9b011-c2fb-49ff-8e19-c39465856a1f','Unexpected Netlify site'
    assert os.environ.get('CONTEXT') in ('deploy-preview','branch-deploy'),'No production deploy'
with zipfile.ZipFile(archive) as z:
    names=set()
    for i in z.infolist():
        p=PurePosixPath(i.filename)
        assert not p.is_absolute() and '..' not in p.parts and '\\' not in i.filename and not any(x.startswith('.') for x in p.parts),'Unsafe archive path'
        assert not stat.S_ISLNK(i.external_attr>>16),'Symlink'
        if i.is_dir(): continue
        assert p.as_posix() not in names,'Duplicate'
        names.add(p.as_posix())
    manifest_path='unified-review-manifest.json'
    assert manifest_path in names,'Missing review manifest'
    m=json.loads(z.read(manifest_path))
    assert m['cantieri_source']=='5de4105e2e6ea17eed024dda9aaa2a61665597e9'
    assert m['gestionale_source']=='783c3bf896c3491e12ebbe809e17f0fe5e71a044'
    assert m['archive_sha256']=='467ac1f0d40f00c563aeb859a5f11c5a585e3ba877b9565e4131e623ba09fc73'
    files=m['files']
    assert len(files)==361 and names=={manifest_path}|{'unified-review/'+p for p in files},'Unexpected archive contents'
    for name,digest in files.items():
        assert sha(z.read('unified-review/'+name))==digest,name
    for name in ['index.html','gestionale/index.html','gestionale/app-cloud.js','varga-desktop-console.js','varga-desktop-console.css','sw.js','unified-cantieri-navigation.js']:
        assert name in files,name
    assert b'varga-unified-review' in z.read('unified-review/index.html')
    assert b'a.name===\'[DEFAULT]\'' in z.read('unified-review/gestionale/app-cloud.js')
    for name in ['app.js','firebase-config.js','auth-login-fix.js','fatto-button-immediate.js','native-android-runtime.js','approval-access.js']:
        assert z.read('unified-review/'+name)==(root/name).read_bytes(),'Original runtime changed: '+name
    if not verify:
        out=root/'www'
        if out.exists(): shutil.rmtree(out)
        out.mkdir()
        for name in files:
            p=out/name;p.parent.mkdir(parents=True,exist_ok=True)
            p.write_bytes(z.read('unified-review/'+name))
        assert {p.relative_to(out).as_posix() for p in out.rglob('*') if p.is_file()}==set(files)
print('UNIFIED_ACCEPTED_PACKAGE_OK',expected,len(files))
