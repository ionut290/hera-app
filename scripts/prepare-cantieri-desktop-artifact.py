import hashlib, os, shutil, stat, sys, zipfile
from pathlib import Path, PurePosixPath
root=Path(__file__).resolve().parents[1]
archive=root/'desktop-package/verified-public.zip'
digest='467ac1f0d40f00c563aeb859a5f11c5a585e3ba877b9565e4131e623ba09fc73'
assert hashlib.sha256(archive.read_bytes()).hexdigest()==digest, 'Incorrect artifact digest'
verify_only=sys.argv[1:]==['--verify-only']
if not verify_only:
    assert os.environ.get('SITE_ID')=='59d9b011-c2fb-49ff-8e19-c39465856a1f', 'Incorrect Netlify site'
    assert os.environ.get('CONTEXT') in ('deploy-preview','branch-deploy'), 'Production builds forbidden on this branch'
allowed={'.js','.css','.html','.webmanifest','.png','.jpg','.jpeg','.webp','.svg','.gif','.ico','.woff','.woff2','.ttf','.avif'}
out=root/'www'
with zipfile.ZipFile(archive) as z:
    seen=set()
    for i in z.infolist():
        p=PurePosixPath(i.filename)
        assert not p.is_absolute() and '..' not in p.parts and '\\' not in i.filename and not any(x.startswith('.') for x in p.parts), 'Unsafe ZIP path'
        assert not stat.S_ISLNK(i.external_attr>>16), 'Symlink not allowed'
        if i.is_dir():
            assert p.parts[0] in ('icons','piano-neve'), 'Unexpected directory'
            continue
        assert p.suffix.lower() in allowed or p.as_posix()=='piano-neve/vendor/leaflet-rotate-LICENSE.txt', 'Unexpected file'
        assert len(p.parts)==1 or p.parts[0] in ('icons','piano-neve'), 'Unexpected public folder'
        assert p.as_posix() not in seen, 'Duplicate file'
        seen.add(p.as_posix())
    for name in ['index.html','app.js','firebase-config.js','auth-login-fix.js','fatto-button-immediate.js','native-android-runtime.js','approval-access.js','sw.js','piano-neve/index.html']:
        assert name in seen, 'Missing original asset '+name
    for name in ['app.js','firebase-config.js','auth-login-fix.js','fatto-button-immediate.js','native-android-runtime.js','approval-access.js']:
        assert z.read(name)==(root/name).read_bytes(), 'Original runtime differs: '+name
    assert b'id="varga-desktop-original"' in z.read('index.html')
    assert b'projectId: "hera-app-6cd2b"' in z.read('firebase-config.js')
    assert not (seen & {'firebase.json','package.json','package-lock.json','netlify.toml','firestore.rules','storage.rules'})
    if not verify_only:
        if out.exists(): shutil.rmtree(out)
        out.mkdir()
        z.extractall(out)
print('VERIFIED_DESKTOP_ARTIFACT_OK',digest,len(seen))
