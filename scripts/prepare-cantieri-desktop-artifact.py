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
    archived={n: z.read(n) for n in seen}
print('VERIFIED_DESKTOP_ARTIFACT_OK',digest,len(seen))

# ---- Desktop presentation overlay (applied to the unpacked verified artifact) ----
# Only adds two new public files, restores one original image missing from the
# archive and inserts three tags into index.html. Every other archived file stays
# byte-identical; the protected script order is checked after injection.
REV='20261213-dc1'
overlay_dir=root/'desktop-package/overlay'
OVERLAY={
    'varga-desktop-console.css':'d42f484465833efc7e5527c56db168601dcdb167fcc4e5ff95fd8156c1ca82b1',
    'varga-desktop-console.js':'30832dbb9cc00c395edcbabf8db5c7d7b35118b0ffaf6e95083fc1ae0191070d',
}
# Original image referenced by app.js (empty squads state) and present in the
# original source b5a69aff73a0f143cd3eb05a051d2786eb66cb59, but not in the archive.
MISSING_ORIGINAL_ASSETS={
    'assets/trattore-oggi-non-si-lavora.webp':'1586ad8713fe0255730a56fc63a8f398f502059c39c863221fb2a6ca606bedf3',
}
sha=lambda b: hashlib.sha256(b).hexdigest()
for name,want in OVERLAY.items():
    assert sha((overlay_dir/name).read_bytes())==want, 'Overlay checksum mismatch: '+name
for name,want in MISSING_ORIGINAL_ASSETS.items():
    assert name not in archived, 'Asset already in archive: '+name
    assert sha((root/name).read_bytes())==want, 'Original asset checksum mismatch: '+name
    assert ('src="'+name+'"').encode() in archived['app.js'], 'Asset not referenced by original runtime: '+name

html=archived['index.html'].decode('utf-8')
assert html.count('</head>')==1 and html.count('</body>')==1 and 'varga-desktop-console' not in html
head_tags=('<meta name="varga-desktop-presentation" content="'+REV+'">\n'
    '<link rel="stylesheet" id="varga-desktop-console-css" href="varga-desktop-console.css?v='+REV+'" '
    'media="(min-width: 1024px) and (hover: hover) and (pointer: fine)">\n')
body_tags=('<!-- varga-desktop-console '+REV+' -->\n'
    '<script src="varga-desktop-console.js?v='+REV+'" defer></script>\n')
html=html.replace('</head>',head_tags+'</head>',1).replace('</body>',body_tags+'</body>',1)

import re
def script_pos(name):
    hits=[m for m in re.finditer(r'<script\b([^>]*)>\s*</script>',html) if re.search(r'src=["\']\.?/?'+re.escape(name)+r'(\?|["\'])',m.group(1))]
    assert len(hits)==1 and not re.search(r'\b(async|defer)\b|type=["\']module',hits[0].group(1)), 'Protected script altered: '+name
    return hits[0].start()
assert script_pos('native-android-runtime.js')<script_pos('app.js')<script_pos('fatto-button-immediate.js'), 'Protected script order altered'
assert html.replace(head_tags,'',1).replace(body_tags,'',1).encode('utf-8')==archived['index.html'], 'Unexpected index.html change'

if not verify_only:
    (out/'index.html').write_bytes(html.encode('utf-8'))
    for name in OVERLAY: shutil.copyfile(overlay_dir/name, out/name)
    for name in MISSING_ORIGINAL_ASSETS:
        (out/name).parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(root/name, out/name)
    for name,data in archived.items():
        if name!='index.html':
            assert (out/name).read_bytes()==data, 'Archived file changed: '+name
    expected=set(archived)|set(OVERLAY)|set(MISSING_ORIGINAL_ASSETS)
    present={p.relative_to(out).as_posix() for p in out.rglob('*') if p.is_file()}
    assert present==expected, 'Unexpected publish set'
print('DESKTOP_PRESENTATION_OVERLAY_OK',REV,len(OVERLAY),'overlay files',len(MISSING_ORIGINAL_ASSETS),'restored original asset')
