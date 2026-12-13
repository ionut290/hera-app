#!/usr/bin/env python3
"""Build a review-only unified desktop portal from the two pinned original apps.
No deployment, migration, credentials, or remote writes. Netlify production guard stays active.
"""
import hashlib, json, os, re, runpy, shutil, subprocess, sys
from pathlib import Path
from urllib.parse import urlsplit
ROOT=Path(__file__).resolve().parents[1]
G=Path(sys.argv[1]).resolve()
OUT=ROOT/'unified-review'
assert subprocess.check_output(['git','-C',str(G),'rev-parse','HEAD'],text=True).strip()=='783c3bf896c3491e12ebbe809e17f0fe5e71a044'
assert os.environ.get('GITHUB_ACTIONS')=='true' and os.environ.get('GITHUB_REPOSITORY')=='ionut290/hera-app' and os.environ.get('GITHUB_REF')=='refs/heads/varga-gestionale-unificato', 'Review CI only'
# Execute the accepted archive/overlay validation without entering the deployment path.
sys.argv=[str(ROOT/'scripts/prepare-cantieri-desktop-artifact.py'),'--verify-only']
v=runpy.run_path(sys.argv[0])
assert v['REV']=='20261213-dc1'
assert v['digest']=='467ac1f0d40f00c563aeb859a5f11c5a585e3ba877b9565e4131e623ba09fc73'
if OUT.exists(): shutil.rmtree(OUT)
OUT.mkdir()
for name, data in v['archived'].items():
    p=OUT/name
    p.parent.mkdir(parents=True,exist_ok=True)
    p.write_bytes(data)
(OUT/'index.html').write_bytes(v['html'].encode())
for name in v['OVERLAY']: shutil.copyfile(v['overlay_dir']/name,OUT/name)
for name in v['MISSING_ORIGINAL_ASSETS']:
    p=OUT/name; p.parent.mkdir(parents=True,exist_ok=True); shutil.copyfile(ROOT/name,p)
# Preserve the original apps in separate page contexts; no mixed globals or duplicated SDKs.
dest=OUT/'gestionale'
dest.mkdir()
def copy(rel):
    src=G/rel
    assert src.is_file() and not src.is_symlink() and src.resolve().is_relative_to(G),rel
    target=dest/rel; target.parent.mkdir(parents=True,exist_ok=True); shutil.copyfile(src,target)
paths=subprocess.check_output(['git','-C',str(G),'ls-files','-z']).decode().split('\0')
for rel in paths:
    if re.fullmatch(r'[\w.-]+\.(js|css|html)',rel) or re.fullmatch(r'assets/[\w.-]+\.(js|png|jpg|webp|svg|b64)',rel) or rel in ('vendor/exceljs.min.js','vendor/LICENSE','oracle/browser-export.js'):
        copy(rel)
# Check local HTML and dynamic script references. Never copy backend/admin tooling.
gindex=(dest/'index.html').read_text()
gapp=(dest/'app.js').read_text()
for rel in re.findall(r"""(?:src|href)=["']([^"']+)["']""",gindex):
    u=urlsplit(rel)
    if not u.scheme and not u.netloc and u.path and not u.path.startswith('#'):
        assert (dest/u.path).is_file(), 'Missing original Gestionale asset: '+rel
for rel in re.findall(r"['\"]([A-Za-z0-9_./-]+\.js)['\"]",gapp):
    assert (dest/rel).is_file(), 'Missing original Gestionale module: '+rel
# Same-origin auth: use the same Firebase default app namespace in the integrated COPY.
# Do not change any original role/approval/login methods, config, or persisted workspace data.
cfg=(OUT/'firebase-config.js').read_text()
cloud=(dest/'app-cloud.js').read_text()
for field in ('apiKey','projectId','authDomain','appId'):
    pat=rf'\b{field}\s*:\s*["\']([^"\']+)["\']'
    a=re.search(pat,cfg); b=re.search(pat,cloud)
    assert a and b and a.group(1)==b.group(1),'Firebase configuration mismatch: '+field
assert re.search(r'projectId\s*:\s*["\']hera-app-6cd2b["\']',cfg)
old="firebase.apps.find(a=>a.name==='vargaGestionale')||firebase.initializeApp(cfg,'vargaGestionale')"
new="firebase.apps.find(a=>a.name==='[DEFAULT]')||firebase.initializeApp(cfg)"
assert cloud.count(old)==1
for p in dest.rglob('*.js'):
    if p.name!='app-cloud.js':
        assert not re.search(r'firebase\.app\s*\(\s*["\']vargaGestionale["\']',p.read_text(errors='replace')), 'Named app dependency: '+str(p.relative_to(dest))
(dest/'app-cloud.js').write_text(cloud.replace(old,new,1))
assert (dest/'app-cloud.js').read_text().replace(new,old,1)==cloud
# Use original menu button and same-window navigation. No custom credentials, tokens or new database operations.
nav=ROOT/'unified-portal/gestionale-navigation.js'
shutil.copyfile(nav,dest/'desktop-varga-navigation.js')
# Version all changed Gestionale assets without changing the app's original VG_BUILD storage logic.
gindex=gindex.replace('desktop-varga-navigation.js?v=20260905-desktop-switch2','desktop-varga-navigation.js?v=unified-review1',1)
assert 'desktop-varga-navigation.js?v=unified-review1' in gindex
(dest/'index.html').write_text(gindex)
# Existing Cantieri desktop brand receives a same-origin administration link only when its own desktop gate is open.
shutil.copyfile(ROOT/'unified-portal/cantieri-navigation.js',OUT/'unified-cantieri-navigation.js')
base=(OUT/'index.html').read_text()
tags='<meta name="varga-unified-review" content="review1">\n<script src="unified-cantieri-navigation.js?v=review1" defer></script>\n'
assert base.count('</body>')==1
(OUT/'index.html').write_text(base.replace('</body>',tags+'</body>',1))
assert (OUT/'index.html').read_text().replace(tags,'',1)==base
# The root Cantieri SW must never handle or cache Gestionale resources (including offline fallback).
# Only this path exclusion is introduced; all existing Cantieri cache/write/notification logic stays intact.
sw=(OUT/'sw.js').read_text()
needle='  && url.origin === self.location.origin\n'
exclusion='  && !/^\\/gestionale(?:\\/|$)/.test(url.pathname)\n'
assert sw.count(needle)==1
(OUT/'sw.js').write_text(sw.replace(needle,needle+exclusion,1))
assert (OUT/'sw.js').read_text().replace(exclusion,'',1)==sw
# Assert protected and all other original Cantieri assets remain exact, including server functions outside public tree.
for name,data in v['archived'].items():
    if name not in ('index.html','sw.js'): assert (OUT/name).read_bytes()==data, name
for name in ('shared-auth-policy.js','cloud-users.js','app-sync.js','cloud-incremental-sync.js','job-management-sync.js','squadre-management-sync.js','app-core.js','app-business.js','app.js'):
    assert (dest/name).read_bytes()==(G/name).read_bytes(),name
for name in ('docs','functions','.github','src-tauri','tests'):
    assert not (dest/name).exists(),name
# Public tree is a private review artifact, not a deployment. Route /gestionale/ is the initial entry.
manifest={'cantieri_source':'5de4105e2e6ea17eed024dda9aaa2a61665597e9','gestionale_source':'783c3bf896c3491e12ebbe809e17f0fe5e71a044','archive_sha256':v['digest'],'entry':'/gestionale/','operations':'/','deployment':'forbidden pending review','files':{str(p.relative_to(OUT)):hashlib.sha256(p.read_bytes()).hexdigest() for p in OUT.rglob('*') if p.is_file()}}
(ROOT/'unified-review-manifest.json').write_text(json.dumps(manifest,indent=2))
print('VARGA_UNIFIED_REVIEW_PACKAGE_OK',len(manifest['files']),'files; original permissions, business modules and data paths unchanged')
