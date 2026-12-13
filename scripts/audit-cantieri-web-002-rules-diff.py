#!/usr/bin/env python3
"""Read-only comparison of the active staging Firestore rules against Web 0.02's tested source."""
import difflib
import hashlib
import json
import subprocess
import urllib.request
from urllib.parse import quote

PROJECT = 'varga-cantieri-v2-staging'
NUMBER = '394791335182'
REV = 'bdab2f9b3179a57e2cf3f08dd79a55c75cb611ef'
RAW = 'https://raw.githubusercontent.com/ionut290/hera-app/' + REV + '/staging/'
API = 'https://firebaserules.googleapis.com/v1/'
FRAGMENTS = ('tenant-onboarding','trial-quota','verde-levato-readonly','commesse-readonly','commesse-write','original-create','original-manual-plant','original-price-list','original-archives-readonly','original-registry-write','original-squadre-write','fatto-policy','cobo-write')

def read(url, token=None):
    headers = {'Accept': 'application/json' if token else 'text/plain'}
    if token:
        headers['Authorization'] = 'Bearer ' + token
    req = urllib.request.Request(url, headers=headers, method='GET')
    with urllib.request.urlopen(req, timeout=30) as response:
        return response.read().decode('utf-8')

def sha(value):
    return hashlib.sha256(value.encode('utf-8')).hexdigest()

def replace_once(text, marker, value):
    if text.count(marker) != 1:
        raise RuntimeError('Unexpected candidate marker: ' + marker)
    return text.replace(marker, value, 1)

def main():
    number = subprocess.check_output(['gcloud','projects','describe',PROJECT,'--format=value(projectNumber)'], text=True).strip()
    if number != NUMBER:
        raise RuntimeError('Unexpected project number')
    candidate = read(RAW+'firestore-emulator-base.rules')
    candidate = replace_once(candidate, '// SUPER_ADMIN_FRAGMENT', read(RAW+'superadmin.rules.fragment'))
    candidate = replace_once(candidate, '// VERDE_FRAGMENT', '\n'.join(read(RAW+n+'.rules.fragment') for n in FRAGMENTS))
    token = subprocess.check_output(['gcloud','auth','print-access-token'], text=True).strip()
    release_name = 'projects/'+PROJECT+'/releases/cloud.firestore'
    release = json.loads(read(API+release_name,token))
    name = release.get('rulesetName','')
    prefix = 'projects/'+PROJECT+'/rulesets/'
    if release.get('name') != release_name or not name.startswith(prefix) or not name[len(prefix):] or '/' in name[len(prefix):]:
        raise RuntimeError('Unexpected release identity')
    ruleset = json.loads(read(API+name,token))
    files = ruleset.get('source',{}).get('files',[])
    if ruleset.get('name') != name or len(files) != 1 or not isinstance(files[0].get('content'),str):
        raise RuntimeError('Unexpected rules source')
    active = files[0]['content']
    if not active.strip():
        raise RuntimeError('Empty rules')
    print('PROJECT='+PROJECT)
    print('TESTED_REVISION='+REV)
    print('ACTIVE_RULESET='+name)
    print('ACTIVE_SHA256='+sha(active))
    print('CANDIDATE_SHA256='+sha(candidate))
    print('EXACT_MATCH='+str(active==candidate).lower())
    if active != candidate:
        diff=list(difflib.unified_diff(candidate.splitlines(keepends=True),active.splitlines(keepends=True),fromfile='tested-Web-002',tofile='published-staging',n=3))
        print('DIFF_LINES='+str(len(diff)))
        print(''.join(diff[:200]),end='')
        if len(diff)>200:
            print('\nDIFF_TRUNCATED=true')
        print('RELEASE_GATE=BLOCKED_PENDING_REVIEW')
    else:
        print('RELEASE_GATE=FIRESTORE_EXACT_MATCH_ONLY')
    print('CANTIERI_WEB_002_RULES_DIFF_OK')

if __name__ == '__main__':
    main()
