"""Private internal SDK snapshot. Original Microsoft files, hash-pinned; no npm execution."""
from pathlib import Path
import concurrent.futures,hashlib,json,sys,urllib.request
source=Path(__file__).resolve().parent
lock=json.loads((source/'sdk-lock.json').read_text())
output=Path(sys.argv[1]);cache=Path('/private/tmp/licensebuilder-office-sdk')
offline='--offline' in sys.argv

def fetch(item):
    relative=Path(item['path'])
    if relative.is_absolute() or '..' in relative.parts: raise ValueError('Unsafe SDK path')
    if not item['url'].startswith(('https://officeapis.public.onecdn.static.microsoft/1/','https://raw.githubusercontent.com/OfficeDev/office-js/')): raise ValueError('Unexpected SDK source')
    cached=cache/item['sha256']
    target=output/relative
    data=target.read_bytes() if target.exists() else cached.read_bytes() if cached.exists() else None
    if data is None or hashlib.sha256(data).hexdigest()!=item['sha256']:
        if offline: raise ValueError('SDK is missing from verified local cache: '+item['path'])
        with urllib.request.urlopen(item['url'],timeout=45) as response:data=response.read(12_000_001)
    if len(data)!=item['bytes'] or hashlib.sha256(data).hexdigest()!=item['sha256']:raise ValueError('SDK changed upstream; explicitly review new snapshot: '+item['path'])
    cache.mkdir(parents=True,exist_ok=True);cached.write_bytes(data)
    target.parent.mkdir(parents=True,exist_ok=True);target.write_bytes(data)
    return item['path']
with concurrent.futures.ThreadPoolExecutor(5) as pool:list(pool.map(fetch,lock['files']))
(output/'snapshot.json').write_text(json.dumps(lock,ensure_ascii=False,indent=2)+'\n')
print('Verified original Microsoft SDK snapshot:',len(lock['files']),'files')
