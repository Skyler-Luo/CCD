"""Build both Windows distributions in isolated directories."""
import hashlib
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

version = sys.argv[1] if len(sys.argv)>1 else ''
if not re.fullmatch(r'v[0-9]+[.][0-9]+[.][0-9]+', version):
    sys.exit('Usage: build_release.bat vX.Y.Z')
dest = Path(sys.argv[2]) if len(sys.argv)>2 else Path('release')
dest.mkdir(parents=True,exist_ok=True)
prefix = 'CCD-' + version
if any(dest.glob(prefix+'-*')):
    sys.exit('Version already exists. Choose another version.')
with tempfile.TemporaryDirectory() as folder:
    root = Path(folder)
    artifacts = root/'out'
    artifacts.mkdir()
    for kind,spec in [('standalone','build_onefile.spec'),('full','build_exe.spec')]:
        dist = root/kind
        subprocess.run([sys.executable,'-m','PyInstaller','--distpath',str(dist),
                        '--workpath',str(root/'work'/kind),spec],check=True)
        name = artifacts/(prefix+'-'+kind)
        app = dist if kind=='standalone' else dist/'CCD'
        if kind=='standalone':
            shutil.copy2(app/'CCD.exe',str(name)+'.exe')
        for file in ['LICENSE','README.md','THIRD-PARTY.txt','CHANGELOG.md']:
            shutil.copy2(file,app)
        (app/'assets').mkdir(exist_ok=True)
        shutil.copy2('assets/logo.png',app/'assets')
        shutil.copytree('assets/screenshots',app/'assets'/'screenshots',dirs_exist_ok=True)
        shutil.make_archive(str(name),'zip',dist)
    checks = [hashlib.sha256(p.read_bytes()).hexdigest()+'  '+p.name for p in artifacts.iterdir()]
    (artifacts/(prefix+'-SHA256.txt')).write_text(chr(10).join(checks),encoding='ascii')
    for file in artifacts.iterdir():
        shutil.copy2(file,dest)
