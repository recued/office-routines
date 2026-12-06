"""Stage the native checks for a Mac with desktop Office.

python3 scripts/native/stage.py <repo> <stage folder> <folder on the host> <label>

Copies the built pane, the test manifests, the fixtures, and the check
scripts into the stage folder, and writes the files that name the host's
paths: the test spec, the workbook aliases, and the companion's LaunchAgent.
The test manifests also go beside the pane, so the companion names their
add-ins when it opens a closed file with its pane.
"""
import json
import plistlib
import shutil
import subprocess
import sys
from pathlib import Path

repo, stage, remote, label = Path(sys.argv[1]), Path(sys.argv[2]), sys.argv[3], sys.argv[4]
native = repo / 'scripts' / 'native'
assets = ['pane.html', 'pane.css', 'pane.js', 'excel.js', 'recipes.js', 'workbook-jobs.js', 'amount-review.js',
          'document-pane.js', 'document-text.js', 'office-commands.js', 'office-export.js', 'recipe-prompt.js']
manifest_names = {'excel': 'manifest.xml', 'word': 'word-manifest.xml', 'powerpoint': 'powerpoint-manifest.xml'}
spec = {
    'excel': {'name': 'OfficeRoutines Native Excel.xlsx', 'alias': 'native-xl', 'manifest_id': '6f91b815-ade6-44e1-a036-f742d5bc287e'},
    'word': {'name': 'OfficeRoutines Native Word.docx', 'alias': 'native-wd', 'manifest_id': 'e67af650-a48b-47b3-95e9-38396147f4eb'},
    'powerpoint': {'name': 'OfficeRoutines Native PowerPoint.pptx', 'alias': 'native-ppt', 'manifest_id': '1253db11-8086-4986-84c3-9e6405e3bb1a'},
    'plain': {'word': {'name': 'OfficeRoutines Plain Word.docx'}, 'powerpoint': {'name': 'OfficeRoutines Plain PowerPoint.pptx'}},
    'copy': {'word': {'name': 'OfficeRoutines Copy Source.docx'}},
}

for folder in ('addin', 'fixtures', 'manifests', 'mcp-recipes', 'mcp-receipt-probe', 'companion-recipes'):
    (stage / folder).mkdir(parents=True, exist_ok=True)
for name in assets:
    shutil.copy(repo / 'excel-addin' / 'dist' / name, stage / 'addin' / name)
for app, name in manifest_names.items():
    shutil.copy(native / 'manifests' / f'{app}.xml', stage / 'manifests' / f'{app}.xml')
    shutil.copy(native / 'manifests' / f'{app}.xml', stage / 'addin' / name)
for fixture in (native / 'fixtures').iterdir():
    shutil.copy(fixture, stage / 'fixtures' / fixture.name)
# A closed file for the copy check, apart from the auto-open check's files.
shutil.copy(native / 'fixtures' / 'OfficeRoutines Plain Word.docx', stage / 'fixtures' / spec['copy']['word']['name'])
for script in ('native_driver.py', 'native_ui.py', 'native_snapshots.py', 'native_autoopen.py', 'native_copy.py', 'ooxml_read.py', 'remote.py'):
    shutil.copy(native / script, stage / script)

(stage / 'test-spec.json').write_text(json.dumps(spec, indent=2) + '\n')
(stage / 'workbooks.json').write_text(json.dumps(
    {spec[app]['alias']: f"{remote}/fixtures/{spec[app]['name']}" for app in ('excel', 'word', 'powerpoint')}, indent=2) + '\n')
agent = f'com.recued.officeroutines.native-{label}'
(stage / 'label.txt').write_text(agent + '\n')
(stage / 'native-gui.plist').write_bytes(plistlib.dumps({
    'Label': agent, 'RunAtLoad': True, 'WorkingDirectory': remote,
    'EnvironmentVariables': {'OFRT_OFFICECLI': '/opt/homebrew/bin/officecli'},
    'StandardOutPath': f'{remote}/service-gui.log', 'StandardErrorPath': f'{remote}/service-gui.log',
    'ProgramArguments': [f'{remote.rsplit("/", 1)[0]}/native-checks/ofrt', 'job', 'serve', '--port', '8876', '--transport', 'http',
                         '--addin', f'{remote}/addin', '--connection', f'{remote}/connection.json',
                         '--enrollment', f'{remote}/enrollment', '--workbooks', f'{remote}/workbooks.json',
                         '--recipes', f'{remote}/companion-recipes', '--private-pairing-code'],
}))
commit = subprocess.check_output(['git', '-C', str(repo), 'rev-parse', '--short', 'HEAD'], text=True).strip()
changed = subprocess.check_output(['git', '-C', str(repo), 'status', '--porcelain'], text=True).count('\n')
(stage / 'commit.txt').write_text(f"{commit}{f' with {changed} uncommitted files' if changed else ''}\n")
print(f'staged {commit} for {remote}')
