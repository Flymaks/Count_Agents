"""Check installed runtimes without copying credentials or installing software."""
from pathlib import Path
import sys,shutil,subprocess,argparse
if hasattr(sys.stdout,'reconfigure'):sys.stdout.reconfigure(encoding='utf-8')
ROOT=Path(__file__).resolve().parents[1]
def find_node(explicit=None):
    if explicit:return explicit
    found=shutil.which('node')
    if found:return found
    exe='node.exe' if sys.platform=='win32' else 'node'
    candidate=Path.home()/'.cache/codex-runtimes/codex-primary-runtime/dependencies/node/bin'/exe
    return str(candidate) if candidate.is_file() else None
if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('--node');p.add_argument('--module-root');a=p.parse_args()
    print('Python:',sys.version.split()[0]);assert sys.version_info>=(3,10),'Python >=3.10 required'
    node=find_node(a.node)
    if not node:print('Node: unavailable; standard-library checks remain usable. Reproduction requires Node >=22.')
    else:
        version=subprocess.run([node,'--version'],capture_output=True,text=True)
        print('Node:',version.stdout.strip() or 'startup failed')
        cmd=[node,str(ROOT/'tools/artifact_runtime.mjs'),'--probe']
        if a.module_root:cmd+=['--module-root',a.module_root]
        r=subprocess.run(cmd,capture_output=True,text=True,encoding='utf-8',errors='replace')
        print(r.stdout.strip() or r.stderr.strip() or 'Artifact Tool probe failed')
    print('Run: python tools/check_package.py')
