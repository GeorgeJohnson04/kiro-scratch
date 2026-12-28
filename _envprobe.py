import importlib, sys
out = ['python=' + sys.version.split()[0]]
for m in ['docx', 'PIL', 'cairosvg', 'matplotlib', 'lxml']:
    try:
        importlib.import_module(m)
        out.append(m + '=yes')
    except Exception:
        out.append(m + '=no')
open(r'C:\Users\johnsong\AppData\Local\KiroBuild\_envprobe.txt', 'w').write('\n'.join(out))
print('\n'.join(out))
