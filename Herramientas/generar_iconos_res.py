"""Genera cli/hechizos.res con los iconos de cli/Recursos/Hechizos/h<hechizo>.bmp (28x28)
y las imagenes de la tira del tiempo cli/Recursos/Clima/t<nn>.bmp (228x33).

Uso: python Herramientas/generar_iconos_res.py   y despues recompilar el cliente.
Cada icono queda como recurso BITMAP 1000 + numero de hechizo (ver modRejillaHechizos.bas);
cada imagen del tiempo, como 2000 + su numero (ver modTiraClima.bas).
"""
import glob
import os
import re
import subprocess

CLI = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'cli')
RC = r'C:\Program Files (x86)\Microsoft Visual Studio\VB98\Wizards\RC.EXE'

numeros = sorted(int(re.search(r'h(\d+)\.bmp$', f).group(1))
                 for f in glob.glob(os.path.join(CLI, 'Recursos', 'Hechizos', 'h*.bmp')))
tira = sorted(int(re.search(r't(\d+)\.bmp$', f).group(1))
              for f in glob.glob(os.path.join(CLI, 'Recursos', 'Clima', 't*.bmp')))
with open(os.path.join(CLI, 'Recursos', 'hechizos.rc'), 'w', newline='\r\n') as f:
    for n in numeros:
        f.write(f'{1000 + n} BITMAP "Hechizos\\\\h{n}.bmp"\n')
    for i in tira:
        f.write(f'{2000 + i} BITMAP "Clima\\\\t{i:02}.bmp"\n')

subprocess.run([RC, '/r', '/fo', os.path.join('..', 'hechizos.res'), 'hechizos.rc'],
               cwd=os.path.join(CLI, 'Recursos'), check=True)
print(len(numeros), 'iconos y', len(tira), 'imagenes del tiempo en cli/hechizos.res')
