# -*- coding: utf-8 -*-
# Instala las librerías necesarias para "rellenar_ficha.py"
# usando el MISMO Python que abre la ficha. Doble clic para ejecutar.

import subprocess
import sys

print("=" * 50)
print("Instalando dependencias de la Ficha de Alta...")
print("Python:", sys.executable)
print("=" * 50)

# Actualiza pip (opcional, se ignora si falla)
subprocess.run([sys.executable, "-m", "pip", "install", "--upgrade", "pip"])

# Instala las tres librerías
r = subprocess.run([sys.executable, "-m", "pip", "install",
                    "pdfplumber", "openpyxl", "requests"])

print("\n" + "=" * 50)
if r.returncode == 0:
    print("✔  LISTO. Ya puedes abrir 'rellenar_ficha.py'.")
else:
    print("✖  Hubo un error. Copia el mensaje de arriba y mándamelo.")
print("=" * 50)

input("\nPulsa Enter para cerrar...")
