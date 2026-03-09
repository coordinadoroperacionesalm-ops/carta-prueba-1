
# Generador de Carta de Solicitud de Inicio de Operaciones (.EXE)

Este repositorio compila un **.exe de Windows** en un clic usando **GitHub Actions**.

## Uso rápido
1. Crea un repositorio nuevo en tu cuenta y sube estos archivos (o importa este ZIP).
2. Ve a **Actions** en GitHub y ejecuta **Build Windows EXE (PyInstaller)** → **Run workflow**.
3. Al terminar (verde), descarga el artefacto **GeneradorCarta-EXE**; dentro está `GeneradorCarta.exe`.

## Personalización
- Cambia el nombre del ejecutable editando `--name GeneradorCarta` en el paso de PyInstaller del workflow.
- Para icono, agrega `--icon tu_icono.ico` y sube el archivo `.ico` a la raíz del repo.

## Uso del EXE
- Doble clic; responde las preguntas (Enter acepta valores por defecto).
- Se genera un `.docx` con la carta en la misma carpeta.
