# Suite Monómeros

Herramientas locales de soporte para equipos Windows del dominio. La ventana principal revisa el equipo, la caducidad de la contraseña de dominio y arma el reporte de mantenimiento. No guarda la contraseña: la pide en el momento de generar el reporte.

## Cómo se ejecuta

Doble clic en `Abrir_Suite.vbs` o en `Ejecutar_Suite_Monomeros.bat`.

El script de trabajo es `Suite_TI_Monomeros_v2_CB.vbs`. `Suite_Soporte.vbs` es la variante de soporte. `suite_hw_cim.ps1` consulta datos de hardware. Hace falta Windows con los permisos del usuario de dominio. No hay un instalador aparte.

## Importador de mantenimientos

Lee PDFs de reporte y los carga en una base SQLite local. Esa base y los PDF no están en el repositorio.

```powershell
cd importador_mantenimiento
py -3 -m pip install -r requirements.txt
py -3 main.py --carpeta "D:\ruta\pdfs"
```

`iniciar_dashboard.bat` abre el tablero en este equipo (`servidor_dashboard.py`).

## Estructura

| Ruta | Para qué sirve |
| --- | --- |
| `Suite_TI_Monomeros_v2_CB.vbs` | Ventana principal |
| `Suite_Soporte.vbs` | Variante de soporte |
| `suite_hw_cim.ps1` | Consulta de hardware |
| `Abrir_Suite.vbs` | Arranque |
| `Logo_MCV.png` | Marca de la ventana |
| `importador_mantenimiento/` | Carga de reportes PDF a SQLite |

No se suben reportes, checklists, bases, ZIP ni copias de respaldo de los scripts.
