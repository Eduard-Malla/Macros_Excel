# Macros Excel SAP

Aquest repositori conté una versió millorada de macro VBA per processar exportacions de SAP en Excel.

## Fitxers

- `Procesador_SAP.xlsm`: llibre Excel amb macros original.
- `Macro_SAP_Millorada.bas`: mòdul VBA exportat/importable amb la nova macro.

## Què millora la nova macro

La macro `ProcessarExportSAP`:

1. Detecta automàticament l'última fila i columna amb dades.
2. Neteja caràcters no imprimibles i espais sobrants.
3. Elimina files buides dins del bloc de dades.
4. Converteix el rang en una taula d'Excel amb estil i filtres.
5. Ajusta l'amplada de columnes i congela la capçalera.
6. Inclou gestió d'errors i optimització de rendiment (ScreenUpdating, Calculation, Events).

## Com utilitzar-la

1. Obre `Procesador_SAP.xlsm`.
2. Obre l'Editor VBA (`ALT + F11`).
3. Importa el fitxer `Macro_SAP_Millorada.bas` (File → Import File...).
4. Torna a Excel i executa `ProcessarExportSAP` des de la pestanya **Developer > Macros**.

## Notes

- La macro treballa sobre el full actiu.
- Es recomana que la fila 1 contingui capçaleres.
