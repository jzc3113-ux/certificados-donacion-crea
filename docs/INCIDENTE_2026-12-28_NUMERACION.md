# Incidente 28/12/2026 · Números de certificado reutilizados (794–827)

Este documento no contiene datos de donantes. El detalle por certificado está en SharePoint (carpetas de los lotes y
`03_CONTROL/incidentes/`).

## Hechos verificados (lectura de SharePoint, sin modificar nada)

| Evidencia | Resultado |
| --- | --- |
| `04_LOTES/lote_202612151422_793-940` | 148 certificados (793–940), período 2026, emitidos el 15/12 |
| `04_LOTES/lote_202612281434_794-826` | 33 certificados (794–826), período 2026, emitidos el 28/12 |
| `04_LOTES/lote_202612281443_827-827` | 1 certificado (827), **período 2024**, emitido el 28/12 |
| `04_LOTES/_reservas` | `793.txt` (cantidad 148, 15/12), `794.txt` (cantidad 33, 28/12 14:34 UTC), `827.txt` (cantidad 1, 28/12 14:43 UTC) |
| Choques | Los 34 números (794–827) ya estaban en el lote 793–940, con **otros** donantes (0 coincidencias de documento) |
| Registro de envíos | 150 filas del lote 793–940 (34 de ellas con números 794–827, ENVIADO); **0 filas** de los lotes del 28/12; última fila: 15/12 |
| Emitidos | Máximo 940; los 34 números aparecen dos veces (lote 793–940 y lotes del 28/12) |
| Excel oficial configurado | No se pudo abrir con la cuenta conectada (no encontrado / sin acceso) |

## Causa

1. **El número inicial no se validaba contra los lotes ya creados.** La pantalla y el control final de
   `generarEnSharePoint()` solo comparaban con el último número del Excel oficial (hoja REPORTE). Si Contabilidad todavía
   no había copiado el lote 793–940 a REPORTE, el 794 se mostraba como «libre ✓» y se marcaba solo.
2. **Si el Excel oficial no se podía leer, se conservaba el número guardado en el navegador.** `actualizarDesdeSharePoint()`
   solo reemplazaba `#p-numero` cuando el Excel oficial respondía o el campo estaba vacío; el valor guardado en
   `localStorage` (`cd_ajustes`) quedaba aunque fuera menor que el último lote.
3. **La reserva solo protegía el número inicial.** `_reservas/793.txt` (cantidad 148) no impedía reservar `794.txt`.
4. **La numeración no distinguía ejercicios, pero tampoco los protegía:** el 827 (ejercicio 2024) tomó el número
   siguiente al lote del 28/12 (`cerrarLote` deja `#p-numero = 827`), sin control contra el lote 793–940.
5. **Estado de envío por número.** `pendientesDe()` (y el panel, la búsqueda de reenvío y «Regularizar registro»)
   leían el registro con `porNumero`, solo por `numero_certificado`. Los 34 certificados nuevos heredaron el ENVIADO de
   los certificados del 15/12 con el mismo número: se mostraban enviados sin haberse enviado.

Reproducido con datos ficticios en `test/probar_incidente.py`; con el código anterior fallan las comprobaciones
de «no hereda ENVIADO», «794 no aparece libre» y, con el Excel oficial ilegible, «propone 941».

Secuencia más probable (no se puede comprobar del todo sin el Excel oficial ni el navegador usado): al entrar el 28/12 la
app no leyó el Excel oficial y conservó un número guardado (793 o 794). Con 793, la reserva existente lo rechazaba
(«otra persona reservó el N.º 793»); con 794, todos los controles pasaban.

## Corrección (src/numeracion.js y cambios en m365.js, app.js, panel.js, calidad.js)

- **Numeración única para todos los ejercicios.** `ultimoUsado()` toma el máximo de lotes (manifiesto y nombre de
  carpeta), Emitidos, registro, reservas vigentes, Excel oficial y archivos previos. `problemasRango(n, cantidad)` rechaza
  números no correlativos y cualquier número del rango ya usado. Se aplica en la pantalla (también en modo manual) y,
  de nuevo, al crear, después de releer todas las fuentes. Si una fuente obligatoria no se pudo leer, no se crea nada.
- **Número propuesto:** nunca queda por debajo del último usado, aunque el navegador tenga guardado otro.
- **Reservas por rango:** `reservarNumero` rechaza rangos que se cruzan con otra reserva vigente y, si dos personas
  reservan a la vez rangos que se cruzan, ambas se detienen (`<n>.liberada.txt`, sin borrar nada).
- **Identidad de envío:** el registro se indexa por lote + número + documento (`porClave`) y se valida el destinatario
  (correo del manifiesto; un reenvío con correo corregido es válido). Una fila con otro destinatario queda «revisar».
- **Estados de correo:**
  - `ACEPTADO_MS`: Microsoft aceptó el envío (HTTP 202). Es lo único que sabe la app al enviar.
  - `ENVIADO` con detalle «Verificado en Elementos enviados: <id>»: se halló la copia en Elementos enviados del buzón
    (cada correo lleva la propiedad `CreaCertificado = lote|número|documento`).
  - `ENTREGA_CONFIRMADA`: llegó el acuse de entrega (solo si `acuseEntrega` está activado).
  - Las filas ENVIADO/REENVIADO anteriores se leen como «aceptado por Microsoft»: no tienen evidencia de envío.
- **Lotes con números duplicados:** botón «Marcar como numeración duplicada» (crea `INCIDENTE_NUMERACION.txt`; no cambia
  nada) y «Volver a emitir con números nuevos» (mismo donante, monto, período, fecha de emisión y sustento; números
  correlativos nuevos; equivalencias en `REEMISION.csv` y `03_CONTROL/incidentes/`). El lote original se conserva.

## Plan de recuperación en producción (requiere autorización)

0. Respaldo: copia de solo lectura de `Registro`, `Emitidos` y manifiestos (hecha el 28/12, con SHA-256) y etiqueta git
   `respaldo-pre-incidente-numeracion-20261228`.
1. Publicar la corrección (merge a `main`) solo después de revisarla.
2. Con Contabilidad: confirmar el último número en REPORTE y si se copiaron allí los 34 duplicados. Si se copiaron,
   anotar en REPORTE que esas filas se anulan (no borrarlas).
3. Revisar la configuración del Excel oficial (`excelOficial`): hoy no se puede abrir con la cuenta conectada.
4. En la app: «Marcar como numeración duplicada» en `lote_202612281434_794-826` y `lote_202612281443_827-827`.
5. «Volver a emitir con números nuevos»: primero el 794–826 (período 2026; quedaría 941–973), luego el 827 con el
   período del paso 3 en 2024 (quedaría 974). Los números se confirman en el momento según `ultimoUsado()`.
6. Enviar la prueba a la operadora y, con autorización, enviar a los 34 donantes. Después, «Verificar en Elementos
   enviados».
7. Contabilidad copia a REPORTE las filas de los lotes reemitidos.

## Pruebas

`python3 build.py`, luego `test/probar_app.py`, `test/probar_m365.py` y `test/probar_incidente.py`
(variable `PLANTILLAS` con una carpeta que tenga `plantilla_personas.pdf`). Las dos comprobaciones de «desborde en
celular» de `probar_m365.py` ya fallaban antes de este cambio.
