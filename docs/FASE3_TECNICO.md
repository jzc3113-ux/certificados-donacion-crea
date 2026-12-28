# Fase 3 · Documentación técnica

Estabilidad de datos, correcciones manuales permanentes, calidad de datos, ficha por pestañas, bandeja de trabajo,
segmentos, cierre anual y ciclo de vida del certificado. Arquitectura sin cambios: GitHub Pages + Microsoft Graph + SharePoint.
No hay servidores ni servicios pagos nuevos.

## Archivos nuevos en SharePoint (carpeta `Certificados 2026`)

| Archivo | Lo crea | Contenido | Cómo se escribe |
| --- | --- | --- | --- |
| `02_BASE_DONANTES/Correcciones_Manuales.xlsx` | La app, la primera vez que se guarda una corrección | Tabla `Correcciones`: `fecha_registro, documento, tipo, campo, valor, valor_anterior, fuente_verificacion, responsable, observacion, referencia` | Solo se agregan filas (POST a la tabla). Nunca se edita ni se borra una fila. |
| `03_CONTROL/segmentos_guardados.json` | La app, al guardar un segmento | Nombre y filtros de cada segmento (sin datos personales) | Se reemplaza el archivo completo |
| `03_CONTROL/cierre_ejercicio_AAAA.json` | La app, al registrar una aprobación | Lista de eventos `{clave, accion: aprobar/retirar, por, fecha, nota}` | Se agrega un evento y se reemplaza el archivo |
| `04_LOTES/_reservas/<número>.txt` | La app, antes de crear un lote oficial | Número inicial, cantidad, quién reservó y cuándo | Creación con `conflictBehavior=fail` |
| `04_LOTES/<lote>/confirmaciones/<número>.txt` | La app, solo si Microsoft aceptó un correo y el registro falló 3 veces | Datos del envío y el error del registro | Creación con reemplazo |

## Tipos de fila en Correcciones_Manuales.xlsx

| tipo | campo / referencia | Efecto |
| --- | --- | --- |
| `DATOS` | campo `nombre`, `correo`, `celular` u `observaciones` | La última fila por documento y campo es la que vale. Un valor vacío vuelve al dato importado. Prevalece sobre base, cartera y plataformas. |
| `EXCLUIR_PAGO` / `INCLUIR_PAGO` | referencia = id del pago (p. ej. `AFRUS:123`) | El pago deja de contar (o vuelve a contar). El reporte original no se toca. |
| `NO_DUPLICADO` | referencia = `idA|idB` | Ese par deja de marcarse como posible pago repetido. |
| `ASIGNAR_PAGO` | referencia = id del pago, valor = DNI | Un pago sin DNI pasa a la persona indicada. |
| `SOLICITUD_RECTIFICACION` / `SOLICITUD_ANULACION` | referencia = N.º de certificado, valor = motivo | Queda registrada. No cambia ni borra el certificado. |
| `SOLICITUD_ATENDIDA` | referencia = N.º de certificado, valor = resultado | Cierra la solicitud. |

Prioridad del nombre: corrección manual > edición de la sesión > base de donantes > cartera Codex > plataforma de pago.
Las ediciones hechas en la tabla de «Emitir certificados» también se guardan, con la fuente «Edición en Emitir certificados».

## Reglas de estabilidad (src/app.js, src/m365.js)

1. **Archivos reemplazados.** Cada lectura calcula una firma por archivo (`id`, `cTag`/`eTag`, tamaño y fecha de modificación).
   Si un archivo cambia, aparece o se quita, se vacían los datos leídos y se vuelve a leer todo. Los archivos sin cambios
   se reutilizan desde la memoria y no se vuelven a descargar.
2. **Transacción repetida con estado distinto.** Los archivos se leen del más antiguo al más reciente. Si un ID se repite,
   vale el estado del reporte más reciente. El cambio queda en `S.cambiosEstado` y se muestra en Calidad.
3. **Suscripciones.** Un reporte cuyos estados son de suscripción (activa, cancelada, pausada…) y no de cobro, o que
   tiene columnas de afiliación y frecuencia, se clasifica como `SUSCRIPCIONES` y no suma pagos.
4. **Posibles pagos repetidos entre plataformas.** Se marcan cuando coinciden el DNI y el monto, con fechas a un día o
   menos, en plataformas distintas. La persona queda observada hasta que alguien confirme «son pagos distintos» o
   excluya uno. Nunca se quita nada en forma automática.
5. **Montos por plataforma.** Con filtro de plataforma, el monto certificable y el pendiente suman solo los pagos de esa
   plataforma. El monto certificado es el del certificado completo y así se rotula.
6. **Cobertura.** Por mes y plataforma se distingue: ✓ hay pagos exitosos · ○ hay reporte, pero ningún pago exitoso ·
   ! no hay ningún dato · ◐ mes cubierto en parte. Un mes es parcial cuando su último día con datos queda más de 3 días
   antes del día de cobro habitual de los meses anteriores.
7. **Numeración simultánea.** Antes de crear un lote oficial se reserva el número inicial en `04_LOTES/_reservas`. Si
   otra persona ya lo reservó, no se crea nada. Una reserva de más de 2 horas sin lote se considera abandonada. Esto
   protege entre usuarios de la app; la coordinación con Contabilidad sigue dependiendo de la decisión D1.
   Desde el 28/12/2026 la reserva protege todo el rango y el número se valida contra todas las fuentes y todos los
   ejercicios (ver `docs/INCIDENTE_2026-12-28_NUMERACION.md`).
8. **Envío aceptado con el registro caído.** Si Microsoft aceptó el correo y el registro falla, se reintenta 3 veces.
   Si sigue fallando, se crea una confirmación en la carpeta del lote. Ese certificado ya no se reenvía solo, y el botón
   «Regularizar registro» lo anota como ACEPTADO_MS sin enviar nada. Estados: ACEPTADO_MS (aceptado por Microsoft),
   ENVIADO verificado (copia en Elementos enviados) y ENTREGA_CONFIRMADA (acuse de entrega).
9. **Tipo de certificado.** Es *Parcial* si se emitió antes de que termine el ejercicio y *Anual* si se emitió con el
   ejercicio cerrado.

## Módulos nuevos (src/calidad.js)

- **Calidad de datos:** tarjetas por problema (sin nombre, sin correo, DNI/RUC inválido, correo con varios documentos,
  nombres contradictorios, pagos sin identificación, posibles repetidos, estados que cambiaron, corregidos a mano y
  solicitudes). Permite exportar a CSV, completar en Excel e importar con vista previa: las filas inválidas no se guardan.
- **Nombres posiblemente incompletos (Calidad):** personas (no empresas: sin RUC ni nombres con forma de empresa) cuyo
  nombre tiene una o dos palabras, incluidos los ya corregidos a mano. Se exporta con el mismo CSV del importador.
- **Filtros del paso 2:** «Aportaron en diciembre» (al menos un cobro exitoso, válido y no excluido en diciembre del
  ejercicio, sin importar cuántos meses aportó) y «Donantes desafiliados (desafiliación confirmada)».
- **Estado de afiliación (src/carteras.js, `desafiliacion`):** cada suscripción se guarda por plataforma + id de
  suscripción (nunca solo por DNI; una fila sin id es un registro aparte). Vale su estado más reciente: fecha del estado
  (cancelación/baja/actualización), luego el archivo más reciente, luego el orden de lectura. La cartera vigente aporta
  bajas por plataforma con su fecha («Desafiliación registrada en Niubiz: dd/mm/aaaa», «… corroborada = Sí»). Resultado:
  *confirmada* (cada plataforma en la que aportó tiene una baja fechada, sin suscripciones activas ni aportes
  posteriores), *por revisar* (aportes posteriores a la baja), *activa* o *información insuficiente* (plataforma con
  aportes sin evidencia, baja sin fecha o sin plataforma, estados como pausado). La falta de datos de AFRUS o MC Procesos
  nunca cuenta como baja; MC no tiene fuente de bajas. El filtro solo muestra las confirmadas; la fila muestra
  plataforma, fecha y fuente. Solicitudes, pausas y pagos denegados no son bajas.
- **Ficha por pestañas:** Resumen, Datos personales (editables con fuente obligatoria), Historial de aportes (todos los
  estados, con exclusión), Certificados (ver, descargar, enviar/reenviar, sustento, solicitar rectificación o anulación),
  Solicitudes y Actividad.
- **Mi bandeja de trabajo:** reemplaza «Alertas y tareas pendientes» en el panel. Cada tarea abre la lista que la resuelve.
- **Segmentos:** predefinidos (desafiliados con aportes, solicitantes recurrentes, sin evidencia de emisión, pendientes de
  envío, información incompleta, históricos, corregidos) y guardados por la operadora. Se recalculan en cada visita.
- **Cierre anual:** controles automáticos y aprobaciones humanas por separado. La campaña anual se bloquea si hay controles
  críticos en rojo y no está registrada la «autorización expresa para emitir con información parcial». La emisión
  individual y la selectiva siguen disponibles.

## Pruebas

`python3 build.py`, luego `python3 test/probar_app.py` y `python3 test/probar_m365.py`. Las pruebas usan solo datos
ficticios y un Microsoft 365 simulado. La segunda suite cubre los escenarios de la fase 3: archivo reemplazado, reporte
de suscripciones, reembolso posterior, repetido AFRUS/Niubiz, corrección con fuente, exclusión, importación con vista
previa, segmentos, sustento, solicitud de rectificación, registro caído, regularización, reserva de numeración,
persistencia entre sesiones y vista en celular.

## Limitaciones conocidas

- Las aprobaciones registradas no reemplazan la aprobación real (correo o acta): solo la documentan.
- La reserva de numeración no impide que Contabilidad use un número a mano en el Excel oficial (decisión D1).
- La detección de mes parcial y de pagos repetidos es heurística: avisa, no decide.
- La campaña está protegida, pero una selección manual amplia no lo está.
- Si alguien edita Correcciones_Manuales.xlsx a mano, la app lo respeta, pero se pierde la trazabilidad de esa fila.
- El portal de autoservicio para donantes queda para el futuro y no se implementó.
