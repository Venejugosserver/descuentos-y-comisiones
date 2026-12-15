# Descuentos y Comisiones — Venejugos 2015
Aplicación HTML independiente. Abrir index.html localmente. Crear repositorio privado descuentos-y-comisiones y subir el contenido del ZIP. No requiere NEXUS. No publicar datos comerciales en GitHub Pages público. Verificar permisos de alojamiento antes de compartir.

## Actualización
Instalar Python 3.12 y ejecutar `pip install -r requirements.txt`. Guardar los seis Excel originales en una carpeta local y ejecutar `python consolidar.py /ruta/a/archivos`. Subir embedded.js y consolidado.json actualizados. No subir fuentes originales. BCV: ejecutar workflow Actualizar BCV manualmente o por cron; si falla conserva la última tasa. La lectura oficial no se ha probado en vivo. También se admite tasa manual.

## Limitaciones del corte inicial
Módulo B no procesado localmente por falta de xlrd; la rama de importación requiere validar columnas y conciliación con Mobilvendor antes de uso oficial. Montos asumidos USD sin IVA; validar moneda. Las listas de precios son referencias de corte, no histórico validado; no se selecciona precio ambiguo. Pronto pago declarado 2%, no comprobación de fecha efectiva. Las notas sin factura vinculada quedan sin período verificado; atribución por usuario es provisional. Devoluciones totales prevalecen sobre parciales para la misma factura. No se calcula comisión salarial porque no hay reglas. Los datos no incluyen identificaciones de clientes. El panel general suma descuentos y devoluciones como impacto bruto, no como pérdida neta conciliada. No se ha creado ni publicado repositorio.

## GitHub Actions
Todos los archivos se entregan en la raíz. Para activar la automatización BCV, mover bcv.yml a .github/workflows/bcv.yml desde GitHub. El dashboard funciona sin ese paso, con tasa manual.

Filtros: línea de negocio según DescrTipoInv de Mobilvendor; notas con varias líneas se mantienen en Varias líneas sin duplicar montos. Desde/Hasta inclusivos sobre fecha de movimiento, combinables con mes.

## Facturas
Pestaña Facturas: agrupa renglones de venta por fuente, factura y vendedor. Incluye facturas sin descuento. Buscador por número y detalle desplegable. Los importes reflejan los renglones filtrados; CSV exporta todos esos renglones.
