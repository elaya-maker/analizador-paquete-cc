# PRISMA | Conciliacion CC V2 - piloto

Subir los archivos de este ZIP a un repositorio de pruebas. En Vercel importar el repositorio, seleccionar Vite, comando npm run build, salida dist. No requiere base de datos. Para acceso local de prueba dejar VITE_GOOGLE_CLIENT_ID sin configurar. No usar con datos productivos sin controles de acceso.

Cargar un archivo original SFL con encabezados en la primera fila de una unica hoja de movimientos. Los reportes Excel agrupados no son archivos de entrada. Seleccionar una sola empresa. La bandeja Por revisar agrupa incidencias por asiento. Mayorizar SFL genera rangos CC consecutivos, excluye incidencias y posibles reversos. Copiar no equivale a mayorizar. No existe conexion al ERP ni persistencia de aprobaciones.

Se mantienen las reglas originales salvo controles adicionales conservadores. No se han calibrado los grupos faltantes ni las reglas particulares por empresa. Validar con paquetes originales antes de uso operativo. SheetJS se carga desde CDN como en la version original.
