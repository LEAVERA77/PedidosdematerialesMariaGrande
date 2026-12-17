# Pedido de Materiales

Aplicación web estática (uso interno) para la solicitud, seguimiento y despacho de materiales matriculados.

## Características principales

- Acceso mediante credencial interna y PIN personal (almacenado con hash).
- Carga de pedidos con búsqueda indexada de materiales por descripción o código de matrícula.
- Asignación de imputación contable mediante catálogos internos configurables.
- Consulta de pedidos propios y seguimiento de estados (*pendiente*, *parcial*, *entregado*, *anulado*).
- Panel de despacho con registro de cantidades entregadas por línea, motivos de faltantes, asignación de uso contable y emisión de comprobantes/remitos imprimibles.
- Gestión de listados de obras y proyectos importados desde PDF/Excel, con sincronización de entregas y recuperación ante bajas.
- Notificaciones automáticas por correo electrónico y registro centralizado en planilla.

## Desarrollo

Los archivos fuente se encuentran en `src/`. Para regenerar `index.html`:

```bash
python scripts/build.py
```

La configuración de usuarios, permisos, destinatarios y catálogos se administra por separado en el backend y en los archivos de configuración internos.

---

*Uso restringido a personal autorizado.*
