# Panel de Diseño · Creativity Group: instalación (una sola vez, 5 minutos)

El panel corre en Google Apps Script. Los datos quedan en una planilla de Gustavo; nadie necesita cuenta nueva.

Planilla de datos (ya creada): https://docs.google.com/spreadsheets/d/1V7iVGXVytXHoa5eCRUwNuHrvVB4BRKxipSBmrhn2gO0/edit

1. Abrí la planilla. Menú **Extensiones → Apps Script**.
2. En `Código.gs`, borrá todo y pegá el contenido de [`Codigo.gs`](https://raw.githubusercontent.com/gustavoinsfran-dotcom/creativity-group-site/claude/panel-diseno/panel-diseno/Codigo.gs).
3. Botón **+ → HTML**, nombre `Index` (sin .html). Borrá todo y pegá [`Index.html`](https://raw.githubusercontent.com/gustavoinsfran-dotcom/creativity-group-site/claude/panel-diseno/panel-diseno/Index.html).
4. Guardá (ícono de disquete). Arriba, elegí la función **instalar** y tocá **Ejecutar**. Aceptá los permisos (planilla, mails y activadores).
   Crea las hojas, carga los objetivos de enero a abril y programa los mails automáticos.
5. **Implementar → Nueva implementación → tipo: Aplicación web.**
   - Ejecutar como: **Yo**.
   - Quién tiene acceso: **Cualquier usuario con cuenta de Google** (Thiago y los que piden usan otro dominio).
   - Copiá la URL que te da.
6. En la planilla, hoja **Config**: completá `email_disenador` (mail de Thiago) y pegá la URL en `url_panel`.

Listo. Esa URL es el panel: se la pasás a Thiago y a quien le haga pedidos.

## Qué se automatiza

| Cuándo | Qué pasa |
|---|---|
| Viernes 15 h | Mail a Thiago: cargar check-in semanal |
| Lunes 8 h | Mail a Gustavo: resumen semanal (pedidos nuevos, terminados, vencidos, avance del objetivo, último check-in) |
| Día 1 de cada mes | Mail a Thiago: el reporte mensual vence el día 5 |
| Día 6 de cada mes | Mail a Gustavo si el reporte no se entregó |
| Al entregar el reporte | Mail a Gustavo y a Thiago con el reporte completo |

## Para actualizar el código más adelante
Pegá los archivos nuevos en el editor y usá **Implementar → Administrar implementaciones → editar → Nueva versión**. La URL no cambia.

## Nota de acceso
Con acceso "Cualquier usuario con cuenta de Google", quien tenga la URL puede cargar y mover pedidos. No la publiques; compartila solo con quienes hacen pedidos. La planilla en sí sigue siendo privada.
