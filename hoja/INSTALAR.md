# Conectar el catálogo a la hoja de Google (una sola vez, 5 minutos)

Hoja: https://docs.google.com/spreadsheets/d/11AzGCFZKFkl5CNPr83j-xrElY11hkCnatMK8320U2W8/edit

1. Abre la hoja. Menú **Extensiones > Apps Script**.
2. Borra lo que haya en el editor y pega todo el contenido de `hoja/Codigo.gs`. Guarda (icono del disquete).
3. Arriba, elige la función **instalar** y pulsa **Ejecutar**. Google pide permiso: elige tu cuenta, "Configuración avanzada", "Ir a CLK (no seguro)" y **Permitir**. Es tu propio código, por eso avisa.
4. **Implementar > Nueva implementación**. Tipo: **Aplicación web**. Ejecutar como: **Yo**. Quién tiene acceso: **Cualquier usuario**. Pulsa **Implementar**.
5. Copia la URL que termina en `/exec` y ponla en `api.js` del repositorio (o pásasela a Claude).

Después de eso:
- Catálogo: https://yoelpv.github.io/clk-catalogo/ (lee precios, agotados, nuevos y promos de la hoja)
- Panel de la empresa: https://yoelpv.github.io/clk-catalogo/#panel (con la clave de la pestaña Config)
- Cuadro de resultados: https://yoelpv.github.io/clk-catalogo/cuadro/

Si cambias el código más adelante: **Implementar > Gestionar implementaciones > editar > Versión: nueva**. La URL no cambia.
