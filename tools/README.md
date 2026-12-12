# Actualizar los datos del buscador

Los datos ya no están adentro de `index.html`: están en `datos.js`, que la página carga al abrir.

Para actualizarlos con un Excel nuevo de repartos del sistema (el export con columnas Fecha, Fecha De Reparto,
Fletero, Empresa, Cliente, Zona, Direccion, Localidad, Nro De Remito, Nro Reparto, Kilos, desde el 1/1 del año):

```
python3 tools/actualizar_datos.py "repartos 1-1 al 11-12.xlsx"
```

Después subir `datos.js` al repo. GitHub Pages publica solo en un par de minutos.

- Todo lo que hay desde el 1/1 del año del Excel se reemplaza; lo de años anteriores se conserva.
- "Armar el día" usa las últimas 16 semanas del Excel, con más peso en las más nuevas.
- Las rutas típicas salen del Excel: se juntan los repartos de cada chofer que llevan los mismos clientes o van a las
  mismas localidades (se guardan las que salieron 2 veces o más). Como el Excel no trae el orden de las paradas, el orden
  es aproximado: por localidad, en el lugar que solían ocupar en las hojas de ruta en PDF.
- Las hojas de ruta en PDF (hasta junio, con el orden real) quedan en `DATA.hojas_ruta` y las usa "Optimizar ruta"
  para comparar contra el orden original.
- También se guardan las direcciones y clientes del año, para marcar como "Nuevo" en "Optimizar ruta" las paradas que no
  fueron nunca en el año.
