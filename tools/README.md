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
- Las rutas típicas y "Optimizar ruta" siguen saliendo de las hojas de ruta en PDF (el Excel no trae el orden de las paradas).
