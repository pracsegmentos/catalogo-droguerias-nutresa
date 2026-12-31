# Catálogo Cadenas de Farmacias y Droguerías

Sitio estático (GitHub Pages) que funciona sin conexión. Usa los textos y las fotos del catálogo Bienestar con los precios del canal farmacias y droguerías.

Para actualizar después de una Base Precios nueva o de cambios en el catálogo Bienestar:

    python3 herramientas/generar.py "/ruta/Base Precios DDMMAAAA.xlsx"

Los productos que solo están en este catálogo se agregan en `herramientas/productos_extra.json`.
