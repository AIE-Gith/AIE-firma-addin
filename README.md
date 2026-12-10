# AIE-firma-addin

Complemento de Outlook que inserta la firma corporativa de la Sociedad de Artistas AIE al redactar un mensaje, respuesta o reenvío. La firma queda bajo el texto nuevo y cambia entre **interna** (sin LOPD) y **externa** (con LOPD) según los destinatarios.

**Estado: en prueba (10/12/2026).** Desplegado solo para un usuario de prueba. El resto de usuarios sigue con las reglas de transporte de Exchange.

## Archivos

| Archivo | Uso |
|---------|-----|
| `autorun.js` | Código del complemento: configuración, plantillas de firma y lógica. Es lo único que carga Outlook clásico de Windows, así que debe ser un único archivo en ES5 |
| `autorun.html` | Carga `office.js` y `autorun.js` (Outlook web, Mac y Outlook nuevo) |
| `manifest-pages.xml` | Manifiesto que se sube al centro de administración de Microsoft 365. Apunta a los dos archivos anteriores publicados con GitHub Pages |

URL de publicación: `https://aie-gith.github.io/AIE-firma-addin/`

## Cómo cambiar la firma

Editar `autorun.js` (plantillas y configuración al principio del archivo) y hacer commit en `main`. GitHub Pages lo publica en unos minutos. No hace falta volver a subir el manifiesto.

## Cómo desplegarlo

Centro de administración de Microsoft 365 > Configuración > Aplicaciones integradas > Cargar aplicaciones personalizadas > Complemento de Office con el manifiesto XML > subir `manifest-pages.xml`. Asignar solo a los usuarios de prueba.

## Cómo quitarlo

Aplicaciones integradas > "Firma AIE (pruebas)" > Quitar la aplicación.

## Pendiente

- Leer departamento y teléfono de Microsoft Graph (ahora son datos de prueba fijos en `TEST_DATA`).
- Piloto con varios clientes de Outlook, incluido móvil.
- Mover el alojamiento a un sitio donde el código no sea público.

La documentación completa (decisiones, estado y pasos pendientes) está en la carpeta de Obsidian "Proyecto Firma Digital", nota "Complemento de Outlook - Firma en cliente".
