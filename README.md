# AIE-firma-addin

Complemento de Outlook que inserta la firma corporativa de la Sociedad de Artistas AIE al redactar un mensaje, respuesta o reenvío. La firma queda bajo el texto nuevo y cambia entre **interna** (sin LOPD) y **externa** (con LOPD) según los destinatarios. El nombre y el correo salen de Outlook; el **departamento y el teléfono, de Entra ID** (Microsoft Graph).

**Estado (14/12/2026): montado en definitivo** como aplicación integrada "Firma AIE" (manifiesto `1.2.0.0`), asignada a un grupo de Entra. Funciona en Outlook web, ordenador y móvil, con datos reales de Entra ID y cambio interna/externa. Se está migrando a las personas desde las reglas de transporte de Exchange: quien sigue con el atributo `FirmaAIE` conserva la firma antigua; para pasarlo al complemento se vacía su `extensionAttribute1`.

## Cómo funciona

- Activación por eventos: `OnNewMessageCompose` pone la firma; `OnMessageRecipientsChanged` la cambia entre interna y externa.
- Datos del usuario: token silencioso por *nested app authentication* (MSAL) con `User.Read` y consentimiento de administrador, y Graph `/me`. Basado en el ejemplo oficial de Microsoft `Outlook-Event-SSO-NAA`.
- Los datos se guardan 24 h en la configuración del buzón. Si Graph falla o tarda más de 6 s, se usan los guardados o la firma sale sin departamento ni teléfono. Nunca se bloquea.
- Quién lleva firma se decide con la asignación de usuarios en el centro de administración, no en el código.

## Archivos

| Archivo | Uso |
|---------|-----|
| `autorun.js` | **Compilado** (no editar a mano). Único fichero ES5 con todo, incluida MSAL. Lo carga Outlook |
| `autorun.html` | Carga `office.js` y `autorun.js` (Outlook web, Mac, nuevo Outlook y móvil) |
| `src/autorun.js` | Fuente: plantillas de firma y lógica |
| `src/profile.js` | Fuente: datos del usuario (Outlook + Graph, caché, tope de tiempo) |
| `src/config.js` | Id. de aplicación e inquilino de Entra ID (no son secretos) |
| `package.json`, `webpack.config.cjs` | Compilación con webpack + Babel |
| `manifest-pages.xml` | Manifiesto que se sube al centro de administración de Microsoft 365 |

URL de publicación: `https://aie-gith.github.io/AIE-firma-addin/`. El repo `AIE-Gith/AIE-Gith.github.io` publica en la raíz del dominio `/.well-known/microsoft-officeaddins-allowed.json`, que Microsoft exige para el inicio de sesión silencioso en Outlook clásico de Windows.

## Cómo cambiar la firma

1. Editar `src/autorun.js`.
2. `npm install` y `npm run build` (genera `dist/`).
3. Copiar `dist/autorun.js` a la raíz, commit y push a `main`. GitHub Pages lo publica en 1-2 minutos.

No hace falta volver a subir el manifiesto salvo que cambie.

## Cómo desplegarlo

Centro de administración de Microsoft 365 > Configuración > Aplicaciones integradas > "Firma AIE" > **Actualizar complemento** con `manifest-pages.xml`. La versión (`<Version>`) debe ser mayor que la ya subida. La propagación tarda hasta 24 h. Para montarlo de cero: Cargar aplicaciones personalizadas > Complemento de Office > manifiesto XML, y asignarlo al grupo de Entra con las personas. Si hay una copia cargada a mano en un buzón (mismo Id), quitarla antes con `Remove-App`.

## Clientes compatibles

Outlook web, nuevo Outlook para Windows, Outlook clásico de Windows 2110 o superior, Outlook para Mac con la interfaz nueva, y Outlook para Android/iOS (4.2352.0+; cambio de destinatarios 4.2425.0+). No funciona en la interfaz clásica de Mac, Outlook 2021 LTSC ni apps de correo que no son Outlook.

## Cómo quitarlo

Aplicaciones integradas > "Firma AIE" > Quitar la aplicación. Para devolver a alguien a las reglas: `Set-ADUser -Replace @{extensionAttribute1="FirmaAIE"}` y sincronizar.

La documentación completa (decisiones, estado y pasos pendientes) está en la carpeta de Obsidian "Proyecto Firma Digital", nota "Complemento de Outlook - Firma en cliente".
