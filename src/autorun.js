/*
 * Firma AIE - complemento de Outlook (Fase 2: datos de Entra ID por Graph)
 *
 * Inserta la firma al abrir un mensaje nuevo, respuesta o reenvio, y la
 * cambia entre interna y externa segun los destinatarios.
 *
 * IMPORTANTE: este es el codigo FUENTE. Outlook carga el fichero compilado
 * (autorun.js en la raiz del repo), generado con `npm run build`, que lo
 * empaqueta todo (incluida la libreria MSAL) en un unico fichero ES5 para
 * Outlook clasico de Windows. No editar el compilado a mano.
 * Sin operadores ternarios en este fichero: la guia de Microsoft los desaconseja.
 */
import { getUserData } from "./profile";

// Inicializa Office.js en Outlook web, Mac y nuevo Outlook. Todos los ejemplos
// oficiales de Microsoft lo hacen; sin esto los eventos pueden no llegar.
// En Outlook clasico de Windows no se ejecuta y no molesta.
Office.onReady();

/* ------------------------------------------------------------------ */
/* 1. CONFIGURACION                                                    */
/* ------------------------------------------------------------------ */

// Dominios que se consideran internos. Debe coincidir con la excepcion
// de la Regla 2 de Exchange.
var INTERNAL_DOMAINS = ["aie.es", "redaie.local"];

// Remitentes que NO llevan firma (decision del usuario, 10/12/2026: GenAIE sin
// firma). Protege aunque el complemento se asigne a toda la organizacion.
var NO_SIGNATURE_SENDER_DOMAINS = ["genaie.es"];

// Clave con la que se recuerda en la sesion cual de las dos firmas se puso.
var SESSION_KEY = "aieFirmaKind";

/* ------------------------------------------------------------------ */
/* 2. PLANTILLAS DE FIRMA                                              */
/* ------------------------------------------------------------------ */

var IMG_BASE = "https://mcusercontent.com/12c7e0388ae61b4b18492a0df/images/";
var IMG_LOGO = IMG_BASE + "481078a3-3579-b51e-b5a2-8055d7a60129.png";
var IMG_PHONE = IMG_BASE + "9c5642a2-bceb-1a23-ecf0-4ad396f82ef5.png";
var IMG_PIN = IMG_BASE + "3ec596eb-8512-4233-3e4b-c41c5f546f21.png";
var IMG_INSTAGRAM = IMG_BASE + "aace41f5-1e2d-893e-6787-7655490ecc62.png";
var IMG_LINKEDIN = IMG_BASE + "1098b371-1089-d92e-bb39-4a0fdbd6f486.png";
var IMG_X = IMG_BASE + "147757c9-a905-f249-8d37-fcaf901aacb2.png";
var IMG_YOUTUBE = IMG_BASE + "14fe9c20-899f-12fa-a66d-7222e396aa61.png";

var LOPD_ES =
  "En cumplimiento de la normativa aplicable en materia de protecci\u00f3n de datos, " +
  "le informamos de que sus datos personales ser\u00e1n tratados por Artistas Int\u00e9rpretes " +
  "o Ejecutantes, EGDPI, con el fin de mantener comunicaciones con Ud. Para ejercitar sus " +
  "derechos de acceso, rectificaci\u00f3n, oposici\u00f3n, limitaci\u00f3n o supresi\u00f3n, puede Ud. " +
  "dirigirse por escrito, acreditando su identidad a AIE, C/Torrelara, 8 (28016) Madrid. " +
  "M\u00e1s informaci\u00f3n en www.aie.es. El ejercicio de estos derechos es gratuito, si bien " +
  "podr\u00e1 cobrarse un canon cuando las solicitudes sean infundadas, excesivas o repetitivas. " +
  "Asimismo, en el caso que Ud. considere que AIE ha tratado sus datos personales " +
  "infringiendo la normativa, dispone el derecho de presentar una reclamaci\u00f3n ante la " +
  "Agencia Espa\u00f1ola de Protecci\u00f3n de Datos.";

var LOPD_EN =
  "In compliance with the applicable regulations on data protection, we hereby inform you " +
  "that your personal data shall be processed by Artistas Int\u00e9rpretes o Ejecutantes, EGDPI, " +
  "in order to mantain communications with you. In case you wish to exercise your rights of " +
  "access, rectification, erasure, restrict processing, data portability or object you may " +
  "contact in writing AIE, proving your identity, to the address: C/Torrelara, 8 (28016) " +
  "Madrid. More information available at www.aie.es. The exercise of these rights is free of " +
  "charge, but a fee may be charged where applications are unsubstantiated, excessive or " +
  "repetitive. In addition, in the event that you consider that AIE has processed your " +
  "personal data in breach of the regulations, you have the right to file a complaint " +
  "before the Spanish Data Protection Agency.";

function escapeHtml(text) {
  return String(text)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function socialIcon(url, img, alt) {
  return (
    '<a href="' + url + '"><img src="' + img + '" width="20" border="0" ' +
    'style="width:20px;margin-left:3px;vertical-align:middle;border:0" alt="' + alt + '"></a>'
  );
}

/**
 * Construye el HTML de la firma.
 * kind: "interna" (sin LOPD) o "externa" (con LOPD).
 * data: { name, email, department, phone }
 */
function buildSignature(kind, data) {
  var h = [];
  var sep = '<b style="color:#c00">|</b>';
  // El editor de Outlook quita el atributo nowrap y align="absmiddle"; por eso
  // todo va tambien en CSS (white-space:nowrap, vertical-align:middle).
  // Sin tope de 360px: la tabla toma el ancho de su contenido y no se aplasta.
  // La fuente va en cada celda: las tablas anidadas no siempre la heredan.
  var nw = "white-space:nowrap;font-family:Calibri,sans-serif;font-size:9pt;color:#555;";

  h.push(
    '<table cellspacing="0" cellpadding="0" border="0" ' +
    'style="border-collapse:collapse;font:9pt Calibri,sans-serif;color:#555"><tr>'
  );

  // Columna izquierda: logo (ancho fijo)
  h.push(
    '<td width="72" valign="top" style="width:72px;min-width:72px;vertical-align:top;' +
    'border-right:1px solid #333;padding-right:6px">' +
    '<img src="' + IMG_LOGO + '" width="66" border="0" alt="" style="display:block;width:66px;border:0"></td>'
  );

  // Columna derecha: datos
  h.push('<td valign="top" style="vertical-align:top;padding-left:12px">');
  h.push('<table cellspacing="0" cellpadding="0" border="0" style="border-collapse:collapse">');

  h.push(
    '<tr><td nowrap style="' + nw + 'font-size:13pt;color:#333;padding-bottom:2px;line-height:1.2">' +
    "<b>" + escapeHtml(data.name) + "</b></td></tr>"
  );

  if (data.department) {
    h.push(
      '<tr><td nowrap style="' + nw + 'font-size:10pt;padding-bottom:8px;line-height:1.2">' +
      escapeHtml(data.department) + "</td></tr>"
    );
  }

  // Telefono + correo (el telefono es opcional)
  var contact =
    '<img src="' + IMG_PHONE + '" width="12" alt="" ' +
    'style="width:12px;margin-right:5px;vertical-align:middle;border:0">';
  if (data.phone) {
    contact += escapeHtml(data.phone) + " " + sep + " ";
  }
  contact +=
    '<a href="mailto:' + escapeHtml(data.email) + '" style="color:#555"><u>' +
    escapeHtml(data.email) + "</u></a>";
  h.push('<tr><td nowrap style="' + nw + 'padding-bottom:5px;line-height:1.2">' + contact + "</td></tr>");

  // Direccion + web
  h.push(
    '<tr><td nowrap style="' + nw + 'padding-bottom:12px;line-height:1.2">' +
    '<img src="' + IMG_PIN + '" width="10" alt="" ' +
    'style="width:10px;margin-right:6px;vertical-align:middle;border:0">' +
    "C/ Torrelara, 8 " + sep + " 28016 Madrid " + sep +
    ' <a href="https://www.aie.es" style="color:#555"><u>aie.es</u></a></td></tr>'
  );

  // Nombre corporativo + redes
  h.push(
    '<tr><td><table cellspacing="0" cellpadding="0" border="0"><tr>' +
    '<td nowrap valign="middle" style="' + nw + 'vertical-align:middle;font-size:10pt;color:#c00;padding-right:10px">' +
    "<b>Sociedad de Artistas AIE</b></td>" +
    '<td nowrap valign="middle" style="' + nw + 'vertical-align:middle">' +
    socialIcon("https://www.instagram.com/aieartistas", IMG_INSTAGRAM, "Instagram") +
    socialIcon("https://www.linkedin.com/company/aieartistas", IMG_LINKEDIN, "LinkedIn") +
    socialIcon("https://x.com/aieartistas", IMG_X, "X") +
    socialIcon("https://www.youtube.com/@aieartistas", IMG_YOUTUBE, "YouTube") +
    "</td></tr></table></td></tr>"
  );

  h.push("</table></td></tr></table>");

  if (kind === "externa") {
    h.push(
      // Texto LOPD en una tabla de ancho fijo: el editor respeta width en tablas.
      '<br><table width="400" cellspacing="0" cellpadding="0" border="0" ' +
      'style="width:400px;border-collapse:collapse"><tr><td style="font-size:8pt;' +
      'line-height:10pt;font-family:Verdana,sans-serif;color:#555">' +
      LOPD_ES + "<br><br>" + LOPD_EN + "</td></tr></table>"
    );
  }

  return h.join("");
}

/* ------------------------------------------------------------------ */
/* 3. LOGICA                                                           */
/* ------------------------------------------------------------------ */

function domainOf(address) {
  // Sin operador ternario: rompe la carga en Outlook clasico de Windows < 2403.
  var text = String(address || "");
  var at = text.lastIndexOf("@");
  if (at < 0) {
    return "";
  }
  return text.substring(at + 1).toLowerCase();
}

function isInternal(address) {
  var d = domainOf(address);
  for (var i = 0; i < INTERNAL_DOMAINS.length; i++) {
    if (d === INTERNAL_DOMAINS[i]) {
      return true;
    }
  }
  return false;
}

/**
 * Si algun destinatario es externo, firma externa (con LOPD).
 * Sin destinatarios o todos internos, firma interna.
 */
function chooseKind(addresses) {
  for (var i = 0; i < addresses.length; i++) {
    if (!isInternal(addresses[i])) {
      return "externa";
    }
  }
  return "interna";
}

function getField(field, callback) {
  field.getAsync(function (result) {
    var out = [];
    if (result.status === Office.AsyncResultStatus.Succeeded && result.value) {
      for (var i = 0; i < result.value.length; i++) {
        out.push(result.value[i].emailAddress);
      }
    }
    callback(out);
  });
}

function getAllRecipients(item, callback) {
  getField(item.to, function (to) {
    getField(item.cc, function (cc) {
      getField(item.bcc, function (bcc) {
        callback(to.concat(cc, bcc));
      });
    });
  });
}

function getSessionKind(item, callback) {
  try {
    item.sessionData.getAsync(SESSION_KEY, function (result) {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        callback(result.value);
      } else {
        callback(null);
      }
    });
  } catch (e) {
    callback(null);
  }
}

function setSessionKind(item, kind, callback) {
  try {
    item.sessionData.setAsync(SESSION_KEY, kind, function () {
      callback();
    });
  } catch (e) {
    callback();
  }
}

/**
 * Muestra un aviso de error encima del mensaje y termina el evento.
 * Sirve para diagnosticar sin herramientas de desarrollo. Maximo 150 caracteres.
 */
function failWithNotice(event, text) {
  var message = String("Firma AIE: " + text).substring(0, 150);
  try {
    Office.context.mailbox.item.notificationMessages.replaceAsync(
      "aieFirmaError",
      {
        type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
        message: message
      },
      function () {
        event.completed();
      }
    );
  } catch (e) {
    event.completed();
  }
}

function errorText(result) {
  if (result && result.error) {
    return result.error.code + " " + result.error.message;
  }
  return "error desconocido";
}

/**
 * Pone la firma que corresponde a los destinatarios actuales.
 * force=true: la pone siempre (mensaje nuevo).
 * force=false: solo si cambia entre interna y externa (cambio de destinatarios).
 */
function senderWithoutSignature() {
  var sender = domainOf(Office.context.mailbox.userProfile.emailAddress);
  for (var i = 0; i < NO_SIGNATURE_SENDER_DOMAINS.length; i++) {
    if (sender === NO_SIGNATURE_SENDER_DOMAINS[i]) {
      return true;
    }
  }
  return false;
}

function applySignature(event, force) {
  try {
    if (senderWithoutSignature()) {
      event.completed();
      return;
    }
    var item = Office.context.mailbox.item;
    getAllRecipients(item, function (addresses) {
      var kind = chooseKind(addresses);
      getSessionKind(item, function (previous) {
        if (!force && previous === kind) {
          event.completed();
          return;
        }
        getUserData()
          .then(function (data) {
            var html = buildSignature(kind, data);
            item.body.setSignatureAsync(
              html,
              { coercionType: Office.CoercionType.Html },
              function (result) {
                if (result.status === Office.AsyncResultStatus.Succeeded) {
                  setSessionKind(item, kind, function () {
                    event.completed();
                  });
                } else {
                  failWithNotice(event, "no se pudo poner la firma (" + errorText(result) + ")");
                }
              }
            );
          })
          .catch(function (e) {
            failWithNotice(event, "fallo al leer datos (" + (e && e.message) + ")");
          });
      });
    });
  } catch (e) {
    failWithNotice(event, "fallo interno (" + (e && e.message) + ")");
  }
}

function onNewMessageComposeHandler(event) {
  applySignature(event, true);
}

function onRecipientsChangedHandler(event) {
  applySignature(event, false);
}

Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
Office.actions.associate("onRecipientsChangedHandler", onRecipientsChangedHandler);

// Solo para las pruebas automaticas (npm test); Outlook no lo usa.
export { buildSignature, chooseKind };
