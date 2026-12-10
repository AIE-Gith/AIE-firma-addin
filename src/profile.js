/*
 * Datos del usuario para la firma: nombre, correo, departamento y telefono.
 *
 * - Nombre y correo: del perfil de Outlook (siempre disponibles).
 * - Departamento y telefono: de Microsoft Graph (/me), con un token obtenido
 *   en silencio por nested app authentication (NAA), como en el ejemplo
 *   oficial de Microsoft "Outlook-Event-SSO-NAA". No hay ventanas ni botones:
 *   el consentimiento lo da el administrador una vez para toda la organizacion.
 * - Se guardan en roamingSettings del buzon durante PROFILE_CACHE_HOURS para no
 *   llamar a Graph en cada mensaje. Si Graph falla, se usan los guardados.
 */
import { createNestablePublicClientApplication } from "@azure/msal-browser";
import { AUTH, PROFILE_CACHE_HOURS } from "./config";

var CACHE_KEY = "aieFirmaPerfil";
var GRAPH_URL =
  "https://graph.microsoft.com/v1.0/me?$select=displayName,department,businessPhones";

var pcaPromise = null;

function isConfigured() {
  return AUTH.clientId !== "PENDIENTE" && AUTH.tenantId !== "PENDIENTE";
}

function getPca() {
  if (!pcaPromise) {
    pcaPromise = createNestablePublicClientApplication({
      auth: {
        clientId: AUTH.clientId,
        authority: "https://login.microsoftonline.com/" + AUTH.tenantId
      }
    }).catch(function (error) {
      pcaPromise = null; // se reintenta en el siguiente mensaje
      throw error;
    });
  }
  return pcaPromise;
}

function readCache() {
  try {
    var raw = Office.context.roamingSettings.get(CACHE_KEY);
    if (!raw) {
      return null;
    }
    return JSON.parse(raw);
  } catch (e) {
    return null;
  }
}

function writeCache(profile) {
  try {
    var entry = {
      department: profile.department,
      phone: profile.phone,
      savedAt: new Date().getTime()
    };
    Office.context.roamingSettings.set(CACHE_KEY, JSON.stringify(entry));
    Office.context.roamingSettings.saveAsync(function () {});
  } catch (e) {
    // Sin cache no pasa nada: la proxima vez se vuelve a pedir a Graph.
  }
}

function isFresh(entry) {
  if (!entry || !entry.savedAt) {
    return false;
  }
  return new Date().getTime() - entry.savedAt < PROFILE_CACHE_HOURS * 3600 * 1000;
}

// Si Graph o el inicio de sesion silencioso no responden en este tiempo, se
// pone la firma con los datos guardados: nunca se deja al usuario esperando.
var GRAPH_TIMEOUT_MS = 6000;

function withTimeout(promise, ms) {
  return new Promise(function (resolve, reject) {
    var timer = setTimeout(function () {
      reject(new Error("tiempo de espera agotado"));
    }, ms);
    promise.then(
      function (value) {
        clearTimeout(timer);
        resolve(value);
      },
      function (error) {
        clearTimeout(timer);
        reject(error);
      }
    );
  });
}

async function fetchFromGraph() {
  var pca = await getPca();
  var token = await pca.acquireTokenSilent({ scopes: ["User.Read"] });
  var response = await fetch(GRAPH_URL, {
    headers: { Authorization: "Bearer " + token.accessToken }
  });
  if (!response.ok) {
    throw new Error("Graph " + response.status);
  }
  var me = await response.json();
  var phones = me.businessPhones || [];
  var phone = "";
  if (phones.length > 0) {
    phone = phones[0];
  }
  return {
    department: me.department || "",
    phone: phone
  };
}

/**
 * Devuelve { name, email, department, phone }. Nunca falla: si no hay datos
 * de Graph ni guardados, departamento y telefono van vacios y la firma omite
 * esas lineas.
 */
export async function getUserData() {
  var outlook = Office.context.mailbox.userProfile;
  var data = {
    name: outlook.displayName,
    email: outlook.emailAddress,
    department: "",
    phone: ""
  };
  if (!isConfigured()) {
    return data;
  }

  var cached = readCache();
  if (isFresh(cached)) {
    data.department = cached.department;
    data.phone = cached.phone;
    return data;
  }

  try {
    var fresh = await withTimeout(fetchFromGraph(), GRAPH_TIMEOUT_MS);
    writeCache(fresh);
    data.department = fresh.department;
    data.phone = fresh.phone;
  } catch (error) {
    console.log("Firma AIE: no se pudieron leer los datos de Graph: " + error);
    if (cached) {
      data.department = cached.department;
      data.phone = cached.phone;
    }
  }
  return data;
}
