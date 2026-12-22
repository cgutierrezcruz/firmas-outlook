import {
    createNestablePublicClientApplication
} from "@azure/msal-browser";

import { CONFIG } from "./config.js";

const msalConfig = {
    auth: {
        clientId: CONFIG.clientId,
        authority:
            `https://login.microsoftonline.com/${CONFIG.tenantId}`
    }
};

let msalInstance = null;

export async function inicializarAutenticacion() {
    if (!msalInstance) {
        msalInstance =
            await createNestablePublicClientApplication(
                msalConfig
            );
    }

    return msalInstance;
}

export async function obtenerToken() {
    const app = await inicializarAutenticacion();

    const cuentas = app.getAllAccounts();

    const cuentaPiloto = cuentas.find(
        cuenta =>
            cuenta.username?.toLowerCase() ===
            CONFIG.usuarioPiloto.toLowerCase()
    );

    if (!cuentaPiloto) {
        throw new Error(
            "La cuenta piloto todavía no tiene una sesión autorizada."
        );
    }

    const resultado = await app.acquireTokenSilent({
        scopes: ["User.Read"],
        account: cuentaPiloto
    });

    return resultado.accessToken;
}

export async function obtenerUsuario() {
    const token = await obtenerToken();

    const respuesta = await fetch(
        CONFIG.graphEndpoint,
        {
            headers: {
                Authorization: `Bearer ${token}`
            }
        }
    );

    if (!respuesta.ok) {
        throw new Error(
            `Microsoft Graph respondió: ${respuesta.status}`
        );
    }

    const usuario = await respuesta.json();

    const correo = (
        usuario.mail ||
        usuario.userPrincipalName ||
        ""
    ).toLowerCase();

    if (correo !== CONFIG.usuarioPiloto.toLowerCase()) {
        throw new Error(
            "El usuario autenticado no corresponde al piloto."
        );
    }

    return usuario;
}
