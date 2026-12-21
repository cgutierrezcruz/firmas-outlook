import {
    createNestablePublicClientApplication
} from "@azure/msal-browser";

const msalConfig = {
    auth: {
        clientId: "ef2bb825-57ee-4f2e-8d92-17745935f2b4",
        authority:
            "https://login.microsoftonline.com/f5e55426-dcd5-4e84-a108-b49509d5ffd3"
    }
};

const scopes = ["User.Read"];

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

    if (cuentas.length === 0) {
        throw new Error(
            "No existe una sesión autenticada."
        );
    }

    const resultado = await app.acquireTokenSilent({
        scopes,
        account: cuentas[0]
    });

    return resultado.accessToken;
}

export async function obtenerUsuario() {
    const token = await obtenerToken();

    const respuesta = await fetch(
        "https://graph.microsoft.com/v1.0/me" +
        "?$select=displayName,jobTitle,department,mail,businessPhones",
        {
            headers: {
                Authorization: `Bearer ${token}`
            }
        }
    );

    if (!respuesta.ok) {
        throw new Error(
            `Error Microsoft Graph: ${respuesta.status}`
        );
    }

    return await respuesta.json();
}
