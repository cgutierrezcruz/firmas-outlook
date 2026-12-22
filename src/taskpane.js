import {
    InteractionRequiredAuthError
} from "@azure/msal-browser";

import { inicializarAutenticacion } from "./auth.js";
import { CONFIG } from "./config.js";

Office.onReady(() => {
    const boton = document.getElementById("iniciarSesion");
    const estado = document.getElementById("estado");

    boton.addEventListener("click", async () => {
        boton.disabled = true;
        estado.textContent = "Autenticando con Microsoft 365...";

        try {
            const app = await inicializarAutenticacion();

            const cuentas = app.getAllAccounts();

            const cuenta = cuentas.find(
                c => c.username?.toLowerCase() ===
                    CONFIG.usuarioPiloto.toLowerCase()
            );

            let resultado;

            try {
                resultado = await app.acquireTokenSilent({
                    scopes: ["User.Read"],
                    account: cuenta
                });
            } catch (error) {
                if (
                    error instanceof InteractionRequiredAuthError ||
                    !cuenta
                ) {
                    resultado = await app.acquireTokenPopup({
                        scopes: ["User.Read"],
                        loginHint: CONFIG.usuarioPiloto
                    });
                } else {
                    throw error;
                }
            }

            const respuesta = await fetch(
                CONFIG.graphEndpoint,
                {
                    headers: {
                        Authorization:
                            `Bearer ${resultado.accessToken}`
                    }
                }
            );

            if (!respuesta.ok) {
                throw new Error(
                    `Microsoft Graph: ${respuesta.status}`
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
                    "La cuenta autenticada no corresponde al piloto."
                );
            }

            estado.textContent =
                `Autenticación correcta: ${usuario.displayName}`;

        } catch (error) {
            console.error(error);

            estado.textContent =
                `Error de autenticación: ${error.message}`;
        } finally {
            boton.disabled = false;
        }
    });
});
