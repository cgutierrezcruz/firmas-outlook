import { obtenerUsuario } from "./auth.js";
import { generarFirma } from "./firma.js";

async function insertarFirma(event) {
    try {
        console.log("Iniciando firma institucional");

        const usuario = await obtenerUsuario();

        // Restringir la prueba a la cuenta piloto.
        const correo = (
            usuario.mail ||
            usuario.userPrincipalName ||
            ""
        ).toLowerCase();

        if (correo !== "cgutierrezc@mininter.gob.pe") {
            console.log("Usuario fuera del piloto");
            return;
        }

        const firma = generarFirma(usuario);

        Office.context.mailbox.item.body.setSignatureAsync(
            firma,
            {
                coercionType: Office.CoercionType.Html
            },
            function (resultado) {
                if (
                    resultado.status ===
                    Office.AsyncResultStatus.Failed
                ) {
                    console.error(
                        "Error al insertar firma:",
                        resultado.error.message
                    );
                }

                event.completed();
            }
        );

        return;

    } catch (error) {
        console.error("Error:", error);
    }

    event.completed();
}

Office.actions.associate(
    "insertarFirma",
    insertarFirma
);
