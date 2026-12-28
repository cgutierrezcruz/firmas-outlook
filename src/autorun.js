import { obtenerUsuario } from "./auth.js";
import { generarFirma } from "./firma.js";

console.log("FIRMAS PILOTO: JavaScript cargado");

Office.onReady(function (info) {
    console.log("FIRMAS PILOTO: Office.js listo", info);
});

async function insertarFirma(event) {

    console.log("FIRMAS PILOTO: Evento ejecutado");

    try {
        const usuario = await obtenerUsuario();

        console.log(
            "FIRMAS PILOTO: Perfil obtenido",
            usuario.displayName
        );

        const firma = generarFirma(usuario);

        Office.context.mailbox.item.body.setSignatureAsync(
            firma,
            {
                coercionType: Office.CoercionType.Html
            },
            function (resultado) {

                console.log(
                    "FIRMAS PILOTO: Resultado",
                    resultado.status
                );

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

        console.error(
            "FIRMAS PILOTO: Error",
            error
        );

        event.completed();
    }
}

Office.actions.associate(
    "insertarFirma",
    insertarFirma
);
