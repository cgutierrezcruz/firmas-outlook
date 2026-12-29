import { obtenerUsuario } from "./auth.js";
import { generarFirma } from "./firma.js";

console.log("FIRMAS PILOTO: JavaScript cargado");

Office.onReady(function (info) {
    console.log("FIRMAS PILOTO: Office.js listo", info);
});

async function insertarFirma(event) {

    const inicio = performance.now();

    console.log("FIRMAS PILOTO: Evento ejecutado");
    console.log("FIRMAS PILOTO: Inicio de medición");

    try {

        // 1. Obtener información del usuario
        const usuario = await obtenerUsuario();

        const tiempoPerfil = performance.now() - inicio;

        console.log(
            "FIRMAS PILOTO: Perfil obtenido",
            usuario.displayName
        );

        console.log(
            "FIRMAS PILOTO: Tiempo para obtener perfil:",
            Math.round(tiempoPerfil),
            "ms"
        );

        // 2. Generar firma institucional
        const firma = generarFirma(usuario);

        const tiempoGeneracion = performance.now() - inicio;

        console.log(
            "FIRMAS PILOTO: Tiempo hasta generar firma:",
            Math.round(tiempoGeneracion),
            "ms"
        );

        // 3. Insertar firma en Outlook
        Office.context.mailbox.item.body.setSignatureAsync(
            firma,
            {
                coercionType: Office.CoercionType.Html
            },
            function (resultado) {

                const tiempoTotal = performance.now() - inicio;

                console.log(
                    "FIRMAS PILOTO: Resultado",
                    resultado.status
                );

                console.log(
                    "FIRMAS PILOTO: Tiempo total:",
                    Math.round(tiempoTotal),
                    "ms"
                );

                if (
                    resultado.status ===
                    Office.AsyncResultStatus.Failed
                ) {
                    console.error(
                        "FIRMAS PILOTO: Error al insertar firma:",
                        resultado.error.message
                    );
                }

                event.completed();
            }
        );

    } catch (error) {

        console.error(
            "FIRMAS PILOTO: Error",
            error
        );

        console.log(
            "FIRMAS PILOTO: Tiempo hasta error:",
            Math.round(performance.now() - inicio),
            "ms"
        );

        event.completed();
    }
}

Office.actions.associate(
    "insertarFirma",
    insertarFirma
);
