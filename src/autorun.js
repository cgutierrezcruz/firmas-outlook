Office.onReady(function (info) {
    console.log(
        "FIRMAS PILOTO: Office.js listo",
        info
    );
});

console.log("FIRMAS PILOTO: JavaScript cargado");

function insertarFirma(event) {

    console.log("FIRMAS PILOTO: Evento ejecutado");

    const firma = `
        <div style="
            font-family: Arial, sans-serif;
            font-size: 12px;
            color: #003366;
        ">
            <strong>FIRMA DE PRUEBA</strong>
            <br>
            Ministerio del Interior
            <br>
            Complemento Outlook funcionando
        </div>
    `;

    try {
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

    } catch (error) {
        console.error("FIRMAS PILOTO:", error);
        event.completed();
    }
}

Office.actions.associate(
    "insertarFirma",
    insertarFirma
);
