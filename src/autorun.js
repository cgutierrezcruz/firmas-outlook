async function insertarFirma(event) {
    try {
        console.log("Firmas Outlook: evento ejecutado");

        const firma = `
            <div style="
                font-family: Arial;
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
                        "Error de firma:",
                        resultado.error.message
                    );
                }

                event.completed();
            }
        );

    } catch (error) {
        console.error("Error:", error);
        event.completed();
    }
}

Office.actions.associate(
    "insertarFirma",
    insertarFirma
);
