Office.onReady(function (info) {
    console.log(
        "FIRMAS PILOTO: Office.js inicializado",
        info
    );
});

console.log("FIRMAS PILOTO: JavaScript cargado");

function insertarFirma(event) {
    console.log("FIRMAS PILOTO: Evento ejecutado");

    try {
        const item = Office.context.mailbox.item;

        item.notificationMessages.addAsync(
            "firmaPiloto",
            {
                type: Office.MailboxEnums.ItemNotificationMessageType
                    .InformationalMessage,
                message: "Firmas Outlook: evento automático ejecutado",
                persistent: false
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
                    console.error(resultado.error.message);
                }

                event.completed();
            }
        );

    } catch (error) {
        console.error("FIRMAS PILOTO:", error);
        event.completed();
    }
}

Office.actions.associate("insertarFirma", insertarFirma);
