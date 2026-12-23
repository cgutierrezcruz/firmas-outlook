function insertarFirma(event) {
    debugger;
    try {
        Office.context.mailbox.item.notificationMessages
            .addAsync(
                "firmaPiloto",
                {
                    type: Office.MailboxEnums.ItemNotificationMessageType
                        .InformationalMessage,
                    message: "Firmas Outlook: evento automático ejecutado",
                    persistent: false
                },
                function (resultado) {
                    if (
                        resultado.status ===
                        Office.AsyncResultStatus.Failed
                    ) {
                        console.error(
                            "Error de notificación:",
                            resultado.error.message
                        );
                    }

                    event.completed();
                }
            );
    } catch (error) {
        console.error(error);
        event.completed();
    }
}

Office.actions.associate("insertarFirma", insertarFirma);
