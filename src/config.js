export const CONFIG = {
    clientId: "ef2bb825-57ee-4f2e-8d92-17745935f2b4",

    tenantId: "f5e55426-dcd5-4e84-a108-b49509d5ffd3",

    usuarioPiloto: "cgutierrezc@mininter.gob.pe",

    graphEndpoint:
        "https://graph.microsoft.com/v1.0/me" +
        "?$select=" +
        [
            "displayName",
            "jobTitle",
            "department",
            "officeLocation",
            "businessPhones",
            "mobilePhone",
            "mail",
            "userPrincipalName"
        ].join(",")
};
