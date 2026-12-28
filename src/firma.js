function escaparHTML(valor) {
    return String(valor ?? "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
}

export function generarFirma(usuario) {

    const nombre = escaparHTML(usuario.displayName);
    const cargo = escaparHTML(usuario.jobTitle);
    const oficina = escaparHTML(usuario.department);
    const correo = escaparHTML(
        usuario.mail || usuario.userPrincipalName
    );
    const telefono = escaparHTML(
        usuario.businessPhones?.[0]
    );

    return `
        <div style="
            font-family: Arial, sans-serif;
            font-size: 12px;
            color: #333333;
            line-height: 1.5;
        ">

            <strong style="
                color: #003366;
                font-size: 15px;
            ">
                ${nombre}
            </strong>

            ${cargo ? `<br>${cargo}` : ""}

            ${oficina ? `<br>${oficina}` : ""}

            <br><br>

            <strong>MINISTERIO DEL INTERIOR</strong>

            ${correo ? `<br>Correo: ${correo}` : ""}

            ${telefono ? `<br>Teléfono: ${telefono}` : ""}

        </div>
    `;
}
