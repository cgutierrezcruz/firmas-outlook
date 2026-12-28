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

    const oficinaGeneral = escaparHTML(
        usuario.oficinaGeneral
    );

    const direccion = escaparHTML(
        usuario.officeLocation ||
        "Plaza 30 de Agosto s/n Urb. Corpac - San Isidro, Lima"
    );

    const telefono = escaparHTML(
        usuario.businessPhones?.[0] ||
        "(01) 418-4030"
    );

    const anexo = escaparHTML(usuario.anexo);
    const celular = escaparHTML(usuario.mobilePhone);

    const lineaTelefono = [
        telefono ? `Telef.: ${telefono}` : "",
        anexo ? `Anexo: ${anexo}` : "",
        celular ? `Cel.: ${celular}` : ""
    ].filter(Boolean).join(" ");

    return `
        <div style="
            font-family: Arial, sans-serif;
            font-size: 12px;
            line-height: 1.6;
            color: #222222;
        ">

            <strong>${nombre}</strong>

            ${cargo ? `<br>${cargo}` : ""}

            ${oficina ? `<br>${oficina}` : ""}

            ${oficinaGeneral
                ? `<br>${oficinaGeneral}`
                : ""}

            ${direccion
                ? `<br>Dirección: ${direccion}`
                : ""}

            ${lineaTelefono
                ? `<br>${lineaTelefono}`
                : ""}

            <br>
            Página Web:
            <a href="https://www.mininter.gob.pe">
                www.mininter.gob.pe
            </a>

            <br><br>

            <img
                src="https://cgutierrezcruz.github.io/firmas-outlook/logo-mininter.jpg"
                alt="Ministerio del Interior"
                width="350"
                style="
                    width: 350px;
                    max-width: 100%;
                    height: auto;
                    border: 0;
                    display: block;
                "
            >

        </div>
    `;
}
