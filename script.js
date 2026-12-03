fetch("LMS.xlsx")
.then(response => response.arrayBuffer())
.then(data => {

    const workbook = XLSX.read(data);

    const settingsSheet = workbook.Sheets["settings"];
    const entrantsSheet = workbook.Sheets["Entrants"];

    const settings =
        XLSX.utils.sheet_to_json(settingsSheet, {header:1});

    const rows =
        XLSX.utils.sheet_to_json(entrantsSheet, {header:1});

    const pot = rows[0][0];

    document.getElementById("tournament").textContent =
        settings[0][1];

    document.getElementById("round").textContent =
        settings[1][1];

    const entrants = rows.slice(1);

    document.getElementById("entrants").textContent =
        entrants.length;

    const active =
        entrants.filter(r => r[2] === "Active").length;

    document.getElementById("active").textContent =
        active;

    document.getElementById("pot").textContent =
        "£" + pot;

    const tbody =
        document.querySelector("#standings tbody");

    entrants.forEach(r => {

        tbody.innerHTML += `
            <tr>
                <td>${r[1] || ""}</td>
                <td>${r[2] || ""}</td>
                <td>${r[4] || ""}</td>
                <td>${r[5] || ""}</td>
            </tr>
        `;
    });

});