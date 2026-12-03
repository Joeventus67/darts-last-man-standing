fetch("LMS.xlsx")
.then(response => response.arrayBuffer())
.then(data => {

    const workbook = XLSX.read(data);

    const settingsSheet = workbook.Sheets["settings"];
    const entrantsSheet = workbook.Sheets["entrants"];

    const settings =
        XLSX.utils.sheet_to_json(settingsSheet, { header: 1 });

    const entrants =
        XLSX.utils.sheet_to_json(entrantsSheet, {
            defval: ""
        });

    console.log(entrants);
    alert(JSON.stringify(entrants[0]));

    document.getElementById("tournament").textContent =
        settings[0][1];

    document.getElementById("round").textContent =
        settings[1][1];

    document.getElementById("entrants").textContent =
        entrants.length;

    const active =
        entrants.filter(x => x.Status === "Active").length;

    document.getElementById("active").textContent =
        active;

    document.getElementById("pot").textContent =
        "£" + (settings[2][1] * entrants.length);

    const tbody =
        document.querySelector("#standings tbody");

    entrants.forEach(player => {

        tbody.innerHTML += `
            <tr>
                <td>${player.Player || ""}</td>
                <td>${player.Status || ""}</td>
                <td>${player["180s"] || ""}</td>
                <td>${player.R1 || ""}</td>
            </tr>
        `;

    });

});