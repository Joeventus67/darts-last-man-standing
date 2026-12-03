fetch("LMS.xlsx")
    .then(response => response.arrayBuffer())
    .then(data => {

        const workbook = XLSX.read(data);

        const settingsSheet = workbook.Sheets["Settings"];
        const lmsSheet = workbook.Sheets["entrants"];

        const settings =
            XLSX.utils.sheet_to_json(settingsSheet, {header:1});

       const players =
    XLSX.utils.sheet_to_json(lmsSheet, {
        defval: ""
    });

        document.getElementById("tournament").textContent =
            settings[0][1];

        document.getElementById("round").textContent =
            settings[1][1];

        document.getElementById("entrants").textContent =
            players.length;

        const active =
            players.filter(p => p.Status === "Active").length;

        document.getElementById("active").textContent =
            active;

      document.getElementById("pot").textContent =
    "£" + (settings[2][1] * players.length);

const players =
    XLSX.utils.sheet_to_json(lmsSheet, {
        defval: ""
    });

console.log(players);

        const tbody =
            document.querySelector("#standings tbody");

        players.forEach(player => {

            tbody.innerHTML += `
                <tr>
                    <td>${player.Player}</td>
                    <td>${player.Status}</td>
                    <td>${player["180s"] || ""}</td>
                    <td>${player.R1 || ""}</td>
                </tr>
            `;
        });

    });