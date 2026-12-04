fetch("LMS.xlsx")
    .then(response => response.arrayBuffer())
    .then(data => {

        const workbook = XLSX.read(data);

        // Sheets
        const settingsSheet = workbook.Sheets["Settings"];
        const entrantsSheet = workbook.Sheets["Entrants"];

        // Read settings
        const settings =
            XLSX.utils.sheet_to_json(settingsSheet, { header: 1 });

        // Read entrants sheet as arrays
        const rows =
            XLSX.utils.sheet_to_json(entrantsSheet, { header: 1 });

        console.log("Settings:", settings);
        console.log("Rows:", rows);

        // Safety check
        if (!rows || rows.length < 2) {
            alert("No entrant data found");
            return;
        }

        // First row contains headers and pot value
        const pot = rows[0][0];

        // All other rows are entrants
        const entrants = rows.slice(1);

        // Dashboard
        document.getElementById("tournament").textContent =
            settings[0][1];

        document.getElementById("round").textContent =
            settings[1][1];

        document.getElementById("pot").textContent =
            "£" + pot;

        document.getElementById("entrants").textContent =
            entrants.length;

        const activeCount =
            entrants.filter(row => row[2] === "Active").length;

        document.getElementById("active").textContent =
            activeCount;

        // Table
        const tbody =
            document.querySelector("#standings tbody");

        tbody.innerHTML = "";

        entrants.forEach(row => {

            const player = row[1] || "";
            const status = row[2] || "";
            const pick180 = row[4] || "";
            const r1 = row[5] || "";

            tbody.innerHTML += `
                <tr>
                    <td>${player}</td>
                    <td>${status}</td>
                    <td>${pick180}</td>
                    <td>${r1}</td>
                </tr>
            `;

        });

    })
    .catch(error => {

        console.error(error);

        alert(
            "Error loading LMS.xlsx. Open F12 and check the Console."
        );

    });
