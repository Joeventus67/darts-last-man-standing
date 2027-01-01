fetch("LMS.xlsx?v=" + new Date().getTime())   
 .then(response => response.arrayBuffer())
    .then(data => {

        const workbook = XLSX.read(data);

        const settings = XLSX.utils.sheet_to_json(
            workbook.Sheets["Settings"],
            { header: 1 }
        );

        const rows = XLSX.utils.sheet_to_json(
            workbook.Sheets["Entrants"],
            { header: 1 }
        );

        const tournament = settings[0][1];
        const currentRound = settings[1][1];

        const pot = rows[0][0];
        const entrants = rows.slice(1);

        // Dashboard

        document.getElementById("tournament").textContent =
            tournament;

        document.getElementById("round").textContent =
            currentRound;

        document.getElementById("pot").textContent =
            `£${pot}`;

        document.getElementById("entrants").textContent =
            entrants.length;

        const activeCount =
            entrants.filter(r => r[2] === "Active").length;

        document.getElementById("active").textContent =
            activeCount;

        // Standings

        const standingsBody =
            document.querySelector("#standings tbody");

        standingsBody.innerHTML = "";

        entrants.forEach(r => {

            let statusClass = "";

          if (r[2] === "Active") {
    statusClass = "status-active";
} else if (r[2] === "Awaiting payment") {
    statusClass = "status-payment";
} else if (r[2] === "Awaiting selection") {
    statusClass = "status-selection";
} else if (r[2] === "Out") {
    statusClass = "status-out";
}

const row = document.createElement("tr");

// Highlight eliminated entrants
if (r[2] === "Out") {
    row.classList.add("out-row");
}

row.innerHTML = `
    <td>${r[1] || ""}</td>
    <td class="${statusClass}">
        ${r[2] || ""}
    </td>
    <td>${r[4] || ""}</td>
    <td>${r[5] || ""}</td>
    <td>${r[6] || ""}</td>
    <td>${r[7] || ""}</td>
    <td>${r[8] || ""}</td>
    <td>${r[9] || ""}</td>
    <td>${r[10] || ""}</td>


`;

standingsBody.appendChild(row);

        });

        // Who Picked Who

        const pickedWhoBody =
            document.querySelector("#pickedWho tbody");

        pickedWhoBody.innerHTML = "";

        const pickGroups = {};

        entrants.forEach(r => {

            const entrantName = r[1];
            const pick = r[8];

            if (!pick) return;

            if (!pickGroups[pick]) {
                pickGroups[pick] = [];
            }

            pickGroups[pick].push(entrantName);

        });

        Object.entries(pickGroups)
            .sort((a, b) => b[1].length - a[1].length)
            .forEach(([pick, names]) => {

                const row = document.createElement("tr");

                row.innerHTML = `
                    <td>${pick}</td>
                    <td>${names.join(", ")}</td>
                `;

                pickedWhoBody.appendChild(row);

            });

    })
    .catch(error => {

        console.error(error);

        alert("Error: " + error.message);

    });