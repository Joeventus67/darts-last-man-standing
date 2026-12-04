fetch("LMS.xlsx")
    .then(response => response.arrayBuffer())
    .then(data => {

        const workbook = XLSX.read(data);

        const settings =
            XLSX.utils.sheet_to_json(
                workbook.Sheets["Settings"],
                { header: 1 }
            );

        const rows =
            XLSX.utils.sheet_to_json(
                workbook.Sheets["Entrants"],
                { header: 1 }
            );

        const tournament = settings[0][1];
        const currentRound = settings[1][1];

        const pot = rows[0][0];
        const entrants = rows.slice(1);

        // Dashboard

        const tournamentEl = document.getElementById("tournament");
        const roundEl = document.getElementById("round");
        const potEl = document.getElementById("pot");
        const entrantsEl = document.getElementById("entrants");
        const activeEl = document.getElementById("active");

        if (tournamentEl) tournamentEl.textContent = tournament;
        if (roundEl) roundEl.textContent = currentRound;
        if (potEl) potEl.textContent = "£" + pot;
        if (entrantsEl) entrantsEl.textContent = entrants.length;

        const activeCount =
            entrants.filter(r => r[2] === "Active").length;

        if (activeEl) activeEl.textContent = activeCount;

        // Standings table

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
            }

            const row = document.createElement("tr");

            row.innerHTML = `
                <td>${r[1] || ""}</td>
                <td class="${statusClass}">
                    ${r[2] || ""}
                </td>
                <td>${r[4] || ""}</td>
                <td>${r[5] || ""}</td>
            `;

            standingsBody.appendChild(row);

        });

        // 180 leaderboard

        const picks = {};

        entrants.forEach(r => {

            const player = r[4];

            if (!player) return;

            picks[player] = (picks[player] || 0) + 1;

        });

        const leaderboardBody =
            document.querySelector("#leaderboard tbody");

        leaderboardBody.innerHTML = "";

        Object.entries(picks)
            .sort((a, b) => b[1] - a[1])
            .forEach(([player, count]) => {

                const row = document.createElement("tr");

                row.innerHTML = `
                    <td>${player}</td>
                    <td>${count}</td>
                `;

                leaderboardBody.appendChild(row);

            });
// Who picked who

const pickGroups = {};

entrants.forEach(r => {

    const entrantName = r[1];
    const roundPick = r[5];

    if (!roundPick) return;

    if (!pickGroups[roundPick]) {
        pickGroups[roundPick] = [];
    }

    pickGroups[roundPick].push(entrantName);

});

const pickedWhoBody =
    document.querySelector("#pickedWho tbody");

pickedWhoBody.innerHTML = "";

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