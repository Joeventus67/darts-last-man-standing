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

    document.getElementById("tournament").textContent =
        tournament;

    document.getElementById("round").textContent =
        currentRound;

    document.getElementById("pot").textContent =
        "£" + pot;

    document.getElementById("entrants").textContent =
        entrants.length;

 const activeCount =
    entrants.filter(r => r[2] === "Active").length;

const awaitingPaymentCount =
    entrants.filter(r => r[2] === "Awaiting payment").length;

const awaitingSelectionCount =
    entrants.filter(r => r[2] === "Awaiting selection").length;

document.getElementById("active").textContent =
    activeCount;

document.getElementById("awaitingPayment").textContent =
    awaitingPaymentCount;

document.getElementById("awaitingSelection").textContent =
    awaitingSelectionCount;

    const tbody =
        document.querySelector("#standings tbody");

    tbody.innerHTML = "";

    entrants.forEach(r => {

        const row = document.createElement("tr");
let statusClass = "";

if (r[2] === "Active")
    statusClass = "status-active";

if (r[2] === "Awaiting payment")
    statusClass = "status-payment";

if (r[2] === "Awaiting selection")
    statusClass = "status-selection";
        row.innerHTML = `
            <td>${r[1] || ""}</td>
<td class="${statusClass}">
    ${r[2] || ""}
</td>            <td>${r[4] || ""}</td>
            <td>${r[5] || ""}</td>
        `;

        tbody.appendChild(row);

    });
const picks = {};

entrants.forEach(r => {

    const player = r[4];

    if (!player) return;

    picks[player] = (picks[player] || 0) + 1;

});

const leaderboardBody =
    document.querySelector("#leaderboard tbody");

Object.entries(picks)
    .sort((a, b) => b[1] - a[1])
    .forEach(([player, count]) => {

        leaderboardBody.innerHTML += `
            <tr>
                <td>${player}</td>
                <td>${count}</td>
            </tr>
        `;

    });

})
.catch(error => {
    console.error(error);
    alert(error.message);
});