// 📌 Déclaration globale
let data = [];

// ✅ Chargement à l’ouverture de la page
window.onload = function () {
  let demandeur = sessionStorage.getItem('demandeur');
  if (!demandeur) {
    demandeur = prompt("Entrez votre nom (demandeur) :");
    sessionStorage.setItem('demandeur', demandeur);
  }

  const champDemandeur = document.getElementById('newDemandeur');
  if (champDemandeur) champDemandeur.value = demandeur;

  const btnAcces = document.getElementById("btnAcces");
  if (btnAcces) {
    btnAcces.addEventListener("click", function () {
      window.open("https://outlook.office.com", "_blank");
    });
  }
};

// ✅ Lecture du fichier Excel (navigateur)
document.getElementById("inputExcel").addEventListener("change", function (e) {
  const reader = new FileReader();
  reader.onload = function (e) {
    const fileData = new Uint8Array(e.target.result);
    const workbook = XLSX.read(fileData, { type: "array" });
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    data = XLSX.utils.sheet_to_json(sheet);
    afficherDonnees();
  };
  reader.readAsArrayBuffer(e.target.files[0]);
});

// ✅ Affichage dans le tableau
function afficherDonnees() {
  const table = document.getElementById("excelTable");
  const thead = table.querySelector("thead");
  const tbody = table.querySelector("tbody");
  thead.innerHTML = "";
  tbody.innerHTML = "";

  if (data.length === 0) return;

  const headers = ["PO", "STATUT", "Demandeur", "Ligne", "Machine", "Actions"];
  const headRow = document.createElement("tr");
  headers.forEach(header => {
    const th = document.createElement("th");
    th.textContent = header;
    headRow.appendChild(th);
  });
  thead.appendChild(headRow);

  data.forEach((item, index) => {
    const tr = document.createElement("tr");

    // 🔵 Couleur selon STATUT
    const statut = item["STATUT"]?.toUpperCase() || "";
    if (statut.includes("CLOTURE")) {
      tr.classList.add("statut-cloturee");
    } else if (statut.includes("ANNUL")) {
      tr.classList.add("statut-annulee");
    } else if (statut.startsWith("ATT") || statut.includes("EN ATTENTE")) {
      tr.classList.add("statut-en-attente");
    }

    tr.innerHTML = `
      <td>${item["PO#"] || item["PO"] || "—"}</td>
      <td>${item["STATUT"] || "—"}</td>
      <td>${item["Demandeur"] || "—"}</td>
      <td>${item["Ligne"] || "—"}</td>
      <td>${item["Machine"] || "—"}</td>
      <td><button class="btn-toggle" onclick="toggleDetails(${index})">Afficher +</button></td>
    `;
    tbody.appendChild(tr);

    const detailRow = document.createElement("tr");
    detailRow.classList.add("details-row");
    detailRow.style.display = "none";
    detailRow.innerHTML = `
      <td colspan="6">
        <strong>Description:</strong> ${item["Déscription"] || "—"}<br>
        <strong>Désignation technique:</strong> ${item["Désignation technique"] || "—"}<br>
        <strong>QTE:</strong> ${item["QTE"] || "—"}<br>
        <strong>SAP Code:</strong> ${item["SAP Code"] || "—"}<br>
        <strong>Criticité:</strong> ${item["CRITICITE"] || "—"}<br>
        <strong>Commentaire:</strong> ${item["Commentaire"] || "—"}
      </td>
    `;
    tbody.appendChild(detailRow);
  });
}

// ✅ Toggle afficher/masquer détails
function toggleDetails(index) {
  const tbody = document.getElementById("excelTable").querySelector("tbody");
  const detailRows = tbody.querySelectorAll(".details-row");
  const detailRow = detailRows[index];
  const isVisible = detailRow.style.display === "table-row";
  detailRow.style.display = isVisible ? "none" : "table-row";
}

// ✅ Export CSV
function exporterExcel() {
  if (data.length === 0) {
    alert("Aucune donnée à exporter.");
    return;
  }
  const headers = Object.keys(data[0]);
  let csvContent = "data:text/csv;charset=utf-8," + headers.join(";") + "\n";
  data.forEach(d => {
    const row = headers.map(h => `"${d[h] ?? ''}"`);
    csvContent += row.join(";") + "\n";
  });
  const encodedUri = encodeURI(csvContent);
  const link = document.createElement("a");
  link.setAttribute("href", encodedUri);
  link.setAttribute("download", "suivi_demandes.csv");
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
}

// ✅ Envoi email via Outlook
function envoyerEmailDA() {
  const destinataire = "Azeddine.Elhandaz@agc.com";
  const sujet = encodeURIComponent("Validation de la DA demandée");
  const corps = encodeURIComponent("Bonjour,\n\nJe vous contacte pour demander une validation de la Demande d'Achat (DA) N° .........\n\nMerci de bien vouloir vérifier les informations.\n\nCordialement,\nSAMYA AMEZIANE");
  window.location.href = `mailto:${destinataire}?subject=${sujet}&body=${corps}`;
}
