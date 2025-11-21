document.getElementById("excelFile").addEventListener("change", function (e) {
  const file = e.target.files[0];
  if (!file) {
    alert("Nessun file selezionato");
    return;
  }
  alert("File selezionato: " + file.name);
});

document.getElementById('excelFile').addEventListener('change', function (e) {
  const file = e.target.files[0];
  const reader = new FileReader();

  reader.onload = function (e) {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: 'array' });
console.log("Foglio 'Orari e Risultati' trovato:", workbook.Sheets["Orari e Risultati"]);


    // === Giocatori ===
// === Giocatori ===
const sheetGiocatori = workbook.Sheets["Giocatori"];
const giocatori = XLSX.utils.sheet_to_json(sheetGiocatori, { raw: false }); // <-- forza formattazione visiva

const tbody = document.getElementById("giocatori-body");
tbody.innerHTML = "";

giocatori.forEach((row, index) => {
  const nome = row["Nome Giocatore"];
  const raw = row["% Partecipazione"];

  if (nome && raw !== undefined) {
    let perc = typeof raw === "number"
      ? raw
      : parseFloat(String(raw).replace(/[^0-9.,]/g, '').replace(',', '.'));

    // 🔧 Normalizza solo se il valore è < 10 (es. 0.83 o 8.3)
    if (perc <= 10) {
      perc = perc <= 1 ? perc * 100 : perc;
    }

    const percText = Math.round(perc) + "%";

    // === Costruzione riga HTML ===
    const tr = document.createElement("tr");

    // Classificazione visiva
    const ratio = perc / 100;
    if (ratio === 1) tr.className = "full";
    else if (ratio >= 0.75) tr.className = "high";
    else if (ratio >= 0.5) tr.className = "medium";
    else if (ratio > 0) tr.className = "low";
    else tr.className = "zero";

    // Celle
    const tdIndex = document.createElement("td");
    tdIndex.textContent = index + 1;

    const tdNome = document.createElement("td");
    tdNome.textContent = nome;

    const tdPerc = document.createElement("td");
    tdPerc.textContent = percText;

    // Aggiunta alla tabella
    tr.appendChild(tdIndex);
    tr.appendChild(tdNome);
    tr.appendChild(tdPerc);
    tbody.appendChild(tr);
  }
});


    // === Tornei ===
    const sheetTornei = workbook.Sheets["Tornei"];
    const tornei = XLSX.utils.sheet_to_json(sheetTornei);
    const torneiList = document.getElementById("tornei-list");
    torneiList.innerHTML = "";

tornei.forEach(t => {
  if (t["Nome Torneo"] && t["Data"] && t["Stato"]) {
 const statoOriginale = t["Stato"].toLowerCase();
const stato = statoOriginale === "forse" ? "Pianificato" : "Confermato";
const classeStato = statoOriginale === "forse" ? "pianificato" : "confermato";

const div = document.createElement("div");
div.className = `torneo ${classeStato}`;

const rawDate = t["Data"];
const data = typeof rawDate === "number"
  ? XLSX.SSF.format("dd/mm/yyyy", rawDate)
  : rawDate;

div.innerHTML = `<strong>${t["Nome Torneo"]}</strong><br/>📅 ${data} – ${stato}`;
torneiList.appendChild(div);

  }
});


    // === Risultati ===
    const sheetRisultati = workbook.Sheets["Orari e Risultati"];
    const risultati = XLSX.utils.sheet_to_json(sheetRisultati);
    const tbodyRisultati = document.getElementById("risultati-body");
    tbodyRisultati.innerHTML = "";

    let lastTorneo = null;
    let lastDate = null;
    let vittorie = 0;
    let pareggi = 0;
    let sconfitte = 0;


    risultati.forEach(r => {
  // Normalizza le chiavi rimuovendo spazi invisibili
  const rNorm = {};
  Object.keys(r).forEach(k => rNorm[k.trim()] = r[k]);

  const colonne = Object.keys(rNorm);
  if (!colonne.includes("Torneo") || !colonne.includes("Partita")) {
    console.warn("Riga ignorata (colonne mancanti):", colonne);
    return;
  }

  const torneo = rNorm["Torneo"] || "";
  const rawDate = rNorm["Data"];
  const data = typeof rawDate === "number" ? XLSX.SSF.format("dd/mm/yyyy", rawDate) : (rawDate || "");
  const partita = rNorm["Partita"] || "";
  const risultato = rNorm["Risultato"] || "";
  const orario = typeof rNorm["Orario"] === "number" ? XLSX.SSF.format("hh:mm:ss", rNorm["Orario"]) : (rNorm["Orario"] || "");
  const campo = rNorm["Campo"] || "";
  const tipoPartita = campo.trim().toLowerCase() === "peveragno" ? "🏠" : "🚗";


      // 📌 Intestazione torneo
      if (torneo && torneo !== lastTorneo) {
        const torneoRow = document.createElement("tr");
        torneoRow.className = "torneo-header";
        torneoRow.innerHTML = `<td colspan="5">📌 <strong>${torneo}</strong></td>`;
        tbodyRisultati.appendChild(torneoRow);
        lastTorneo = torneo;
        lastDate = null;
      }

     const match = risultato.match(/^(\d+)-(\d+)$/);
const showDate = data !== lastDate ? data : "";
lastDate = data;

const tr = document.createElement("tr");

// Classifica la riga
if (match && partita.toLowerCase().includes("bisalta")) {
  const [_, golBisalta, golAvversario] = match.map(Number);
  if (golBisalta > golAvversario) {
    tr.className = "vittoria";
    vittorie++;
  } else if (golBisalta === golAvversario) {
    tr.className = "pareggio";
    pareggi++;
  } else {
    tr.className = "sconfitta";
    sconfitte++;
  }
} else {
  tr.className = "info-row"; // ✅ anche se non c'è risultato
}

// Celle
const tdData = document.createElement("td");
tdData.textContent = showDate;
tdData.setAttribute("data-label", "Data");

const tdTipo = document.createElement("td");
tdTipo.textContent = tipoPartita;
tdTipo.setAttribute("data-label", "📍");

const tdPartita = document.createElement("td");
tdPartita.textContent = partita;
tdPartita.setAttribute("data-label", "Partita");

const tdRisultato = document.createElement("td");
tdRisultato.textContent = match ? risultato : ""; // ✅ vuoto se non c'è risultato
tdRisultato.setAttribute("data-label", "Risultato");

const tdOrario = document.createElement("td");
tdOrario.textContent = orario;
tdOrario.setAttribute("data-label", "Orario");

const tdCampo = document.createElement("td");
tdCampo.textContent = campo;
tdCampo.setAttribute("data-label", "Campo");

// Aggiungi celle alla riga
tr.appendChild(tdTipo);
tr.appendChild(tdData);
tr.appendChild(tdPartita);
tr.appendChild(tdRisultato);
tr.appendChild(tdOrario);
tr.appendChild(tdCampo);

// Aggiungi riga alla tabella
tbodyRisultati.appendChild(tr);

    });
// === Riepilogo Risultati Bisalta ===
const riepilogoContainer = document.getElementById("riepilogo-stats");
if (riepilogoContainer) {
  const totale = vittorie + pareggi + sconfitte;
  const riepilogo = `
    <ul>
      <li>✅ <strong>Vittorie:</strong> ${vittorie} (${((vittorie / totale) * 100).toFixed(1)}%)</li>
      <li>➖ <strong>Pareggi:</strong> ${pareggi} (${((pareggi / totale) * 100).toFixed(1)}%)</li>
      <li>❌ <strong>Sconfitte:</strong> ${sconfitte} (${((sconfitte / totale) * 100).toFixed(1)}%)</li>
      <li><strong>Totale partite:</strong> ${totale}</li>
    </ul>
  `;
  riepilogoContainer.innerHTML = riepilogo;
}


document.getElementById("data-esportazione").textContent = new Date().toLocaleDateString("it-IT");
const dataSpan = document.getElementById("data-esportazione");
if (dataSpan) {
  dataSpan.textContent = new Date().toLocaleDateString("it-IT");
}

  };

  reader.readAsArrayBuffer(file);
});
const opt = {
  margin:       0.5,
  filename:     'dashboard.pdf',
  image:        { type: 'jpeg', quality: 1 },
  html2canvas:  { scale: 2, useCORS: true },
  jsPDF:        { unit: 'in', format: 'a4', orientation: 'portrait' }
};

window.addEventListener("DOMContentLoaded", function () {
fetch('https://docs.google.com/spreadsheets/d/1uFIS1LhDuSvJv-eD8LfvFoRnfnJdV4V0/gviz/tq?tqx=out:csv&gid=381470691')
  .then(response => response.text())
  .then(csvText => {
    const parsed = Papa.parse(csvText, {
      header: true,
      skipEmptyLines: true,
      transformHeader: h => h.trim()
    });

    const rows = parsed.data;
    const tbody = document.getElementById("giocatori-body");
    tbody.innerHTML = "";

    rows.forEach((row, index) => {
      const nome = row["Nome Giocatore"];
      const percRaw = row["% Partecipazione"];

      if (!nome || percRaw === undefined || percRaw === "") return;

      const perc = typeof percRaw === "number"
        ? percRaw
        : parseFloat(String(percRaw).replace(/[^0-9.,]/g, '').replace(',', '.'));

      const tr = document.createElement("tr");

      if (perc === 1) tr.className = "full";
      else if (perc >= 0.75) tr.className = "high";
      else if (perc >= 0.5) tr.className = "medium";
      else if (perc > 0) tr.className = "low";
      else tr.className = "zero";

      tr.innerHTML = `
        <td>${row["ID"] || index + 1}</td>
        <td>${nome}</td>
        <td>${Math.round(perc * 1)}%</td>
      `;
      tbody.appendChild(tr);
    });
  });


// === Carica Tornei da Google Sheets ===
fetch('https://docs.google.com/spreadsheets/d/1uFIS1LhDuSvJv-eD8LfvFoRnfnJdV4V0/gviz/tq?tqx=out:csv&gid=752885364')
  .then(response => response.text())
  .then(csvText => {
    const parsed = Papa.parse(csvText, { header: true });
const rows = parsed.data;
    const torneiList = document.getElementById("tornei-list");
    torneiList.innerHTML = "";

rows.forEach((riga) => {
  const rNorm = {};
  Object.keys(riga).forEach(k => rNorm[k.trim()] = riga[k]);

  const nome = rNorm["Nome Torneo"];
  const data = rNorm["Data"];
  const statoOriginale = rNorm["Stato"]?.trim().toLowerCase();

  if (!nome || !data || !statoOriginale) return;
  if (statoOriginale !== "confermato" && statoOriginale !== "forse") return;

  const stato = statoOriginale === "forse" ? "Pianificato" : "Confermato";
  const classeStato = statoOriginale === "forse" ? "pianificato" : "confermato";

  const div = document.createElement("div");
  div.className = `torneo ${classeStato}`;
  div.innerHTML = `<strong>${nome}</strong><br/>📅 ${data} – ${stato}`;
  torneiList.appendChild(div);
});

  });

fetch('https://docs.google.com/spreadsheets/d/1uFIS1LhDuSvJv-eD8LfvFoRnfnJdV4V0/gviz/tq?tqx=out:csv&gid=532993446')
  .then(response => response.text())
  .then(csvText => {
    const parsed = Papa.parse(csvText, { header: true });
const rows = parsed.data;
    const tbodyRisultati = document.getElementById("risultati-body");
    tbodyRisultati.innerHTML = "";

    let lastTorneo = null;
    let lastDate = null;
    let vittorie = 0, pareggi = 0, sconfitte = 0;

   rows.forEach((riga) => {
  const rNorm = {};
  Object.keys(riga).forEach(k => rNorm[k.trim()] = riga[k]);

  const torneo = rNorm["Torneo"];
  const data = rNorm["Data"];
  const partita = rNorm["Partita"];
  const risultato = rNorm["Risultato"];
  const orario = rNorm["Orario"];
  const campo = rNorm["Campo"];
  if (!torneo || !partita || !campo) return;
  const convocati = rNorm["Convocati"] || "";


  const tipoPartita = campo.toLowerCase() === "peveragno" ? "🏠" : "🚗";

  if (torneo !== lastTorneo) {
    const torneoRow = document.createElement("tr");
    torneoRow.className = "torneo-header";
    torneoRow.innerHTML = `<td colspan="6">📌 <strong>${torneo}</strong></td>`;
    tbodyRisultati.appendChild(torneoRow);
    lastTorneo = torneo;
    lastDate = null;
  }

  const match = risultato?.match(/^(\d+)-(\d+)$/);
  const showDate = data !== lastDate ? data : "";
  lastDate = data;

  const tr = document.createElement("tr");
  if (match && partita.toLowerCase().includes("bisalta")) {
    const [_, golBisalta, golAvversario] = match.map(Number);
    if (golBisalta > golAvversario) { tr.className = "vittoria"; vittorie++; }
    else if (golBisalta === golAvversario) { tr.className = "pareggio"; pareggi++; }
    else { tr.className = "sconfitta"; sconfitte++; }
  } else {
    tr.className = "info-row";
  }

  tr.innerHTML = `
    <td>${tipoPartita}</td>
    <td>${showDate}</td>
    <td>${partita}</td>
    <td>${match ? risultato : ""}</td>
    <td>${orario}</td>
    <td>${campo}</td>
  `;
tr.dataset.convocati = convocati;
tr.style.cursor = "pointer";
tr.addEventListener("click", () => {
  const popup = document.getElementById("popup-convocati");
  const list = document.getElementById("popup-convocati-list");
  const info = `
<strong>Partita:</strong> ${partita}<br>
<strong>Campo:</strong> ${campo}<br>
<strong>Orario:</strong> ${orario}<br><br>
<strong>Convocati:</strong>
`;

  if (convocati.trim()) {
    // Mostra come elenco puntato
    const nomi = convocati.split(",").map(n => n.trim()).filter(n => n);
    list.innerHTML = "<ul>" + nomi.map(n => `<li>${n}</li>`).join("") + "</ul>";
  } else {
    list.textContent = "Nessun convocato inserito per questa partita.";
  }

  popup.classList.remove("hidden");
});


// ✅ fuori dal click, aggiungi la riga alla tabella
tbodyRisultati.appendChild(tr);
}); 


    // === Riepilogo finale ===
    const totale = vittorie + pareggi + sconfitte;
    const riepilogoContainer = document.getElementById("riepilogo-stats");
    riepilogoContainer.innerHTML = `
      <ul>
        <li>✅ <strong>Vittorie:</strong> ${vittorie} (${((vittorie / totale) * 100).toFixed(1)}%)</li>
        <li>➖ <strong>Pareggi:</strong> ${pareggi} (${((pareggi / totale) * 100).toFixed(1)}%)</li>
        <li>❌ <strong>Sconfitte:</strong> ${sconfitte} (${((sconfitte / totale) * 100).toFixed(1)}%)</li>
        <li><strong>Totale partite:</strong> ${totale}</li>
      </ul>
    `;
  });

  document.getElementById("exportPDF").addEventListener("click", function () {
    console.log("Bottone PDF cliccato");
    const element = document.getElementById("contenuto-da-esportare");
    html2pdf().set(opt).from(element).save();
  });
  document.getElementById("exportRisultati").addEventListener("click", () => {
    const sezione = document.getElementById("risultati");
    html2pdf().set(opt).from(sezione).save("risultati.pdf");
  });

  document.getElementById("exportGiocatori").addEventListener("click", () => {
    const sezione = document.getElementById("giocatori");
    html2pdf().set(opt).from(sezione).save("partecipazione.pdf");
  });
document.getElementById("popup-close").addEventListener("click", () => {
  document.getElementById("popup-convocati").classList.add("hidden");
});
});



