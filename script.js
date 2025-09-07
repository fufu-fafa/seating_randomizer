document.getElementById("debugToggle").addEventListener("change", function(e) {
  const debugSection = document.getElementById("debug-section");
  debugSection.style.display = e.target.checked ? "block" : "none";
});

document.getElementById("upload").addEventListener("change", handleFile, false);

function handleFile(event) {
  const file = event.target.files[0];
  const reader = new FileReader();

  reader.onload = function(e) {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });

    const firstSheet = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheet];
    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

    // Build table
    let table = "<table>";
    rows.forEach((row, i) => {
      table += "<tr>";
      row.forEach(cell => {
        table += i === 0
          ? `<th>${cell ?? ""}</th>`
          : `<td>${cell ?? ""}</td>`;
      });
      table += "</tr>";
    });
    table += "</table>";
    document.getElementById("table-container").innerHTML = table;

    if (rows.length > 0) {
      const headers = rows[0];
      const var1Index = headers.indexOf("Nama Siswa");
      const var2Index = headers.indexOf("Kursi");

      if (var1Index !== -1 && var2Index !== -1) {
        const dataRows = rows.slice(1).map(r => [...r]);
        let maxKursi = Math.max(0, ...dataRows.map(r => parseInt(r[var2Index]) || 0));
        let unassigned = dataRows.filter(r => (parseInt(r[var2Index]) || 0) === 0);

        // Shuffle unassigned
        for (let i = unassigned.length - 1; i > 0; i--) {
          const j = Math.floor(Math.random() * (i + 1));
          [unassigned[i], unassigned[j]] = [unassigned[j], unassigned[i]];
        }

        // Assign in pairs
        while (unassigned.length > 0) {
          maxKursi++;
          const first = unassigned.pop();
          first[var2Index] = maxKursi;
          if (unassigned.length > 0) {
            const second = unassigned.pop();
            second[var2Index] = maxKursi;
          }
        }

        // Rebuild CSV
        const csvRows = [["Nama Siswa", "Kursi"]];
        dataRows.forEach(r => csvRows.push([r[var1Index], r[var2Index]]));
        const csvString = csvRows.map(r => r.join(",")).join("\n");

        // Output
        if (csvString.length < 200) {
          document.getElementById("user-input").style.display = "block";
          document.getElementById("csvInput").style.display = "none";
          document.getElementById("user-input").value = csvString;
        } else {
          document.getElementById("user-input").style.display = "none";
          document.getElementById("csvInput").style.display = "block";
          document.getElementById("csvInput").value = csvString;
        }
        rerandomize();
      } else {
        document.getElementById("user-input").value = "format xlsx salah";
      }
    }
  };

  reader.readAsArrayBuffer(file);
}

function parseCSV(text) {
  const lines = text.trim().split("\n");
  return lines.slice(1).map(line => {
    const [personName, tableIdx] = line.split(",");
    return { personName: personName.trim(), tableIdx: tableIdx.trim() };
  });
}

function groupByTable(data) {
  return data.reduce((tables, item) => {
    (tables[item.tableIdx] ||= []).push(item.personName);
    return tables;
  }, {});
}

function renderCards(data) {
  const grid = document.getElementById("cardGrid");
  grid.innerHTML = "";
  const tables = groupByTable(data);

  Object.entries(tables).forEach(([tableIdx, persons]) => {
    const card = document.createElement("div");
    card.className = "card";
    persons.forEach(p => {
      const div = document.createElement("div");
      div.className = "person";
      div.textContent = p;
      card.appendChild(div);
    });
    grid.appendChild(card);
  });
}

function refresh() {
  const text = document.getElementById("csvInput").value;
  const data = parseCSV(text);
  renderCards(data);

  const row = document.getElementById("maxRow").value || 1;
  document.getElementById("cardGrid").style.gridTemplateColumns = `repeat(${row}, 1fr)`;
}

function rerandomize() {
  const text = document.getElementById("csvInput").value;
  const data = parseCSV(text);
  const tables = groupByTable(data);
  const tableIds = Object.keys(tables);

  for (let i = tableIds.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [tableIds[i], tableIds[j]] = [tableIds[j], tableIds[i]];
  }

  const newCsvRows = [["Nama Siswa", "Kursi"]];
  tableIds.forEach((oldTableId, newIdx) => {
    const newKursi = newIdx + 1;
    tables[oldTableId].forEach(person => {
      newCsvRows.push([person, newKursi]);
    });
  });

  // Build new CSV string
  const csvString = newCsvRows.map(r => r.join(",")).join("\n");
  document.getElementById("csvInput").value = csvString;

  refresh();
}