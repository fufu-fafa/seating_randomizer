function copyShareLink() {
  const input = document.getElementById('shareUrl');
  if (!input || !input.value) {
    alert('No shareable link available yet. Generate or upload a seating first.');
    return;
  }
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(input.value).then(() => {
      alert('Share link copied to clipboard');
    }).catch(() => {
      input.select();
      document.execCommand('copy');
      alert('Share link copied to clipboard');
    });
  } else {
    input.select();
    document.execCommand('copy');
    alert('Share link copied to clipboard');
  }
}

function openShareLink() {
  const input = document.getElementById('shareUrl');
  if (!input || !input.value) {
    alert('No shareable link available yet. Generate or upload a seating first.');
    return;
  }
  window.open(input.value, '_blank');
}

function compressCSVForQuery(csv) {
  if (window.LZString && LZString.compressToEncodedURIComponent) {
    return LZString.compressToEncodedURIComponent(csv);
  }
  return encodeURIComponent(csv);
}

function decompressCSVFromQuery(param) {
  if (window.LZString && LZString.decompressFromEncodedURIComponent) {
    const maybe = LZString.decompressFromEncodedURIComponent(param);
    if (maybe !== null) return maybe;
  }
  try {
    return decodeURIComponent(param);
  } catch (err) {
    return null;
  }
}

document.getElementById("upload").addEventListener("change", handleFile, false);
document.getElementById("debugToggle").addEventListener("change", function(e) {
  const debugSection = document.getElementById("debug-section");
  debugSection.style.display = e.target.checked ? "block" : "none";
});
let originalData = null;

function processRows(rows) {
  if (rows.length === 0) return;

  const headers = rows[0];
  const var1Index = headers.indexOf("Nama Siswa");
  const var2Index = headers.indexOf("Kursi");

  if (var1Index === -1 || var2Index === -1) {
    document.getElementById("user-input").value = "format xlsx salah";
    return;
  }

  const dataRows = rows.slice(1).map(r => [...r]);
  let maxKursi = Math.max(0, ...dataRows.map(r => parseInt(r[var2Index]) || 0));
  let unassigned = dataRows.filter(r => (parseInt(r[var2Index]) || 0) === 0);

  for (let i = unassigned.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [unassigned[i], unassigned[j]] = [unassigned[j], unassigned[i]];
  }

  let solo = null;
  if (unassigned.length % 2 === 1) {
    const soloIndex = Math.floor(Math.random() * unassigned.length);
    solo = unassigned.splice(soloIndex, 1)[0];
  }

  while (unassigned.length > 0) {
    maxKursi++;
    const first = unassigned.pop();
    first[var2Index] = maxKursi;
    const second = unassigned.pop();
    second[var2Index] = maxKursi;
  }

  if (solo) {
    maxKursi++;
    solo[var2Index] = maxKursi;
  }

  const groups = {};
  dataRows.forEach(r => {
    const kursi = r[var2Index];
    if (!groups[kursi]) groups[kursi] = [];
    groups[kursi].push(r);
  });

  const groupArr = Object.values(groups);

  for (let i = groupArr.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [groupArr[i], groupArr[j]] = [groupArr[j], groupArr[i]];
  }

  let newKursi = 1;
  groupArr.forEach(group => {
    group.forEach(r => r[var2Index] = newKursi);
    newKursi++;
  });

  const csvRows = [["Nama Siswa", "Kursi"]];
  dataRows.forEach(r => csvRows.push([r[var1Index], r[var2Index]]));
  const csvString = csvRows.map(r => r.join(",")).join("\n");

  document.getElementById("csvInput").style.display = "block";
  document.getElementById("csvInput").value = csvString;
  refresh();
}

function handleFile(event) {
  const file = event.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = function(e) {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });
    const firstSheet = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheet];
    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

    originalData = rows;

    let table = "<table>";
    rows.forEach((row, i) => {
      table += "<tr>";
      row.forEach(cell => {
        table += i === 0 ? `<th>${cell ?? ""}</th>` : `<td>${cell ?? ""}</td>`;
      });
      table += "</tr>";
    });
    table += "</table>";
    document.getElementById("table-container").innerHTML = table;

    try {
      const csvString = rows.map(r => r.join(",")).join("\n");
      const encoded = compressCSVForQuery(csvString);
      const baseUrl = window.location.origin + window.location.pathname;
      const shareUrl = `${baseUrl}#csv=${encoded}`;
      console.log(shareUrl);
      const shareInput = document.getElementById("shareUrl");
      if (shareInput) shareInput.value = shareUrl;
    } catch (err) {
      console.error("Error generating shareable link:", err);
    }

    processRows(rows);
  };
  reader.readAsArrayBuffer(file);
}

function rerandomize() {
  if (!originalData) {
    alert("Upload an XLSX file first!");
    return;
  }

  const rowsCopy = originalData.map(r => [...r]);
  processRows(rowsCopy);
}

function parseCSV(text) {
  const lines = text.trim().split("\n");
  const headers = lines[0].split(",").map(h => h.trim());
  const var1Index = headers.indexOf("Nama Siswa");
  const var2Index = headers.indexOf("Kursi");

  return lines.slice(1).map(line => {
    const cols = line.split(",");
    return {
      personName: cols[var1Index]?.trim() || "",
      tableIdx: cols[var2Index]?.trim() || ""
    };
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

function loadCSVFromHash() {
  const hash = window.location.hash;
  if (!hash.startsWith("#csv=")) return;

  const csvParam = hash.slice(5);
  try {
    const decodedCSV = decompressCSVFromQuery(csvParam);
    if (!decodedCSV) throw new Error("Unable to decode CSV from hash");

    const shareInput = document.getElementById("shareUrl");
    if (shareInput) {
      shareInput.value = window.location.href;
    }

    const rows = decodedCSV
      .trim()
      .split("\n")
      .map(line => line.split(",").map(cell => cell.trim()));

    originalData = rows;

    let table = "<table>";
    rows.forEach((row, i) => {
      table += "<tr>";
      row.forEach(cell => {
        table += i === 0 ? `<th>${cell ?? ""}</th>` : `<td>${cell ?? ""}</td>`;
      });
      table += "</tr>";
    });
    table += "</table>";
    document.getElementById("table-container").innerHTML = table;

    processRows(rows);
  } catch (err) {
    console.error("Invalid CSV in hash:", err);
    document.getElementById("user-input").value = "Invalid CSV format in hash";
  }
}

window.addEventListener("DOMContentLoaded", () => {
  loadCSVFromHash();
});
