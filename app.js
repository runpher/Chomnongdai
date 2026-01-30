let allData = [];

const list = document.getElementById("list");
const search = document.getElementById("search");
const fileInput = document.getElementById("excelFile");

/* -------- LOAD SAVED DATA -------- */
const saved = localStorage.getItem("excelData");
if (saved) {
  allData = JSON.parse(saved);
  render(allData);
}

/* -------- RENDER -------- */
function render(rows) {
  list.innerHTML = "";

  let totalCount = 0;
  let totalRiel = 0;
  let totalDollar = 0;

  rows.forEach(r => {
    totalCount++;

    const amount = Number(r.amount) || 0;

    if (r.type.includes("រៀល")) {
      totalRiel += amount;
    }

    if (r.type.includes("ដុល្លារ")) {
      totalDollar += amount;
    }

    const div = document.createElement("div");
    div.className = "row";

    div.innerHTML = `
      <span>${r.no}</span>
      <span>${r.name}</span>
      <span>${r.from}</span>
      <span>${r.amount}</span>
      <span>${r.type}</span>
    `;

    list.appendChild(div);
  });

  /* UPDATE TOTALS */
  document.getElementById("totalCount").innerText = totalCount;
  document.getElementById("totalRiel").innerText = totalRiel.toLocaleString("km-KH");
  document.getElementById("totalDollar").innerText = totalDollar.toLocaleString("en-US");
}

/* -------- SEARCH -------- */
search.addEventListener("input", () => {
  const t = search.value.toLowerCase();

  const filtered = allData.filter(r =>
    r.name.toLowerCase().includes(t) ||
    r.from.toLowerCase().includes(t) ||
    r.type.toLowerCase().includes(t)
  );

  render(filtered);
});

/* -------- READ EXCEL B5:F2000 -------- */
fileInput.addEventListener("change", () => {
  const file = fileInput.files[0];
  if (!file) return;

  const reader = new FileReader();

  reader.onload = e => {
    const workbook = XLSX.read(
      new Uint8Array(e.target.result),
      { type: "array" }
    );

    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const rows = [];

    for (let r = 4; r <= 1999; r++) {
      const no     = sheet[XLSX.utils.encode_cell({ r, c: 1 })]?.v || "";
      const name   = sheet[XLSX.utils.encode_cell({ r, c: 2 })]?.v || "";
      const from   = sheet[XLSX.utils.encode_cell({ r, c: 3 })]?.v || "";
      const amount = sheet[XLSX.utils.encode_cell({ r, c: 4 })]?.v || "";
      const type   = sheet[XLSX.utils.encode_cell({ r, c: 5 })]?.v || "";

      if (!name && !from && !amount && !type) continue;

      rows.push({
        no: String(no),
        name: String(name),
        from: String(from),
        amount: String(amount),
        type: String(type)
      });
    }

    allData = rows;

    /* 💾 SAVE DATA */
    localStorage.setItem("excelData", JSON.stringify(allData));

    render(allData);
  };

  reader.readAsArrayBuffer(file);
});
