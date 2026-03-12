let facultyDetails = [], facultyAvailability = [], roomData = [], availableDates = [];

document.getElementById("facultyFile").addEventListener("change", (e) => {
  const reader = new FileReader();
  reader.onload = (event) => {
    try {
      facultyDetails = JSON.parse(event.target.result);
      alert("✅ Faculty details loaded.");
    } catch {
      alert("❌ Invalid JSON file.");
    }
  };
  reader.readAsText(e.target.files[0]);
});

document.getElementById("availabilityFile").addEventListener("change", (e) => {
  const reader = new FileReader();
  reader.onload = (evt) => {
    const wb = XLSX.read(new Uint8Array(evt.target.result), { type: "array" });
    const data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
    facultyAvailability = data;
    availableDates = Object.keys(data[0]).filter(k => k.toLowerCase() !== "name");
    const sel = document.getElementById("dateSelector");
    sel.innerHTML = '<option value="" disabled selected>Select a date</option>';
    availableDates.forEach(date => {
      const opt = document.createElement("option");
      opt.value = date;
      opt.textContent = date;
      sel.appendChild(opt);
    });
    alert("✅ Faculty availability loaded.");
  };
  reader.readAsArrayBuffer(e.target.files[0]);
});

document.getElementById("roomFileInput").addEventListener("change", (e) => {
  const reader = new FileReader();
  reader.onload = (evt) => {
    const wb = XLSX.read(new Uint8Array(evt.target.result), { type: "array" });
    roomData = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
    alert("✅ Room data loaded.");
  };
  reader.readAsArrayBuffer(e.target.files[0]);
});

document.getElementById("assignBtn").addEventListener("click", () => {
  const date = document.getElementById("dateSelector").value;
  if (!date) return alert("⚠️ Please select an exam date.");

  const availableNames = facultyAvailability
    .filter(row => row[date]?.toLowerCase() === "yes")
    .map(row => row.name.trim().toLowerCase());

  let pool = facultyDetails.filter(f =>
    availableNames.includes(f.name.trim().toLowerCase())
  );

  const assigned = new Set();

  const blocks = [...new Set(roomData.map(r => r["Room Number"].charAt(0)))];

  const fill = (id, rows) => {
    const body = document.getElementById(id).querySelector("tbody");
    body.innerHTML = "";
    rows.forEach(r => {
      const tr = document.createElement("tr");
      r.forEach(cell => {
        const td = document.createElement("td");
        td.textContent = cell;
        tr.appendChild(td);
      });
      body.appendChild(tr);
    });
  };

  const floorRows = blocks.map((b, i) => {
    const p = pool.pop();
    if (p) assigned.add(p.name);
    return [i + 1, b, p?.name || "N/A"];
  });
  fill("floorInchargeTable", floorRows);

  const attRows = blocks.map((b, i) => {
    const p = pool.pop();
    if (p) assigned.add(p.name);
    return [i + 1, b, p?.name || "N/A"];
  });
  fill("attendanceTable", attRows);

  const invRows = roomData.map((room, i) => {
    const p1 = pool.pop(); if (p1) assigned.add(p1.name);
    const p2 = room["Seating Capacity"] > 28 ? pool.pop() : null;
    if (p2) assigned.add(p2.name);
    return [i + 1, room["Room Number"], p1?.name || "N/A", p2?.name || "-"];
  });
  fill("invigilationTable", invRows);

  const remRows = facultyDetails.filter(f =>
    availableNames.includes(f.name.trim().toLowerCase()) && !assigned.has(f.name)
  ).map((f, i) => [i + 1, f.name, f.department || ""]);
  fill("remainingFacultyTable", remRows);

  alert("✅ Duties assigned!");
});

// Refresh
document.getElementById("refreshAssignmentsButton").addEventListener("click", () => {
  ["invigilationTable", "floorInchargeTable", "attendanceTable", "remainingFacultyTable"]
    .forEach(id => document.getElementById(id).querySelector("tbody").innerHTML = "");
  alert("🔄 Assignments cleared.");
});

// Download PDF
document.getElementById("downloadPdfButton").addEventListener("click", async () => {
  const { jsPDF } = window.jspdf;
  const pdf = new jsPDF("p", "pt", "a4");
  const container = document.querySelector(".container");

  await html2canvas(container).then(canvas => {
    const imgData = canvas.toDataURL("image/png");
    const imgProps = pdf.getImageProperties(imgData);
    const pdfWidth = pdf.internal.pageSize.getWidth();
    const pdfHeight = (imgProps.height * pdfWidth) / imgProps.width;
    pdf.addImage(imgData, "PNG", 0, 0, pdfWidth, pdfHeight);
    pdf.save("invigilation_duties.pdf");
  });
});
