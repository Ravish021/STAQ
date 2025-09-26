let studentData = null;


window.addEventListener("load", () => {
  loadExcel(); 
});

const loadExcel = () => {
  showLoading(true);

  fetch("data.xlsx")
    .then(res => {
      if (!res.ok) throw new Error(" Failed to load Excel");
      return res.arrayBuffer(); 
    })
    .then(buffer => {
      const workbook = XLSX.read(buffer, { type: "array" }); //
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      studentData = XLSX.utils.sheet_to_json(sheet);
      console.log(" Excel loaded:", studentData.length, "records");
    })
    .catch(err => {
      console.error(err);
      showMessage(" Error loading student data", "error");
    })
    .finally(() => showLoading(false));
};

// Search student
const searchStudent = () => {
  const enroll = document.getElementById("enrollmentNumber").value.trim();

  if (!enroll) return showMessage("Please enter enrollment number", "error");
  if (!studentData) return showMessage(" Data is still loading...", "error");

  showLoading(true);

  setTimeout(() => {
    const student = studentData.find(
      s => String(s.enrollmentNumber).toLowerCase() === enroll.toLowerCase()
    );

    if (student) {
      showStudent(student);
    } else {
      showMessage(`No record found for: ${enroll}`, "error");
    }

    showLoading(false);
  }, 2000);
};

// Show student details
const showStudent = (student) => {
  const html = `
    <div class="field">
      <span class="label">Full Name:</span>
      <span class="value">${student["Full Name"] || "N/A"}</span>
    </div>
    <div class="field">
      <span class="label">Program:</span>
      <span class="value">${student["PROGRAM"] || "N/A"}</span>
    </div>
    <div class="field">
      <span class="label">Course:</span>
      <span class="value">${student["COURSE"] || "N/A"}</span>
    </div>
    <div class="field">
      <span class="label">Campus:</span>
      <span class="value">${student["Campus"] || "N/A"}</span>
    </div>
    <div class="field">
      <span class="label">Email:</span>
      <span class="value">${student["Official Email"] || "N/A"}</span>
    </div>
  `;
  showMessage(html, "success");
};

// Reset form
const resetForm = () => {
  document.getElementById("enrollmentNumber").value = "";
  const resultContainer = document.getElementById("resultContainer");
  resultContainer.innerHTML = "";
  resultContainer.style.display = "none";
  resultContainer.className = "result-container";
  document.querySelector(".reset-btn").style.display = "none";
};

// show loading
const showLoading = (show) => {
  document.querySelector(".loading").style.display = show ? "inline-block" : "none";
};

// show message in container
const showMessage = (msg, type) => {
  const box = document.getElementById("resultContainer");
  box.style.display = "block";
  box.className = `result-container ${type}-state`;
  box.innerHTML = msg;
  document.querySelector(".reset-btn").style.display = "inline-block";
};
