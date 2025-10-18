/* Rewritten quiz script
   - Score displayed in top bar (only updated after Submit)
   - Questions are shuffled BEFORE numbering (when randomize)
   - Options are shuffled per question
   - Sidebar tiles have visible colors in dark mode
*/

let quizData = [];

const quizContainer = document.getElementById("quiz-container");
const fileInput = document.getElementById("excel-file");
const loadBtn = document.getElementById("load-btn");
const questionList = document.getElementById("question-list");
const scoreDisplay = document.getElementById("score-display");
const scrollTopBtn = document.getElementById("scroll-top");

// Load quiz
loadBtn.addEventListener("click", () => {
  const file = fileInput.files[0];
  if (!file) return alert("Please select an Excel file first.");

  const reader = new FileReader();
  reader.onload = (e) => {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });

    // build list
    let list = rows.slice(1).map((r, i) => {
      const originalOptions = [
        { key: "a", text: r[2] ?? "" },
        { key: "b", text: r[3] ?? "" },
        { key: "c", text: r[4] ?? "" },
        { key: "d", text: r[5] ?? "" }
      ];
      const correctKey = (r[6] ?? "").toString().trim().toLowerCase();

      // shuffle options and map new correct label
      const shuffledOptions = shuffleArray([...originalOptions]);
      const newCorrectIndex = shuffledOptions.findIndex(o => o.key === correctKey);
      const newCorrect = ["a","b","c","d"][newCorrectIndex];

      const optionsObj = {};
      ["a","b","c","d"].forEach((label, idx) => optionsObj[label] = shuffledOptions[idx].text);

      return {
        question: r[1] ?? "",
        options: optionsObj,
        correct: newCorrect
      };
    });

    // apply randomize and limit TO THE LIST before numbering
    const shouldRandomize = document.getElementById("randomize").checked;
    const limitVal = parseInt(document.getElementById("limit").value);

    if (shouldRandomize) list = shuffleArray(list);
    if (!isNaN(limitVal) && limitVal > 0 && limitVal < list.length) list = list.slice(0, limitVal);

    // number in display order
    quizData = list.map((item, idx) => ({ ...item, no: idx + 1 }));

    loadQuiz();
    buildSidebar();
    // reset displayed score to dash (not graded)
    scoreDisplay.textContent = "Score: -";
    window.scrollTo({ top: 0, behavior: "smooth" });
  };

  reader.readAsArrayBuffer(file);
});

// Fisher-Yates
function shuffleArray(arr){
  for (let i = arr.length - 1; i > 0; i--){
    const j = Math.floor(Math.random() * (i + 1));
    [arr[i], arr[j]] = [arr[j], arr[i]];
  }
  return arr;
}

/* render quiz */
function loadQuiz(){
  quizContainer.innerHTML = "";
  quizData.forEach(q => {
    const box = document.createElement("div");
    box.className = "question-box";
    box.id = `question-${q.no}`;

    const no = document.createElement("div");
    no.className = "question-no";
    no.textContent = `Question ${q.no}:`;
    box.appendChild(no);

    const txt = document.createElement("div");
    txt.className = "question-text";
    txt.textContent = q.question;
    box.appendChild(txt);

    Object.entries(q.options).forEach(([label, text]) => {
      const lab = document.createElement("label");
      lab.className = "option";
      const inp = document.createElement("input");
      inp.type = "radio";
      inp.name = `question-${q.no}`;
      inp.value = label;
      inp.addEventListener("change", () => {
        const tile = document.querySelector(`.q-nav[data-no="${q.no}"]`);
        if (tile) tile.classList.add("q-answered");
      });
      lab.appendChild(inp);
      lab.appendChild(document.createTextNode(` ${label.toUpperCase()}. ${text}`));
      box.appendChild(lab);
    });

    quizContainer.appendChild(box);
  });
}

/* build sidebar tiles */
function buildSidebar(){
  questionList.innerHTML = "";
  quizData.forEach(q => {
    const tile = document.createElement("div");
    tile.className = "q-nav";
    tile.textContent = q.no;
    tile.dataset.no = q.no;
    tile.addEventListener("click", () => {
      document.getElementById(`question-${q.no}`).scrollIntoView({ behavior: "smooth" });
    });
    questionList.appendChild(tile);
  });
}

/* grading (score updates only on submit) */
function gradeQuiz(){
  if (!quizData.length) return alert("Please load a quiz first.");

  let score = 0;
  const boxes = document.querySelectorAll(".question-box");

  boxes.forEach((box, idx) => {
    box.classList.remove("correct","incorrect");
    const sel = box.querySelector("input[type='radio']:checked");
    const q = quizData[idx];
    const tile = document.querySelector(`.q-nav[data-no="${q.no}"]`);

    // clear previous tile states except q-current
    if (tile) tile.classList.remove("q-answered","q-correct","q-incorrect");

    if (sel){
      if (sel.value === q.correct){
        box.classList.add("correct");
        if (tile) tile.classList.add("q-correct");
        score++;
      } else {
        box.classList.add("incorrect");
        if (tile) tile.classList.add("q-incorrect");
      }
    } else {
      box.classList.add("incorrect");
      if (tile) tile.classList.add("q-incorrect");
    }
  });

  scoreDisplay.textContent = `Score: ${score}/${quizData.length}`;
}

/* Reset */
document.getElementById("reset-btn").addEventListener("click", () => {
  if (!quizData.length) return;
  document.querySelectorAll("input[type='radio']").forEach(i => i.checked = false);
  document.querySelectorAll(".question-box").forEach(b => b.classList.remove("correct","incorrect"));
  document.querySelectorAll(".q-nav").forEach(t => t.classList.remove("q-answered","q-correct","q-incorrect","q-current"));
  scoreDisplay.textContent = "Score: -";
});

/* Submit button */
document.getElementById("submit-btn").addEventListener("click", gradeQuiz);

/* scroll highlight */
window.addEventListener("scroll", () => {
  const boxes = document.querySelectorAll(".question-box");
  let currentNo = null;
  boxes.forEach(box => {
    const r = box.getBoundingClientRect();
    if (r.top >= 0 && r.top < window.innerHeight * 0.45) currentNo = box.id.replace("question-","");
  });
  document.querySelectorAll(".q-nav").forEach(tile => tile.classList.toggle("q-current", tile.dataset.no === currentNo));

  // show scroll-top button
  scrollTopBtn.style.display = window.scrollY > 200 ? "flex" : "none";
});

/* scroll-top button */
scrollTopBtn.addEventListener("click", () => window.scrollTo({ top: 0, behavior: "smooth" }));

/* dark mode */
document.getElementById("theme-toggle").addEventListener("click", () => {
  document.body.classList.toggle("dark");
  const btn = document.getElementById("theme-toggle");
  btn.textContent = document.body.classList.contains("dark") ? "☀️ Light Mode" : "🌙 Dark Mode";
});

/* hide/show bottom bar */
document.getElementById("toggle-bar-btn").addEventListener("click", () => {
  const bar = document.querySelector(".btn-bar");
  bar.classList.toggle("hidden");
  document.getElementById("toggle-bar-btn").textContent = bar.classList.contains("hidden") ? "Show Bar" : "Hide Bar";
});
