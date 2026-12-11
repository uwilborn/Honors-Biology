let BANK = [];
let queue = [];
let i = 0;
let score = 0;
let missed = [];
let locked = false;

const $ = id => document.getElementById(id);

function shuffle(items) {
const a = [...items];
for (let j = a.length - 1; j > 0; j--) {
const k = Math.floor(Math.random() * (j + 1));
[a[j], a[k]] = [a[k], a[j]];
}
return a;
}

function begin(items) {
queue = shuffle(items);
i = 0;
score = 0;
missed = [];
render();
}

function start() {
const topic = $("unit").value;
const items = BANK.filter(q =>
topic === "All" || q.topic === topic
);

const count = $("count").value;

begin(shuffle(items).slice(
0, count === "All" ? items.length : Number(count)
));
}

function stats() {
const done = i + (locked ? 1 : 0);
const percent = done
? Math.round(score / done * 100)
: 0;

$("score").textContent =
`Score: ${score}/${done} (${percent}%) • Question ${Math.min(i + 1, queue.length)} of ${queue.length}`;

$("progress").max = queue.length || 1;
$("progress").value = done;
}

function render() {
locked = false;

$("feedback").hidden = true;
$("next").hidden = true;
$("retry").hidden = true;
$("options").replaceChildren();

const image = $("questionImage");

if (image) {
image.hidden = true;
image.removeAttribute("src");
}

if (i >= queue.length) {
$("topic").textContent = "Session complete";

$("question").textContent =
`Final score: ${score} of ${queue.length}`;

$("retry").hidden = missed.length === 0;

stats();
return;
}

const q = queue[i];

$("topic").textContent = q.topic;
$("question").textContent = q.question;

if (image && q.image) {
image.onload = () => {
image.hidden = false;
};

image.onerror = () => {
image.hidden = true;
};

image.src = q.image;
}

shuffle(q.options).forEach((a, j) => {
const b = document.createElement("button");

b.textContent = "ABCD"[j] + ". " + a;
b.dataset.answer = a;
b.onclick = () => answer(a, b);

$("options").append(b);
});

stats();
}

function answer(a, b) {
if (locked) return;

locked = true;

const q = queue[i];
const ok = a === q.answer;

if (ok) {
score++;
} else {
missed.push(q);
}

for (const x of $("options").children) {
x.disabled = true;

if (x.dataset.answer === q.answer) {
x.classList.add("correct");
} else if (x === b) {
x.classList.add("wrong");
}
}

const f = $("feedback");
f.replaceChildren();

const details = [
["Result", ok ? "Correct!" : "Incorrect"],
["Correct answer", q.answer],
["Explanation", q.explanation],
["Key principle", q.principle]
];

for (const [label, value] of details) {
if (!value) continue;

const p = document.createElement("p");
const s = document.createElement("strong");

s.textContent = label + ": ";

p.append(s, document.createTextNode(value));
f.append(p);
}

f.hidden = false;
$("next").hidden = false;

stats();
}

$("start").onclick = start;

$("next").onclick = () => {
if (!locked) return;
i++;
render();
};

$("retry").onclick = () => begin(missed);

async function loadBank() {
try {
if (typeof XLSX === "undefined") {
throw Error("Excel reader could not load.");
}

const response = await fetch(
"./Honors_Biology_Questions.xlsx",
{ cache: "no-store" }
);

if (!response.ok) {
throw Error(
"Spreadsheet not found: " + response.status
);
}

const wb = XLSX.read(
await response.arrayBuffer(),
{ type: "array" }
);

const rows = XLSX.utils.sheet_to_json(
wb.Sheets[wb.SheetNames[0]],
{ defval: "" }
);

BANK = rows.map(r => {
const options = ["A", "B", "C", "D"].map(k =>
String(r[k] || r["Answer " + k] || "").trim()
);

const raw = String(r["Correct Answer"]).trim();
const letter = raw.toUpperCase();

const correct = /^[A-D]$/.test(letter)
? options["ABCD".indexOf(letter)]
: options.find(a => a === raw);

return {
id: r.ID,
topic: String(r.Topic || "General Biology").trim(),
question: String(r.Question).trim(),
options,
answer: correct,
explanation: String(r.Explanation || ""),
principle: String(r["Key principle"] || ""),
image: String(
r["Suggested diagram filename"] ||
r["Image"] || ""
).trim()
};
}).filter(q =>
q.question &&
q.answer &&
q.options.every(Boolean)
);

if (!BANK.length) {
throw Error("No valid questions found.");
}

const topics = [...new Set(
BANK.map(q => q.topic)
)].sort();

$("unit").replaceChildren();

["All", ...topics].forEach(topic => {
const option = document.createElement("option");
option.value = topic;
option.textContent = topic;
$("unit").append(option);
});

$("bankStatus").textContent =
BANK.length + " questions • Honors Biology";

$("start").disabled = false;

start();

} catch (e) {
$("bankStatus").textContent = e.message;

$("question").textContent =
"Check the spreadsheet filename, column headings and internet connection, then reload.";
}
}

loadBank();
