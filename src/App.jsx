import React, { useMemo, useState } from "react";
// Optional exports: DOCX using docx (browser)
import { Document, Packer, Paragraph, Table, TableRow, TableCell, WidthType, AlignmentType } from "docx";

/**
 * Exam Seat Arrangement App – React prototype (v4)
 * Updates:
 * - Roll numbers now support long IDs (e.g., 953423105001 → 953423105044).
 * - Absentees handled as full roll numbers (comma-separated).
 * - UI keeps Roll Start / Roll End input fields.
 */

// ---------- Utilities ----------
const HALL_ROWS = 5;
const HALL_COLS = 5;

function rangeStrings(start, end) {
  if (!start || !end) return [];
  const out = [];
  const s = BigInt(start);
  const e = BigInt(end);
  const len = Math.max(start.length, end.length); // preserve zero-padding
  for (let i = s; i <= e; i++) {
    out.push(i.toString().padStart(len, "0"));
  }
  return out;
}

function shuffle(arr) {
  const a = [...arr];
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

function seatLabel(hallIndex, seatNo) {
  const letter = String.fromCharCode(65 + hallIndex); // 65 -> 'A'
  const num = String(seatNo).padStart(2, "0");
  return `${letter}${num}`;
}

function download(filename, blobOrText) {
  let blob = blobOrText instanceof Blob ? blobOrText : new Blob([blobOrText], { type: "text/plain;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  URL.revokeObjectURL(url);
  document.body.removeChild(a);
}

// ---------- Data building ----------
function parseAbsentSet(absentsStr) {
  const set = new Set();
  if (!absentsStr) return set;
  absentsStr
    .split(/[\s,]+/)
    .map((x) => x.trim())
    .filter(Boolean)
    .forEach((t) => set.add(t));
  return set;
}

function buildStudents(departments) {
  const students = [];
  for (const d of departments) {
    const { name, start, end, absentsStr } = d;
    if (!name) continue;
    const absentSet = parseAbsentSet(absentsStr);
    for (const roll of rangeStrings(String(start), String(end))) {
      if (!absentSet.has(roll)) students.push({ roll, dept: name });
    }
  }
  return students;
}

function groupByDept(students) {
  const map = new Map();
  for (const s of students) {
    if (!map.has(s.dept)) map.set(s.dept, []);
    map.get(s.dept).push(s);
  }
  for (const arr of map.values()) arr.sort((a, b) => (a.roll > b.roll ? 1 : -1));
  return map;
}

function totalRemaining(queues) {
  let t = 0;
  for (const q of queues.values()) t += q.length;
  return t;
}

function makeEmptyGrid() {
  return Array.from({ length: HALL_ROWS }, () => Array.from({ length: HALL_COLS }, () => null));
}

function canPlace(grid, r, c, dept) {
  const dirs = [
    [r - 1, c],
    [r + 1, c],
    [r, c - 1],
    [r, c + 1],
  ];
  for (const [nr, nc] of dirs) {
    if (nr >= 0 && nr < HALL_ROWS && nc >= 0 && nc < HALL_COLS) {
      const cell = grid[nr][nc];
      if (cell && cell.dept === dept) return false;
    }
  }
  return true;
}

function seatCoords() {
  const coords = [];
  for (let r = 0; r < HALL_ROWS; r++) {
    for (let c = 0; c < HALL_COLS; c++) coords.push([r, c]);
  }
  return coords;
}

function pickTopKDepts(queues, k = 3) {
  const opts = Array.from(queues.entries())
    .map(([dept, arr]) => ({ dept, count: arr.length }))
    .filter((x) => x.count > 0)
    .sort((a, b) => b.count - a.count);
  return opts.slice(0, k).map((o) => o.dept);
}

function allocateHallForSelected(queues, selectedDepts) {
  const grid = makeEmptyGrid();
  const coords = seatCoords();

  // Seed at least one from each dept
  const seedSpots = shuffle(coords).slice(0, selectedDepts.length);
  for (let i = 0; i < selectedDepts.length; i++) {
    const d = selectedDepts[i];
    const arr = queues.get(d);
    if (arr && arr.length > 0) {
      const s = arr.shift();
      const [r, c] = seedSpots[i];
      grid[r][c] = s;
    }
  }

  // Fill remaining
  for (const [r, c] of coords) {
    if (grid[r][c]) continue;
    let placed = false;
    for (const d of shuffle(selectedDepts)) {
      const arr = queues.get(d);
      if (arr && arr.length > 0 && canPlace(grid, r, c, d)) {
        grid[r][c] = arr.shift();
        placed = true;
        break;
      }
    }
  }

  return grid;
}

function allocateAll(students) {
  const queues = groupByDept(students);
  const halls = [];

  while (totalRemaining(queues) > 0) {
    const selected = pickTopKDepts(queues, 3);
    if (selected.length === 0) break;
    const hall = allocateHallForSelected(queues, selected);
    halls.push(hall);
  }

  if (halls.length === 0) halls.push(makeEmptyGrid());
  return halls;
}

// ---------- UI ----------
function DeptRow({ idx, value, onChange, onRemove }) {
  return (
    <div className="grid grid-cols-12 gap-3 items-end">
      <div className="col-span-3">
        <label className="block text-sm font-medium">Department</label>
        <input
          className="w-full border-2 border-indigo-300 focus:border-indigo-500 focus:ring-2 focus:ring-indigo-400 rounded-xl p-2 bg-white shadow-sm transition"
          placeholder="e.g., CSE"
          value={value.name}
          onChange={(e) => onChange(idx, { ...value, name: e.target.value })}
        />
      </div>
      <div className="col-span-2">
        <label className="block text-sm font-medium">Roll Start</label>
        <input
          type="text"
          className="w-full border rounded-2xl p-2"
          value={value.start || ""}
          onChange={(e) => onChange(idx, { ...value, start: e.target.value })}
        />
      </div>
      <div className="col-span-2">
        <label className="block text-sm font-medium">Roll End</label>
        <input
          type="text"
          className="w-full border rounded-2xl p-2"
          value={value.end || ""}
          onChange={(e) => onChange(idx, { ...value, end: e.target.value })}
        />
      </div>
      <div className="col-span-4">
        <label className="block text-sm font-medium">Absentees (comma-separated)</label>
        <input
          className="w-full border rounded-2xl p-2"
          placeholder="953423105003,953423105007"
          value={value.absentsStr || ""}
          onChange={(e) => onChange(idx, { ...value, absentsStr: e.target.value })}
        />
      </div>
      <div className="col-span-1">
        <button className="w-full border px-3 py-2 rounded-2xl hover:shadow" onClick={() => onRemove(idx)}>✕</button>
      </div>
    </div>
  );
}

function SeatCell({ hallIndex, seatNo, student }) {
  const label = seatLabel(hallIndex, seatNo);
  if (!student) {
    return (
      <div className="h-16 rounded-2xl border-2 border-dashed border-gray-300 bg-gray-50 flex flex-col items-center justify-center text-xs text-gray-500">
        <div className="font-semibold">{label}</div>
        <div>Empty</div>
      </div>
    );
  }
  return (
    <div className="h-16 rounded-2xl border flex flex-col items-center justify-center">
      <div className="text-xs font-semibold">{label}</div>
      <div className="text-sm">{student.dept}</div>
      <div className="text-xs">{student.roll}</div>
    </div>
  );
}

function HallView({ index, grid }) {
  return (
    <div className="border rounded-2xl p-4 shadow-sm break-inside-avoid print:break-inside-avoid">
      <div className="flex items-center justify-between mb-2">
        <h3 className="text-lg font-bold">Hall {String.fromCharCode(65 + index)}</h3>
        <div className="text-xs opacity-70">25 seats</div>
      </div>
      <div className="grid grid-cols-5 gap-2">
        {grid.flatMap((row, r) =>
          row.map((cell, c) => {
            const seatNo = r * HALL_COLS + c + 1;
            return <SeatCell key={`${r}-${c}`} hallIndex={index} seatNo={seatNo} student={cell} />;
          })
        )}
      </div>
    </div>
  );
}

export default function App() {
  const [departments, setDepartments] = useState([
    { name: "CSE", start: "953423105001", end: "953423105010", absentsStr: "" },
    { name: "ECE", start: "953423106001", end: "953423106008", absentsStr: "" },
  ]);

  const [generated, setGenerated] = useState(null);

  const students = useMemo(() => buildStudents(departments), [departments]);

  function onDeptChange(idx, val) {
    const copy = departments.slice();
    copy[idx] = val;
    setDepartments(copy);
  }

  function onDeptRemove(idx) {
    const copy = departments.slice();
    copy.splice(idx, 1);
    setDepartments(copy);
  }

  function addDepartment() {
    setDepartments((d) => [...d, { name: "", start: "", end: "", absentsStr: "" }]);
  }

  function generate() {
    setGenerated(allocateAll(students));
  }

  function shuffleArrangement() {
    setGenerated(allocateAll(shuffle(students)));
  }

  function exportSeatingCSV() {
    if (!generated) return;
    let lines = ["Hall,SeatLabel,Row,Col,Department,Roll"];
    generated.forEach((grid, hi) => {
      for (let r = 0; r < HALL_ROWS; r++) {
        for (let c = 0; c < HALL_COLS; c++) {
          const s = grid[r][c];
          const seatNo = r * HALL_COLS + c + 1;
          const label = seatLabel(hi, seatNo);
          lines.push(`${String.fromCharCode(65 + hi)},${label},${r + 1},${c + 1},${s ? s.dept : ""},${s ? s.roll : ""}`);
        }
      }
    });
    download("seating_plan.csv", lines.join("\n"));
  }

  function exportAttendanceCSV() {
    if (!generated) return;
    let lines = ["Hall,SeatLabel,Department,Roll"];
    generated.forEach((grid, hi) => {
      for (let r = 0; r < HALL_ROWS; r++) {
        for (let c = 0; c < HALL_COLS; c++) {
          const s = grid[r][c];
          const seatNo = r * HALL_COLS + c + 1;
          const label = seatLabel(hi, seatNo);
          if (s) lines.push(`${String.fromCharCode(65 + hi)},${label},${s.dept},${s.roll}`);
        }
      }
    });
    download("attendance_sheet.csv", lines.join("\n"));
  }

  function printToPDF() {
    window.print();
  }

  async function exportDOCX() {
    if (!generated) return;
    const children = [];

    generated.forEach((grid, hi) => {
      children.push(new Paragraph({ text: `Hall ${String.fromCharCode(65 + hi)}`, heading: "HEADING_2" }));

      const rows = [];
      for (let r = 0; r < HALL_ROWS; r++) {
        const cells = [];
        for (let c = 0; c < HALL_COLS; c++) {
          const s = grid[r][c];
          const seatNo = r * HALL_COLS + c + 1;
          const label = seatLabel(hi, seatNo);
          const text = s ? `${label}\n${s.dept} - ${s.roll}` : `${label}\nEmpty`;
          cells.push(
            new TableCell({
              width: { size: 20, type: WidthType.PERCENTAGE },
              children: [new Paragraph({ text, alignment: AlignmentType.CENTER })],
            })
          );
        }
        rows.push(new TableRow({ children: cells }));
      }
      children.push(new Table({ rows }));
      children.push(new Paragraph({ text: "" }));
    });

    const doc = new Document({ sections: [{ children }] });
    const blob = await Packer.toBlob(doc);
    download("seating_plan.docx", blob);
  }

  return (
    <div className="min-h-screen bg-white text-gray-900 p-6">
      <div className="max-w-7xl mx-auto">
        <header className="mb-6">
          <h1 className="text-3xl font-bold">MG Exam Seat Arrangement</h1>
          <p className="text-sm opacity-80">
            Adjacency rule: no same-department neighbors. Max 3 departments per hall. Capacity: 25 seats. Absentees handled per-dept.
          </p>
        </header>

        <section className="grid md:grid-cols-12 gap-4 mb-6">
          <div className="md:col-span-8 bg-gray-50 rounded-2xl p-4">
            <div className="flex items-center justify-between mb-3">
              <h2 className="text-xl font-semibold">Departments & Roll Ranges</h2>
              <button className="border rounded-2xl px-3 py-2 hover:shadow" onClick={addDepartment}>
                Add Department
              </button>
            </div>
            <div className="space-y-3">
              {departments.map((d, i) => (
                <DeptRow key={i} idx={i} value={d} onChange={onDeptChange} onRemove={onDeptRemove} />
              ))}
            </div>
          </div>

          <div className="md:col-span-4 bg-gray-50 rounded-2xl p-4">
            <h2 className="text-xl font-semibold mb-3">Generate</h2>
            <div className="grid grid-cols-2 gap-2 mb-4">
              <button className="bg-indigo-500 hover:bg-indigo-600 text-white px-4 py-2 rounded-xl shadow-md transition" onClick={generate}>
                Generate Seating
              </button>
              <button className="bg-green-500 hover:bg-green-600 text-white px-4 py-2 rounded-xl shadow-md" onClick={shuffleArrangement}>
                Shuffle Arrangement
              </button>
            </div>
            <h2 className="text-xl font-semibold mb-2">Export</h2>
            <div className="grid grid-cols-2 gap-2">
              <button className="bg-yellow-400 hover:bg-yellow-500 text-gray-900 px-4 py-2 rounded-xl shadow-md" onClick={exportSeatingCSV}>
                CSV (Seating)
              </button>
              <button className="border rounded-2xl px-3 py-2 bg-blue-500 text-white hover:bg-blue-600 hover:shadow" onClick={exportAttendanceCSV}>
                CSV (Attendance)
              </button>
              <button className="bg-pink-500 hover:bg-pink-600 text-white px-4 py-2 rounded-xl shadow-md" onClick={printToPDF}>
                Print / PDF
              </button>
              <button className="border rounded-2xl px-3 py-2 bg-blue-600 text-white hover:bg-blue-700 hover:shadow" onClick={exportDOCX}>
                Word (.docx)
              </button>
            </div>
          </div>
        </section>

        {generated ? (
          <div className="grid md:grid-cols-2 gap-4 print:grid print:grid-cols-2">
            {generated.map((grid, i) => (
              <HallView key={i} index={i} grid={grid} />
            ))}
          </div>
        ) : (
          <div className="p-6 border rounded-2xl text-sm opacity-70">
            Enter departments, apply absentees, then click <span className="font-semibold">Generate Seating</span>.
          </div>
        )}

        <footer className="mt-8 text-xs opacity-60">
          <p>
            Tip: For multi-day exams, click <span className="font-semibold">Shuffle Arrangement</span> each day to rotate seats while keeping
            constraints.
          </p>
        </footer>
      </div>
    </div>
  );
}
