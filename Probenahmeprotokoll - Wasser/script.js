let sortCol = -1;
let sortAsc = true;
let originalXlsxPaket = null;
let activeInput = null;
let savedHtml = localStorage.getItem('qs_protokoll_v2');
let chips = document.getElementById('chips');
let chipSets = {
2: { sep: ' ', items: ['Hausanschluss', 'Metzgergrill Spüle', 'Aufenthaltsraum', 'Thekenbereich', 'Kutterraum', 'Kistenwäsche', 'Wareneingang', 'Zerlegung', 'Ladenvorbereitung', 'Wurstküche', 'Herren Umkleide', 'Kuttereis', 'Wurstdusche', 'Kaltwasser', 'Warmwasser', 'Mischwasser'] },
3: { sep: ', ', items: ['Mibi n. TVO', 'LEGIONELLEN', 'Listerien, Ps. aeruginosa', 'Listeria ssp', 'List. mono'] },
4: { sep: 'replace', items: ['A', 'B', 'C'] },
7: { sep: ', ', items: ['Zapfhahn', 'Mischarmatur', 'Probeentnahmeventil', 'KW', 'WW', 'MW', 'Spülbecken', 'HWB', 'links', 'mitte', 'rechts', 'Rohwasser', 'Kuttereis', 'Wurstdusche'] }
};

document.addEventListener('focusin', e => {
const td = e.target.closest('#tbody td');
if (td && e.target.tagName === 'TEXTAREA' && chipSets[td.cellIndex]) {
activeInput = e.target;
renderChips(td);
} else {
activeInput = null;
chips.style.display = 'none';
}
});
document.addEventListener('keydown', e => {
if (e.key === 'Escape') closeChips();
});

if (savedHtml) {
document.querySelector('.page').innerHTML = savedHtml;
}
document.querySelector('.page').addEventListener('textarea', saveState);

function importCsv() {
  const input = document.createElement('input');
  input.type = 'file';
  input.accept = '.csv';

  input.onchange = e => {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = ev => {
      // Automatisch erkennen: Hat die Datei UTF-8 BOM oder Umlaute? Sonst ISO-8859-1 (Excel)
      const bytes = new Uint8Array(ev.target.result);
      const isUtf8 = (bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF);
      const decoder = new TextDecoder(isUtf8 ? 'utf-8' : 'iso-8859-1');
      const text = decoder.decode(bytes);

      const rows = parseCsv(text, ';');
      if (rows.length < 7) return;

      // 1. Obere Info-Tabelle füllen
      const infoFields = document.querySelectorAll('.info input, .info textarea');
      if (infoFields.length >= 9) {
        infoFields[0].value = (rows[0][2] || '').replace(/\r?\n/g, ', '); // Auftraggeber
        infoFields[1].value = (rows[1][2] || '').replace(/\r?\n/g, ', '); // Ansprechpartner vorort
        infoFields[2].value = rows[2][2] || '';                            // Probenehmer
        infoFields[3].value = rows[3][2] || '';                            // Probenahmedatum
        infoFields[4].value = rows[4][2] || '';                            // Betrieb mit Eigenproduktion
        infoFields[5].value = rows[2][5] || '';                            // Anlieferungsart / Sendungsverfolgung
        infoFields[6].value = rows[0][4] || '';                            // Markt (MARKT 4)
        infoFields[7].value = rows[3][5] || '';                            // Startzeit
        infoFields[8].value = rows[4][5] || '';                            // Endzeit
      }

      // 2. Zeile mit "Nr." suchen und Proben-Tabelle füllen
      const headerIdx = rows.findIndex(r => (r[0] || '').trim().startsWith('Nr'));
      if (headerIdx === -1) return;

      const tb = document.getElementById('tbody');
      tb.innerHTML = '';

      for (let i = headerIdx + 1; i < rows.length; i++) {
        const c = rows[i];
        if (!c || c.every(cell => !cell.trim())) continue;

        // Beschreibungszeile (nur Nr. + Text in Spalte 2, Rest leer)
        const isDescRow = c[1] && c.slice(2).every(cell => !cell.trim());

        if (isDescRow) {
          addRowPlus();
          const tas = tb.lastElementChild.querySelectorAll('textarea');
          tas[0].value = c[0] || '';
          tas[1].value = c[1] || '';
        } else {
          addRow();
          const tas = tb.lastElementChild.querySelectorAll('textarea');
          const mapped = [c[0], c[1], c[2], c[3], c[4], c[5], c[7], c[8], c[9]];
          tas.forEach((ta, idx) => {
            ta.value = mapped[idx] || '';
          });
        }
      }
      saveState();
    };
    reader.readAsArrayBuffer(file); // Liest Rohdaten für sichere Umlaut-Erkennung
  };
  input.click();
}

// Hilfsfunktion: Zerlegt CSV korrekt (auch mit Zeilenumbrüchen innerhalb von "...")
function parseCsv(text, sep) {
  const rows = [];
  let row = [], val = '', inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i], next = text[i + 1];
    if (ch === '"' && inQuotes && next === '"') { val += '"'; i++; }
    else if (ch === '"') { inQuotes = !inQuotes; }
    else if (ch === sep && !inQuotes) { row.push(val.trim()); val = ''; }
    else if ((ch === '\n' || (ch === '\r' && next === '\n')) && !inQuotes) {
      if (ch === '\r') i++;
      row.push(val.trim());
      rows.push(row);
      row = []; val = '';
    } else { val += ch; }
  }
  if (val || row.length) { row.push(val.trim()); rows.push(row); }
  return rows;
}
function exportCsv() {
  // Macht Anführungszeichen nur, wenn Text ein ; oder Zeilenumbruch enthält (genau wie Excel)
  const fmt = v => {
    const s = String(v || '');
    return (s.includes(';') || s.includes('\n') || s.includes('"'))
      ? `"${s.replace(/"/g, '""')}"`
      : s;
  };

  const info = document.querySelectorAll('.info input, .info textarea');
  const v = i => (info[i] ? info[i].value : '');
  const lines = [];

  // 1. Kopfblock exakt wie in deiner Original-CSV
  lines.push(['Auftraggeber', '', fmt(v(0)), '', fmt(v(6)), '', '', '', '', ''].join(';'));
  lines.push(['Ansprechpartner vorort: ', '', fmt(v(1)), '', '', '', '', '', '', ''].join(';'));
  lines.push(['Probenehmer', '', fmt(v(2)), 'Anlierferungsart / Sendungsverfolgung: ', '', fmt(v(5)), '', '', '', ''].join(';'));
  lines.push(['Probenahmedatum', '', fmt(v(3)), 'Start Probenahme:', '', fmt(v(7)), '', '', '', ''].join(';'));
  lines.push(['Betrieb mit Eigenproduktion', '', fmt(v(4)), 'Ende Probenahme:', '', fmt(v(8)), '', '', '', ''].join(';'));
  lines.push(';;;;;;;;;');

  // 2. Exakte Kopfzeile der Tabelle
  lines.push('Nr.;Probe;Bezeichnung;Untersuchung;Zweck;Temp. [°C];Desinfektion chemisch? (leer=thermisch);Uhrzeit;Beschreibung der Probenahmestelle;Kommentar des Labors');

  // 3. Zeilen aus deiner HTML-Tabelle
  document.querySelectorAll('#tbody tr').forEach(tr => {
    const tas = Array.from(tr.querySelectorAll('textarea, input')).map(el => el.value);
    if (!tas.length) return;

    if (tas.length === 2) {
      // Beschreibungszeile (Nr. + Beschreibung)
      lines.push([fmt(tas[0]), fmt(tas[1]), '', '', '', '', '', '', '', ''].join(';'));
    } else {
      // Normale Zeile (9 HTML-Felder -> 10 CSV-Spalten)
      const row10 = [tas[0], tas[1], tas[2], tas[3], tas[4], tas[5], '', tas[6], tas[7], tas[8]];
      lines.push(row10.map(fmt).join(';'));
    }
  });

  // 4. Download als CSV
  const blob = new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `Probenahmeprotokoll_${v(3) || 'export'}.csv`;
  a.click();
}


function resizeInputs() {
document.querySelectorAll('.st tbody tr').forEach(tr => {
Array.from(tr.cells).forEach((td, idx) => {
if (idx === 8) return;
const inp = td.querySelector('textarea');
if (inp) inp.size = Math.max(inp.value.length + 1, 2);
});
});
}

function syncAttributes() {
document.querySelectorAll('input, textarea').forEach(el => {
if (el.tagName === 'TEXTAREA') el.textContent = el.value;
else el.setAttribute('value', el.value);
});
}

function saveState() {
resizeInputs();
syncAttributes();
localStorage.setItem('qs_protokoll_v2', document.querySelector('.page').innerHTML);
}

function sortTable(colIdx, isNum) {
const tb = document.getElementById('tbody');
const rows = Array.from(tb.rows);
if (sortCol === colIdx) {
sortAsc = !sortAsc;
} else {
sortCol = colIdx;
sortAsc = true;
}
document.querySelectorAll('.st th .sort-ind').forEach((span, idx) => {
span.textContent = idx === colIdx ? (sortAsc ? '▲' : '▼') : '';
});
rows.sort((a, b) => {
const inpA = a.cells[colIdx].querySelector('textarea');
const inpB = b.cells[colIdx].querySelector('textarea');
const valA = inpA ? inpA.value.trim() : '';
const valB = inpB ? inpB.value.trim() : '';
if (!valA && !valB) return 0;
if (!valA) return 1;
if (!valB) return -1;
if (isNum) {
const numA = parseFloat(valA.replace(',', '.'));
const numB = parseFloat(valB.replace(',', '.'));
if (!isNaN(numA) && !isNaN(numB)) {
return sortAsc ? numA - numB : numB - numA;
}
}
return sortAsc
? valA.localeCompare(valB, 'de', {numeric: true})
: valB.localeCompare(valA, 'de', {numeric: true});
});
rows.forEach(tr => tb.appendChild(tr));
saveState();
}

function addRow() {
  const tb = document.getElementById('tbody');
  const nums = Array.from(tb.querySelectorAll('tr td:first-child textarea')).map(i => parseInt(i.value, 10) || 0);
  const nextNum = nums.length ? Math.max(...nums) + 1 : 1;
  const tr = document.createElement('tr');
  tr.innerHTML = `<td class="c"><textarea class="c">${nextNum}</textarea></td><td class="c"><textarea placeholder="Probe" class="c"></textarea></td><td><textarea placeholder="Stelle"></textarea></td><td><textarea placeholder="Umfang"></textarea></td><td><textarea class="c" placeholder="Zweck"></textarea></td><td><textarea class="c" placeholder="Temp"></textarea></td><td><textarea class="c" placeholder="Zeit"></textarea></td><td><textarea class="desc" placeholder="Beschreibung..."></textarea><span class="del-x" onclick="delRow(this)" title="Zeile löschen">×</span></td></td>`;
  tb.appendChild(tr);
  saveState();
}
function addRowPlus() {
  const tb = document.getElementById('tbody');
  const nums = Array.from(tb.querySelectorAll('tr td:first-child textarea')).map(i => parseInt(i.value, 10) || 0);
  const nextNum = nums.length ? Math.max(...nums) + 1 : 1;
  const tr = document.createElement('tr');
  tr.innerHTML = `<td class="c"><textarea class="c"></textarea></td><td colspan="8" style="position:relative; background:#fafcfe;"><textarea rows="2" style="width:100%;" placeholder="Bemerkung"></textarea><span class="del-x" onclick="delRow(this)" title="Zeile löschen">×</span></td>`;
  tb.appendChild(tr);
  saveState();
}

function delRow(btn) {
btn.closest('tr').remove();
saveState();
}

function closeChips() {
if (activeInput) activeInput.blur();
activeInput = null;
chips.style.display = 'none';
}

function positionChips(td) {
const tr = td.closest('tr');
const page = document.querySelector('.page');
const trRect = tr.getBoundingClientRect();
const pageRect = page.getBoundingClientRect();
chips.style.top = (trRect.bottom + window.scrollY + 3) + 'px';
chips.style.left = '50%';
chips.style.transform = 'translateX(-50%)';
chips.style.width = '100%'
}

function renderChips(td) {
const colIdx = td.cellIndex;
const cfg = chipSets[colIdx];
if (!cfg) {
chips.style.display = 'none';
return;
}
chips.innerHTML = '';
cfg.items.forEach(txt => {
const b = document.createElement('button');
b.type = 'button';
b.textContent = txt;
b.onmousedown = e => {
e.preventDefault();
if (!activeInput) return;
if (cfg.sep === 'replace') {
activeInput.value = txt;
} else if (cfg.sep === ', ') {
activeInput.value = activeInput.value ? activeInput.value.replace(/,\s*$/, '') + ', ' + txt : txt;
} else {
activeInput.value = activeInput.value ? activeInput.value.trim() + ' ' + txt : txt;
}
saveState();
positionChips(td);
};
chips.appendChild(b);
});
const closeBtn = document.createElement('button');
closeBtn.type = 'button';
closeBtn.className = 'close-btn';
closeBtn.textContent = '✕ Schließen';
closeBtn.onmousedown = e => {
e.preventDefault();
closeChips();
};
chips.appendChild(closeBtn);
chips.style.display = 'flex';
positionChips(td);
}

function saveForm() {
syncAttributes();
const name = ['.fn-ag', '.fn-ad', '.fn-dt']
.map(sel => {
const el = document.querySelector(sel);
return el ? el.value.trim() : '';
})
.filter(Boolean)
.join('_') || 'Probenahmeprotokoll';
const blob = new Blob(['<!DOCTYPE html>\n' + document.documentElement.outerHTML], {type: 'text/html;charset=utf-8'});
const a = document.createElement('a');
a.href = URL.createObjectURL(blob);
a.download = name + '.html';
a.click();
}

function stelleZeilenSicher(benoetigteAnzahl) {
  const tbody = document.getElementById("tbody");
  while (tbody.querySelectorAll("tr").length < benoetigteAnzahl) {
    const vorlage = tbody.querySelector("tr:last-child");
    const neueZeile = vorlage.cloneNode(true);
    neueZeile.querySelectorAll("input").forEach(inp => inp.value = "");
    tbody.appendChild(neueZeile);
  }
  return Array.from(tbody.querySelectorAll("tr"));
}

function exportXlsx() {
  const tbody = document.getElementById('tbody');
  const trs = Array.from(tbody.querySelectorAll('tr'));

  if (!originalXlsxPaket) {
    alert("Bitte zuerst eine Original-.xlsx importieren, damit das Format erhalten bleibt.");
    return;
  }

  const parser = new DOMParser();
  const sheetDoc = parser.parseFromString(originalXlsxPaket.dateien["xl/worksheets/sheet1.xml"], "text/xml");
  const ns = sheetDoc.documentElement.namespaceURI;
  const sheetData = sheetDoc.querySelector("sheetData");

  // Hilfsfunktionen für Spaltenbuchstaben & SharedStrings
  const colToNum = col => col.split("").reduce((acc, c) => acc * 26 + c.charCodeAt(0) - 64, 0);
  const numToCol = num => {
    let s = "";
    while (num > 0) {
      let m = (num - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      num = Math.floor((num - m) / 26);
    }
    return s;
  };

  const strings = [];
  if (originalXlsxPaket.dateien["xl/sharedStrings.xml"]) {
    const ssDoc = parser.parseFromString(originalXlsxPaket.dateien["xl/sharedStrings.xml"], "text/xml");
    ssDoc.querySelectorAll("si").forEach(si => {
      strings.push(Array.from(si.querySelectorAll("t")).map(t => t.textContent).join(""));
    });
  }

  // 1. Merge-Bereiche auslesen
  const mergeMap = {}; // Ziel-Koordinate -> Start-Koordinate
  const rowMerges = {}; // rowIdx -> Liste von { c1, c2 }
  sheetDoc.querySelectorAll("mergeCell").forEach(mc => {
    const ref = mc.getAttribute("ref");
    if (!ref || !ref.includes(":")) return;
    const [startRef, endRef] = ref.split(":");
    const m1 = startRef.match(/^([A-Z]+)(\d+)$/);
    const m2 = endRef.match(/^([A-Z]+)(\d+)$/);
    if (!m1 || !m2) return;

    const c1 = colToNum(m1[1]), c2 = colToNum(m2[1]);
    const r1 = Number(m1[2]), r2 = Number(m2[2]);

    for (let r = r1; r <= r2; r++) {
      if (r1 === r2) {
        if (!rowMerges[r]) rowMerges[r] = [];
        rowMerges[r].push({ c1, c2 });
      }
      for (let c = c1; c <= c2; c++) {
        const currRef = numToCol(c) + r;
        if (currRef !== startRef) mergeMap[currRef] = startRef;
      }
    }
  });

  // Hilfsfunktion: Wert einer Zelle lesen
  const getCellText = (cell) => {
    const typ = cell.getAttribute("t");
    const v = cell.querySelector("v")?.textContent ?? "";
    if (typ === "s") return strings[Number(v)] || "";
    if (typ === "inlineStr") return cell.querySelector("t")?.textContent || "";
    return v;
  };

  // Hilfsfunktion: Wert in eine Zelle schreiben (behält Styling 's' bei!)
  const setCellText = (cell, text) => {
    cell.setAttribute("t", "inlineStr");
    cell.innerHTML = "";
    const isEl = sheetDoc.createElementNS(ns, "is");
    const tEl = sheetDoc.createElementNS(ns, "t");
    tEl.textContent = text ?? "";
    isEl.appendChild(tEl);
    cell.appendChild(isEl);
  };

  // Hilfsfunktion: Liefert die sichtbaren Hauptzellen einer XML-Zeile (ohne Merge-Duplikate)
  const getVisibleCells = (rowEl) => {
    const sichtbare = [];
    let letzterStart = null;
    rowEl.querySelectorAll("c").forEach(cell => {
      const ref = cell.getAttribute("r") || "";
      const startRef = mergeMap[ref] || ref;
      if (startRef === letzterStart) return;
      letzterStart = startRef;
      sichtbare.push({ cell, ref, startRef });
    });
    return sichtbare;
  };

  const alleRows = Array.from(sheetData.querySelectorAll("row"));

  // 2. Kopfzeile der Probentabelle finden ("Nr" und "Probe")
  const headerArrayIdx = alleRows.findIndex(rowEl => {
    const vis = getVisibleCells(rowEl);
    const c0 = (vis[0] ? getCellText(vis[0].cell) : "").trim().replace(/\.$/, "");
    const c1 = (vis[1] ? getCellText(vis[1].cell) : "").trim();
    return c0 === "Nr" && c1 === "Probe";
  });

  // 3. Stammdaten oberhalb der Kopfzeile aktualisieren (behält alle verbundenen Zellen exakt bei)
  if (headerArrayIdx > 0) {
    const stammMap = {};
    document.querySelectorAll('table.info tr').forEach(tr => {
      const cells = tr.querySelectorAll('td');
      if (cells.length >= 2) {
        const key = cells[0].textContent.trim().replace(/:$/, "");
        const field = cells[1].querySelector('input, textarea, select');
        stammMap[key] = field ? field.value : "";
      }
    });

    for (let i = 0; i < headerArrayIdx; i++) {
      const vis = getVisibleCells(alleRows[i]);
      if (vis.length >= 2) {
        const key = getCellText(vis[0].cell).trim().replace(/:$/, "");
        if (Object.prototype.hasOwnProperty.call(stammMap, key)) {
          setCellText(vis[1].cell, stammMap[key]);
        }
      }
    }
  }

  // 4. Probenzeilen ab (headerArrayIdx + 1) schreiben
  const startProbenArrayIdx = headerArrayIdx >= 0 ? headerArrayIdx + 1 : 1;
  const musterRow = alleRows[startProbenArrayIdx] || alleRows[alleRows.length - 1];
  const musterRowNum = Number(musterRow.getAttribute("r"));
  const mergeCellsContainer = sheetDoc.querySelector("mergeCells");

  // Hilfsfunktion: Aktualisiert alle 'r'-Attribute einer geklonten Zeile auf neue Zeilennummer
  const updateRowNumber = (rowEl, neueRowNum) => {
    rowEl.setAttribute("r", neueRowNum);
    rowEl.querySelectorAll("c").forEach(c => {
      const oldRef = c.getAttribute("r") || "";
      const colMatch = oldRef.match(/^([A-Z]+)/);
      if (colMatch) c.setAttribute("r", colMatch[1] + neueRowNum);
    });
  };

  trs.forEach((tr, idx) => {
    const inputs = Array.from(tr.querySelectorAll('textarea'));
    let rowEl = alleRows[startProbenArrayIdx + idx];

    // Falls mehr Proben im Formular als in der Vorlage existieren -> Musterzeile inkl. Merges klonen
    if (!rowEl && musterRow) {
      rowEl = musterRow.cloneNode(true);
      const letzteRowEl = sheetData.querySelector("row:last-of-type");
      const neueRowNum = Number(letzteRowEl.getAttribute("r")) + 1;
      updateRowNumber(rowEl, neueRowNum);
      sheetData.appendChild(rowEl);

      // Horizontale Merges der Musterzeile auch für die neue Zeile im XML registrieren
      if (mergeCellsContainer && rowMerges[musterRowNum]) {
        rowMerges[musterRowNum].forEach(({ c1, c2 }) => {
          const mc = sheetDoc.createElementNS(ns, "mergeCell");
          mc.setAttribute("ref", `${numToCol(c1)}${neueRowNum}:${numToCol(c2)}${neueRowNum}`);
          mergeCellsContainer.appendChild(mc);
        });
      }
    }

    // Werte in die sichtbaren (ggf. verbundenen) Spalten der Zeile schreiben
    const vis = getVisibleCells(rowEl);
    inputs.forEach((inp, colIdx) => {
      if (vis[colIdx]) {
        setCellText(vis[colIdx].cell, inp.value);
      }
    });
  });

  // Überzählige leere Vorlagenzeilen am Ende entfernen (falls im Formular Zeilen gelöscht wurden)
  for (let i = startProbenArrayIdx + trs.length; i < alleRows.length; i++) {
    const delRowNum = Number(alleRows[i].getAttribute("r"));
    alleRows[i].remove();
    // Zugehörige mergeCells dieser gelöschten Zeile ebenfalls entfernen
    if (mergeCellsContainer) {
      mergeCellsContainer.querySelectorAll("mergeCell").forEach(mc => {
        const ref = mc.getAttribute("ref") || "";
        if (ref.endsWith(String(delRowNum))) mc.remove();
      });
    }
  }

  // Zähler im <mergeCells count="..."> aktualisieren, damit Excel beim Öffnen nicht meckert
  if (mergeCellsContainer) {
    const anzahlMerges = mergeCellsContainer.querySelectorAll("mergeCell").length;
    if (anzahlMerges > 0) {
      mergeCellsContainer.setAttribute("count", anzahlMerges);
    } else {
      mergeCellsContainer.remove();
    }
  }

  // 5. XML serialisieren und als ZIP/XLSX herunterladen
  const serializer = new XMLSerializer();
  const neueSheetXml = serializer.serializeToString(sheetDoc);
  const neueEintraege = { ...originalXlsxPaket.rawEntries };
  neueEintraege["xl/worksheets/sheet1.xml"] = new TextEncoder().encode(neueSheetXml);

  const zipBlob = baueZip(neueEintraege);
  const url = URL.createObjectURL(blob = zipBlob);
  const a = document.createElement("a");
  a.href = url;
  a.download = originalXlsxPaket.dateiname.replace(/\.xlsx$/i, "_bearbeitet.xlsx");
  a.click();
  URL.revokeObjectURL(url);
}

async function importXlsx() {
  const input = document.createElement("input");
  input.type = "file";
  input.accept = ".xlsx";

  input.onchange = async (event) => {
    const datei = event.target.files[0];
    if (!datei) return;

    const buffer = await datei.arrayBuffer();
    const bytes = new Uint8Array(buffer);
    const view = new DataView(buffer);

    const rawEntries = {};
    const dateien = {};
    let offset = 0;

    while (offset < bytes.length - 4 && view.getUint32(offset, true) === 0x04034b50) {
      const methode = view.getUint16(offset + 8, true);
      const compSize = view.getUint32(offset + 18, true);
      const nameLen = view.getUint16(offset + 26, true);
      const extraLen = view.getUint16(offset + 28, true);
      const name = new TextDecoder().decode(bytes.slice(offset + 30, offset + 30 + nameLen));
      const start = offset + 30 + nameLen + extraLen;
      const rohdaten = bytes.slice(start, start + compSize);

      let entpackt;
      if (methode === 0) {
        entpackt = rohdaten;
      } else if (methode === 8) {
        const ds = new DecompressionStream("deflate-raw");
        const writer = ds.writable.getWriter();
        writer.write(rohdaten);
        writer.close();
        entpackt = new Uint8Array(await new Response(ds.readable).arrayBuffer());
      }

      rawEntries[name] = entpackt;
      if (name.endsWith(".xml") || name.endsWith(".rels")) {
        dateien[name] = new TextDecoder().decode(entpackt);
      }
      offset = start + compSize;
    }

    originalXlsxPaket = { dateiname: datei.name, rawEntries, dateien };

    const parser = new DOMParser();
    const strings = [];
    if (dateien["xl/sharedStrings.xml"]) {
      const ssDoc = parser.parseFromString(dateien["xl/sharedStrings.xml"], "text/xml");
      ssDoc.querySelectorAll("si").forEach(si => {
        strings.push(Array.from(si.querySelectorAll("t")).map(t => t.textContent).join(""));
      });
    }

    const sheetDoc = parser.parseFromString(dateien["xl/worksheets/sheet1.xml"], "text/xml");

    // 1. Zusammengefügte Zellen (mergeCells) kartieren: jede Nebenzelle verweist auf ihre Startzelle
    const colToNum = col => col.split("").reduce((acc, c) => acc * 26 + c.charCodeAt(0) - 64, 0);
    const numToCol = num => {
      let s = "";
      while (num > 0) {
        let m = (num - 1) % 26;
        s = String.fromCharCode(65 + m) + s;
        num = Math.floor((num - m) / 26);
      }
      return s;
    };

    const mergeMap = {};
    sheetDoc.querySelectorAll("mergeCell").forEach(mc => {
      const ref = mc.getAttribute("ref");
      if (!ref || !ref.includes(":")) return;
      const [startRef, endRef] = ref.split(":");
      const m1 = startRef.match(/^([A-Z]+)(\d+)$/);
      const m2 = endRef.match(/^([A-Z]+)(\d+)$/);
      if (!m1 || !m2) return;

      const c1 = colToNum(m1[1]), c2 = colToNum(m2[1]);
      const r1 = Number(m1[2]), r2 = Number(m2[2]);

      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          const currRef = numToCol(c) + r;
          if (currRef !== startRef) {
            mergeMap[currRef] = startRef;
          }
        }
      }
    });

    // 2. Alle vorhandenen Zellwerte nach Koordinate speichern (inkl. Auflösung vertikaler Merges)
    const cellValues = {};
    sheetDoc.querySelectorAll("row c").forEach(cell => {
      const ref = cell.getAttribute("r") || "";
      const typ = cell.getAttribute("t");
      const v = cell.querySelector("v")?.textContent ?? "";

      let wert = v;
      if (typ === "s") wert = strings[Number(v)] || "";
      else if (typ === "inlineStr") wert = cell.querySelector("t")?.textContent || "";

      cellValues[ref] = wert;
    });

    // 3. Zeilen auslesen und horizontale Merges ohne Lücken zusammenfassen
    const alleRows = Array.from(sheetDoc.querySelectorAll("row"));
    const parsedRows = alleRows.map(row => {
      const werte = [];
      let letzterMergeStart = null;

      row.querySelectorAll("c").forEach(cell => {
        const ref = cell.getAttribute("r") || "";
        const mergeStart = mergeMap[ref] || ref;

        // Gehört diese Zelle zum selben horizontalen Merge wie die vorherige -> überspringen
        if (mergeStart === letzterMergeStart) return;
        letzterMergeStart = mergeStart;

        const wert = cellValues[mergeStart] ?? "";
        werte.push(wert);
      });

      return werte;
    });

    // 4. Kopfzeile der Probentabelle finden ("Nr" und "Probe")
    const headerIndex = parsedRows.findIndex(cols =>
      (cols[0] || "").trim().replace(/\.$/, "") === "Nr" &&
      (cols[1] || "").trim() === "Probe"
    );

    let probenRows = [];

    if (headerIndex > 0) {
      // Stammdaten aus dem Bereich oberhalb der Probentabelle zuordnen
      const stammMap = {};
      parsedRows.slice(0, headerIndex).forEach(cols => {
        const key = (cols[0] || "").trim().replace(/:$/, "");
        if (key) stammMap[key] = (cols[1] || "").trim();
      });

      document.querySelectorAll('table.info tr').forEach(tr => {
        const cells = tr.querySelectorAll('td');
        if (cells.length >= 2) {
          const key = cells[0].textContent.trim().replace(/:$/, "");
          const field = cells[1].querySelector('input, textarea, select');
          if (field && Object.prototype.hasOwnProperty.call(stammMap, key)) {
            field.value = stammMap[key];
          }
        }
      });

      probenRows = parsedRows.slice(headerIndex + 1);
    } else {
      // Fallback, falls keine Stammdaten darüber stehen
      probenRows = parsedRows.slice(1);
    }

    // 5. Probenzeilen in #tbody schreiben (komplett leere Zeilen am Ende ignorieren)
    const gefilterteProben = probenRows.filter(r => r.some(w => (w || "").trim() !== ""));
    const trs = stelleZeilenSicher(gefilterteProben.length);

    gefilterteProben.forEach((werte, index) => {
      const inputs = trs[index].querySelectorAll("textarea");
      werte.forEach((wert, colIdx) => {
        if (inputs[colIdx] && wert !== undefined) {
          inputs[colIdx].value = wert;
        }
      });
    });
  };

  input.click();
}

function baueZip(eintraege) {
  const crcTable = new Uint32Array(256).map((_, n) => {
    let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    return c >>> 0;
  });
  const crc32 = (buf) => {
    let crc = 0xffffffff;
    for (let i = 0; i < buf.length; i++) crc = crcTable[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  };

  const parts = [], central = [];
  let offset = 0;
  const enc = new TextEncoder();

  for (const [name, data] of Object.entries(eintraege)) {
    const nameBytes = enc.encode(name);
    const crc = crc32(data);
    const lh = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(lh.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, data.length, true);
    lv.setUint32(22, data.length, true);
    lv.setUint16(26, nameBytes.length, true);
    lh.set(nameBytes, 30);

    const cd = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(cd.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, data.length, true);
    cv.setUint32(24, data.length, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint32(42, offset, true);
    cd.set(nameBytes, 46);

    parts.push(lh, data);
    central.push(cd);
    offset += lh.length + data.length;
  }

  const cdSize = central.reduce((s, b) => s + b.length, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(8, central.length, true);
  ev.setUint16(10, central.length, true);
  ev.setUint32(12, cdSize, true);
  ev.setUint32(16, offset, true);

  return new Blob([...parts, ...central, eocd], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  });
}
