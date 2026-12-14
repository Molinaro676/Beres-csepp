import ExcelJS from "exceljs";
import pdfMake from "pdfmake/build/pdfmake";
import pdfFonts from "pdfmake/build/vfs_fonts";

// pdfmake 0.2.x: a vfs_fonts közvetlenül a vfs objektumot adja (régebbi verzióknál .pdfMake.vfs)
(pdfMake as any).vfs = (pdfFonts as any).pdfMake?.vfs ?? pdfFonts;

type Ora = { datum: Date; tanar: string; osztaly: string; tantargy: string };
type Csoport = {
  osztaly: string;
  tantargy: string;
  napok: Map<string, number>; // "2026.11.03" -> óraszám
};

const HONAPOK = [
  "JAN.",
  "FEB.",
  "MÁRC.",
  "ÁPR.",
  "MÁJ.",
  "JÚN.",
  "JÚL.",
  "AUG.",
  "SZEPT.",
  "OKT.",
  "NOV.",
  "DEC.",
];
const SOR_SZINEK = ["#FFFF00", "#DDE8F4", "#E2EFDA"]; // sárga, kék, zöld – a minta szerint, ismétlődve
const FEJLEC_SZIN = "#F19A7A";

const pad = (n: number) => String(n).padStart(2, "0");
const datumSzoveg = (d: Date) =>
  `${d.getFullYear()}.${pad(d.getMonth() + 1)}.${pad(d.getDate())}`;
const ft = (n: number) => n.toLocaleString("hu-HU") + " Ft";

const szoveg = (v: ExcelJS.CellValue): string => {
  if (v == null) return "";
  if (typeof v === "object") {
    if ("richText" in v)
      return v.richText
        .map((r) => r.text)
        .join("")
        .trim();
    if ("result" in v) return String(v.result ?? "").trim();
    if ("text" in v) return String((v as any).text ?? "").trim();
  }
  return String(v).trim();
};

/** Beolvassa a munkalapot, csak a megtartott órákat adja vissza. */
export function oraklistaBeolvasas(ws: ExcelJS.Worksheet): Ora[] {
  const orak: Ora[] = [];
  ws.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return; // fejléc
    const datum = row.getCell(1).value; // A: Óra kezdete
    if (!(datum instanceof Date)) return;

    const allapot = szoveg(row.getCell(11).value).toLowerCase(); // K
    if (!allapot.startsWith("megtartott")) return; // az elmaradtakat kihagyjuk

    const eredeti = szoveg(row.getCell(5).value); // E
    const helyettesito = szoveg(row.getCell(6).value); // F
    const tanar = helyettesito || eredeti; // az tartotta meg az órát, aki ténylegesen bent volt
    if (!tanar) return;

    orak.push({
      // az ExcelJS UTC-ként adja a dátumot, így a helyi napot UTC-ből olvassuk ki
      datum: new Date(
        datum.getUTCFullYear(),
        datum.getUTCMonth(),
        datum.getUTCDate(),
      ),
      tanar,
      osztaly: szoveg(row.getCell(8).value), // H
      tantargy: szoveg(row.getCell(9).value), // I
    });
  });
  return orak;
}

/** tanár + hónap szerint csoportosít, azon belül osztály+tantárgy szerint, napokra összesítve. */
function csoportosit(orak: Ora[]) {
  const oldalak = new Map<
    string,
    { tanar: string; honap: string; csoportok: Map<string, Csoport> }
  >();
  for (const o of orak) {
    const honapKulcs = `${o.datum.getFullYear()}-${pad(o.datum.getMonth() + 1)}`;
    const kulcs = `${o.tanar}|${honapKulcs}`;
    if (!oldalak.has(kulcs)) {
      oldalak.set(kulcs, {
        tanar: o.tanar,
        honap: HONAPOK[o.datum.getMonth()],
        csoportok: new Map(),
      });
    }
    const oldal = oldalak.get(kulcs)!;
    const gk = `${o.osztaly}|${o.tantargy}`;
    if (!oldal.csoportok.has(gk)) {
      oldal.csoportok.set(gk, {
        osztaly: o.osztaly,
        tantargy: o.tantargy,
        napok: new Map(),
      });
    }
    const napok = oldal.csoportok.get(gk)!.napok;
    const nap = datumSzoveg(o.datum);
    napok.set(nap, (napok.get(nap) ?? 0) + 1);
  }
  return [...oldalak.values()].sort((a, b) =>
    a.tanar.localeCompare(b.tanar, "hu"),
  );
}

const fejlecCella = (text: string) => ({
  text,
  bold: true,
  alignment: "center",
  fillColor: FEJLEC_SZIN,
  margin: [0, 8, 0, 8],
});

function oldalTartalom(
  oldal: ReturnType<typeof csoportosit>[number],
  oradij: number,
  elsoOldal: boolean,
): any[] {
  const csoportok = [...oldal.csoportok.values()].sort(
    (a, b) =>
      a.osztaly.localeCompare(b.osztaly, "hu", { numeric: true }) ||
      a.tantargy.localeCompare(b.tantargy, "hu"),
  );
  const osszes = csoportok.reduce(
    (s, c) => s + [...c.napok.values()].reduce((x, y) => x + y, 0),
    0,
  );

  const body: any[][] = [
    [
      fejlecCella("Oktató neve"),
      fejlecCella("Osztály\nés csoport"),
      fejlecCella("Tantárgy (téma)"),
      fejlecCella(`${oldal.honap}\n\nellátott órák\nszáma`),
      fejlecCella("Időpontja"),
    ],
  ];

  csoportok.forEach((c, i) => {
    const szin = SOR_SZINEK[i % SOR_SZINEK.length];
    const ora = [...c.napok.values()].reduce((x, y) => x + y, 0);
    const idopontok = [...c.napok.entries()]
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([nap, db]) => `${nap} ${db} óra`)
      .join("\n");
    body.push([
      i === 0
        ? {
            text: oldal.tanar,
            bold: true,
            alignment: "center",
            rowSpan: csoportok.length,
            margin: [0, 8, 0, 0],
          }
        : {},
      { text: c.osztaly, fillColor: szin },
      { text: c.tantargy, fillColor: szin },
      { text: String(ora), alignment: "center", fillColor: szin },
      {
        text: idopontok,
        alignment: "center",
        fillColor: szin,
        lineHeight: 1.1,
      },
    ]);
  });

  body.push([
    {
      text: "Összesen",
      bold: true,
      alignment: "center",
      colSpan: 3,
      margin: [0, 5, 0, 5],
    },
    {},
    {},
    {
      text: String(osszes),
      bold: true,
      alignment: "center",
      margin: [0, 5, 0, 5],
    },
    { text: "" },
  ]);
  body.push([
    {
      text:
        oradij > 0
          ? `Kifizetendő bruttó összeg (összes óra * ${oradij.toLocaleString("hu-HU")} Ft/óra)`
          : "Kifizetendő bruttó összeg (összes óra * xxxx Ft/óra)",
      bold: true,
      alignment: "center",
      colSpan: 3,
      margin: [0, 8, 0, 8],
    },
    {},
    {},
    {
      text: oradij > 0 ? ft(osszes * oradij) : "számolt összeg",
      bold: true,
      alignment: "center",
      margin: [0, 5, 0, 5],
    },
    { text: "" },
  ]);

  return [
    {
      ...(elsoOldal ? {} : { pageBreak: "before" }),
      table: {
        headerRows: 1,
        dontBreakRows: true,
        widths: [110, 130, "*", 80, 140],
        body,
      },
      layout: {
        hLineWidth: () => 0.7,
        vLineWidth: () => 0.7,
        hLineColor: () => "#000000",
        vLineColor: () => "#000000",
        paddingTop: () => 4,
        paddingBottom: () => 4,
      },
    },
  ];
}

export function dokumentumDefinicio(orak: Ora[], oradij: number): any {
  const oldalak = csoportosit(orak);
  return {
    pageSize: "A4",
    pageOrientation: "landscape",
    pageMargins: [30, 30, 30, 30],
    defaultStyle: { font: "Roboto", fontSize: 9 },
    info: { title: "Megtartott órák – tanári összesítő" },
    content: oldalak.flatMap((o, i) => oldalTartalom(o, oradij, i === 0)),
  };
}

/** Az Excel (ArrayBuffer) alapján PDF-et készít, tanárokra bontva, tanáronként új oldallal. */
export async function exportPdf(
  buffer: ArrayBuffer,
  oradij = 0,
  munkalapNev = "Megtartott tanórák teljes",
) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);
  const ws = workbook.getWorksheet(munkalapNev) ?? workbook.worksheets[0];
  if (!ws) throw new Error("A munkalap nem található!");

  const orak = oraklistaBeolvasas(ws);
  if (orak.length === 0) throw new Error("Nincs megtartott óra a fájlban!");
  return dokumentumDefinicio(orak, oradij);
}

export function pdfLetoltes(
  docDef: any,
  fajlnev = "Megtartott_orak_tanaronkent.pdf",
) {
  pdfMake.createPdf(docDef).download(fajlnev);
}
