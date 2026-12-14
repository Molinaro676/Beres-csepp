import { useState } from "react";
import { exportPdf, pdfLetoltes } from "./exportPdf";

const XLSX_URL = "/Megtartott_órák_export_MINTA.xlsx";

function App() {
  const [oradij, setOradij] = useState(0);
  const [hiba, setHiba] = useState("");

  const Export = async () => {
    try {
      setHiba("");
      const response = await fetch(XLSX_URL);
      if (!response.ok) throw new Error("Nem található az Excel-fájl!");
      const buffer = await response.arrayBuffer();

      const docDef = await exportPdf(buffer, oradij);
      pdfLetoltes(docDef, "Megtartott_orak_tanaronkent.pdf");
    } catch (error) {
      console.error("Hiba az exportálás közben:", error);
      setHiba(error instanceof Error ? error.message : String(error));
    }
  };

  return (
    <div>
      <h1>Megtartott órák exportja</h1>
      <label>
        Óradíj (Ft/óra):{" "}
        <input
          type="number"
          min={0}
          value={oradij}
          onChange={(e) => setOradij(Number(e.target.value))}
        />
      </label>{" "}
      <button onClick={Export}>PDF exportálása</button>
      {hiba && <p style={{ color: "red" }}>{hiba}</p>}
    </div>
  );
}

export default App;
