import { useEffect, useState } from "react";
import ExcelJS from "exceljs";

function App() {
  const [adatok, setAdatok] = useState<any[]>([]);
  const [betoltes, setBetoltes] = useState(true);
  const [hiba, setHiba] = useState("");

  const Beolvasas = async () => {
    try {
      const workbook = new ExcelJS.Workbook();

      const response = await fetch("/Megtartott_órák_export_MINTA.xlsx");

      console.log("HTTP státusz:", response.status);
      console.log("Content-Type:", response.headers.get("content-type"));

      if (!response.ok) {
        throw new Error("Nem található az Excel-fájl!");
      }

      const buffer = await response.arrayBuffer();

      console.log("Fájl mérete:", buffer.byteLength, "byte");
      console.log(
        "Első bájtok:",
        Array.from(new Uint8Array(buffer).slice(0, 4)),
      );

      await workbook.xlsx.load(buffer);

      const worksheet = workbook.getWorksheet("Megtartott tanórák teljes");

      if (!worksheet) {
        throw new Error("A munkalap nem található!");
      }

      worksheet.eachRow((row, rowNumber) => {
        console.log(`Row ${rowNumber}:`, row.values);
      });

      console.log("SIKERES EXCEL BEOLVASÁS!");
    } catch (error) {
      console.error("Hiba az Excel beolvasásakor:", error);
    }
  };

  useEffect(() => {
    Beolvasas();
  }, []);

  return (
    <div>
      <h1>Excel beolvasás tesztelése</h1>

      <button onClick={Beolvasas}>Excel beolvasása</button>
    </div>
  );
}

export default App;
