import type { Ora } from "./types/Oreo";
import ExcelJS from "exceljs";
function App() {
  const tablapath = "src/Data/Megtartott_órák_export_MINTA.xlsx";
  const Beolvasas = () => {
    const workbook = new ExcelJS.Workbook();
    workbook.xlsx.readFile(tablapath);
    const worksheet = workbook.getWorksheet("Megtartott tanórák teljes");
    if (!worksheet) {
      throw new Error("A munkafelület nem található!");
    }
    worksheet.eachRow((row, rowNumber) => {
      console.log(`Row ${rowNumber}:`, row.values);
    });
  };

  const Exportalas = () => {};
  return <></>;
}
export default App;
