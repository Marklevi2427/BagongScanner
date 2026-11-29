import React, { useMemo } from "react";
import { useState, useEffect } from "react";
import * as XLSX from "xlsx";
import { QRCodeSVG } from "qrcode.react";

const DB_NAME = "BarcodeScannerDB";
const STORE_NAME = "excelDatabase";
const DB_VERSION = 1;

// Open IndexedDB
const openDatabase = () => {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);

    request.onupgradeneeded = (event) => {
      const db = event.target.result;

      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };

    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
};

// Save Excel records
const saveExcelToDB = async (products, fileName) => {
  const db = await openDatabase();

  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, "readwrite");
    const store = transaction.objectStore(STORE_NAME);

    store.put(
      {
        products,
        fileName,
        uploadedAt: new Date().toISOString(),
      },
      "products",
    );

    transaction.oncomplete = () => {
      db.close();
      resolve(true);
    };

    transaction.onerror = () => {
      db.close();
      reject(transaction.error);
    };

    transaction.onabort = () => {
      db.close();
      reject(transaction.error);
    };
  });
};

// Load saved Excel records
const loadExcelFromDB = async () => {
  const db = await openDatabase();

  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, "readonly");
    const store = transaction.objectStore(STORE_NAME);
    const request = store.get("products");

    request.onsuccess = () => {
      resolve(request.result || null);
    };

    request.onerror = () => {
      reject(request.error);
    };

    transaction.oncomplete = () => db.close();
    transaction.onerror = () => db.close();
  });
};

const Home = () => {
  const [products, setProducts] = useState([]);
  const [barcode, setBarcode] = useState(" ");
  const [result, setResult] = useState(null);
  const [quantity, setQuantity] = useState("");
  const [totalRoll, setTotalRoll] = useState([]);
  const [barcodeData, setBarcodeData] = useState([]);
  const [fileName, setFileName] = useState("");
  const [loading, setLoading] = useState(false);
  const [secretCode, setSecretCode] = useState(false);

  const [isRestoring, setIsRestoring] = useState(true);

  useEffect(() => {
    const restoreDatabase = async () => {
      try {
        const savedData = await loadExcelFromDB();

        if (savedData && savedData.products) {
          setProducts(savedData.products);
          setFileName(savedData.fileName || "");

          console.log(
            "Excel database restored:",
            savedData.products.length,
            "records",
          );
        } else {
          console.log("No saved Excel database found.");
        }
      } catch (error) {
        console.error("Failed to restore Excel database:", error);
      } finally {
        setIsRestoring(false);
      }
    };

    restoreDatabase();
  }, []);

  const handleExcelUpload = async (e) => {
    const file = e.target.files[0];

    if (!file) return;

    try {
      setLoading(true);

      const data = await file.arrayBuffer();

      const workbook = XLSX.read(data, {
        type: "array",
        raw: true,
      });

      const worksheet = workbook.Sheets[workbook.SheetNames[0]];

      const json = XLSX.utils.sheet_to_json(worksheet, {
        defval: "",
        raw: true,
      });

      if (json.length === 0) {
        throw new Error("Excel file is empty.");
      }

      // Save Excel records permanently in IndexedDB
      await saveExcelToDB(json, file.name);

      // Update React state
      setProducts(json);
      setFileName(file.name);

      alert(`Successfully saved ${json.length} records!`);
    } catch (error) {
      console.error(error);
      alert(error.message || "Failed to upload Excel file.");
    } finally {
      setLoading(false);
      setSecretCode(false);
      e.target.value = "";
    }
  };

  const scannedCode = barcode.trim().toLowerCase();
  // SECRET CODE
  if (scannedCode === "윤서준") {
    setSecretCode(true);
    setBarcode("");
    alert("Excel upload unlocked!");
    return;
  }

  const isValidBarcode = (code) => {
    const barcodePattern =
      /^\d{6}E-S[A-Z0-9]-(?:\d{2}[a-zA-Z]|\d{2}|\d{3})-\d{2}[A-Z]\|\d{5}\|P$/i;

    return (
      typeof code === "string" && code.length <= 26 && barcodePattern.test(code)
    );
  };

  const productMap = useMemo(() => {
    const map = new Map();

    products.forEach((item) => {
      const code = String(item["Primary Code"]).trim();

      if (code) {
        map.set(code, item);
      }
    });

    return map;
  }, [products]);

  const handleScan = (e) => {
    e.preventDefault();

    const scannedCode = barcode.trim();
    if (!isValidBarcode(scannedCode)) {
      alert("REJECTED: Invalid barcode length or format!");
      setBarcode("");
      return;
    }

    if (!scannedCode) return;

    // 1. Reject duplicate scans
    const isDuplicate = totalRoll.some((item) => item === scannedCode);

    if (isDuplicate) {
      alert("REJECTED: This item has already been scanned!");
      setBarcode("");
      return;
    }

    // 2. Extract item code
    const scannedItemCode = scannedCode.split("|")[1];

    if (!scannedItemCode) {
      setBarcode("");
      return;
    }
    // 3. Check if product code matches previous scans
    if (totalRoll.length > 0) {
      const existingItemCode = totalRoll[0].split("|")[1];

      if (scannedItemCode !== existingItemCode) {
        alert(
          `REJECTED: Different product code!\n\nExpected: ${existingItemCode}\nScanned: ${scannedItemCode}`,
        );
        setBarcode("");
        return;
      }
    }

    // 3. Find product in Excel (Grade and Size)

    const found = productMap.get(scannedItemCode);

    if (!found) {
      alert("Product not found!");
      setBarcode("");
      return;
    }

    // 4. Add scanned barcode
    setTotalRoll((prev) => [...prev, scannedCode]);

    let initialData = [];
    initialData.push(scannedCode);
    setBarcodeData((prev) => [...prev, scannedCode]);
    // 5. Update product information
    setResult(found);

    setBarcode("");
  };

  const oldestRoll = useMemo(() => {
    if (totalRoll.length === 0) return "";

    return [...totalRoll].sort((a, b) => {
      const dateA = a.split("|")[0].slice(0, 6);
      const dateB = b.split("|")[0].slice(0, 6);

      return dateA.localeCompare(dateB);
    })[0];
  }, [totalRoll]);

  const oldestDate = oldestRoll
    ? `20${oldestRoll.split("|")[0].slice(0, 6)}`
    : "";

  const handleReset = () => {
    const confirmReset = window.confirm(
      "Are you sure you want to reset all scanned data?",
    );

    if (!confirmReset) return;

    setBarcodeData([]);
    setTotalRoll([]);
    setResult(null);
    setQuantity("");
    setBarcode("");
  };

  return (
    <div className="min-h-screen relative flex items-center justify-center p-5 bg-linear-to-br from-blue-100 via-blue-200 to-slate-100">
      {isRestoring ? (
        <p>Restoring Excel database...</p>
      ) : products.length > 0 ? (
        <p className="text-green-600"></p>
      ) : (
        <p className="text-red-500">
          No Excel database found. Please upload your Excel file.
        </p>
      )}

      {secretCode && (
        <div className="flex items-center gap-3">
          <label className="cursor-pointer bg-blue-600 hover:bg-blue-700 text-white px-5 py-3 rounded-lg font-medium">
            Upload Excel Database
            <input
              type="file"
              accept=".xlsx,.xls"
              onChange={handleExcelUpload}
              className="hidden"
            />
          </label>

          <div className="text-sm text-gray-600">
            {fileName ? `Loaded: ${fileName}` : "No Excel database loaded"}
          </div>
        </div>
      )}

      {result && (
        <button
          type="button"
          onClick={handleReset}
          className="absolute top-12 left-80 px-6 py-4 rounded-2xl
  bg-white/50 backdrop-blur-xl
  border border-white/70
  shadow-[0_15px_40px_rgba(30,64,175,0.12)]
  text-red-600 font-bold
  hover:bg-red-500 hover:text-white
  transition-all duration-200"
        >
          Reset All Data
        </button>
      )}

      {result && (
        <div
          className="absolute top-12 right-10 w-105 max-h-[80vh] p-6 rounded-3xl
    bg-white/50 backdrop-blur-xl
    border border-white/70
    shadow-[0_15px_40px_rgba(30,64,175,0.12)]"
        >
          {/* Header */}
          <div className="flex items-center justify-between mb-5">
            <div>
              <h2 className="text-xl font-bold text-blue-900">Scanned Data</h2>
              <p className="text-sm text-slate-500 mt-1">
                Barcode scan history
              </p>
            </div>

            <div className="px-3 py-1.5 rounded-full bg-blue-100/80 text-blue-700 text-xl font-bold">
              {barcodeData.length} 개
            </div>
          </div>

          {/* Barcode List */}
          <div className="flex flex-col gap-3 max-h-[60vh] overflow-y-auto pr-2">
            {barcodeData.map((code, index) => (
              <div
                key={index}
                className="flex items-center gap-3 p-4 rounded-xl
          bg-white/70 border border-white/80
          shadow-sm transition-all duration-200
          hover:bg-white/90"
              >
                {/* Number */}
                <div className="shrink-0 w-9 h-9 rounded-lg bg-blue-100 flex items-center justify-center">
                  <span className="text-sm font-bold text-blue-700">
                    {index + 1}
                  </span>
                </div>

                {/* Barcode */}
                <p className="text-sm font-semibold text-slate-700 break-all">
                  {code}
                </p>
              </div>
            ))}

            {/* Empty State */}
            {barcodeData.length === 0 && (
              <p className="text-center text-slate-400 py-8">
                No barcode scanned yet.
              </p>
            )}
          </div>
        </div>
      )}

      {/* Glassmorphism Card */}
      <div
        className="w-full  max-w-md p-8 sm:p-10 rounded-3xl
      bg-white/50 backdrop-blur-xl
      border border-white/70
      shadow-[0_15px_40px_rgba(30,64,175,0.12)]"
      >
        <h1 className="text-3xl font-bold text-blue-900 text-center mb-8">
          Barcode Lookup
        </h1>

        <form onSubmit={handleScan}>
          <input
            className="w-full px-4 py-4 rounded-xl
            bg-white/80 border border-slate-200
            text-slate-800 placeholder-slate-400
            outline-none transition-all duration-200
            focus:border-blue-400
            focus:ring-4 focus:ring-blue-500/10"
            value={barcode}
            onChange={(e) => setBarcode(e.target.value)}
            placeholder="Scan barcode..."
            autoFocus
          />
        </form>

        {result ? (
          <div className="result-container mt-6">
            {/* Printable Area */}
            <div className="print-area mx-auto p-3 bg-white">
              <div className="border-[3px] border-slate-800 rounded-lg overflow-hidden text-slate-800">
                <div className="grid grid-cols-[1fr_3fr]">
                  {/* Grade */}
                  <div className="bg-slate-100 px-3 py-5 font-bold border-r-[3px] border-b-[3px] border-slate-800 text-xl uppercase">
                    Grade
                  </div>
                  <div className="px-3 py-5 border-b-[3px] border-slate-800 flex items-center justify-center font-semibold text-3xl uppercase">
                    {result.Grade}
                  </div>

                  {/* Size */}
                  <div className="bg-slate-100 px-3 py-5 font-bold border-r-[3px] border-b-[3px] border-slate-800 text-xl uppercase">
                    Size
                  </div>
                  <div className="px-3 py-5 border-b-[3px] border-slate-800 flex items-center justify-center font-semibold text-3xl uppercase">
                    {result.Size} x {result.Meter}
                  </div>

                  {/* Roll */}
                  <div className="bg-slate-100 px-3 py-5 font-bold border-r-[3px] border-b-[3px] border-slate-800 text-xl uppercase">
                    Qty
                  </div>
                  <div className="px-3 py-5 border-b-[3px] border-slate-800 flex items-center justify-center font-semibold text-3xl uppercase">
                    {quantity !== "" ? quantity : totalRoll.length} Roll
                  </div>
                  {/* rack number */}
                  <div className="bg-slate-100 px-3 py-5 font-bold border-r-[3px] border-b-[3px] border-slate-800 text-xl uppercase">
                    Rack
                  </div>
                  <div className="px-3 py-5 border-b-[3px] border-slate-800 flex items-center justify-center font-extrabold text-3xl uppercase">
                    <strong>{result.Rack_no}</strong>
                  </div>

                  {/* Code */}
                  <div className="bg-slate-100 px-3 py-5 font-bold border-r-[3px] border-slate-800 text-xl uppercase">
                    Lot
                  </div>
                  <div className="px-3 py-5 flex items-center justify-center font-semibold text-3xl uppercase">
                    {oldestDate}
                  </div>
                </div>
              </div>
            </div>

            {/* Quantity Input */}
            <div className="quantity-input mt-5">
              <label className="block text-sm font-semibold text-slate-700 mb-2">
                Quantity
              </label>

              <input
                type="number"
                min="1"
                value={quantity}
                onChange={(e) => setQuantity(e.target.value)}
                className="w-full px-4 py-3 rounded-xl border border-slate-200 bg-white text-slate-800 outline-none focus:ring-4 focus:ring-blue-500/10 focus:border-blue-400"
              />
            </div>

            {/* Print Button */}
            <button
              type="button"
              onClick={() => window.print()}
              disabled={Number(quantity || totalRoll.length) < 1}
              className="print-button w-full mt-5 py-3 rounded-xl bg-blue-600 hover:bg-blue-700 text-white font-semibold transition disabled:opacity-50"
            >
              Print
            </button>
          </div>
        ) : (
          barcode === "" && (
            <p className="text-sm text-slate-500 text-center mt-6">
              Scan a barcode to search.
            </p>
          )
        )}
      </div>
    </div>
  );
};

export default Home;
