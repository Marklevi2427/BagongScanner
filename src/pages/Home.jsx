import { useMemo, useRef } from "react";
import { useState, useEffect } from "react";
import * as XLSX from "xlsx";
import { formatDate } from "../components/dateFormat";
import LoadingSpinner from "../components/LoadingSpinner";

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
  const [barcode, setBarcode] = useState("");
  const [result, setResult] = useState(null);
  const [quantity, setQuantity] = useState("");
  const [totalRoll, setTotalRoll] = useState([]);
  const [barcodeData, setBarcodeData] = useState([]);
  const [fileName, setFileName] = useState("");
  const [loading, setLoading] = useState(false);
  const [secretCode, setSecretCode] = useState(false);
  const [spinner, setSpinner] = useState(false);
  const [isRestoring, setIsRestoring] = useState(true);

  useEffect(() => {
    const restoreDatabase = async () => {
      try {
        const savedData = await loadExcelFromDB();

        if (savedData && savedData.products) {
          setProducts(savedData.products);
          setFileName(savedData.fileName || "");

          console.log(
            "엑셀 데이터가 복원되었습니다.:",
            savedData.products.length,
            "records",
          );
        } else {
          console.log("저장된 엑셀 데이터가 없습니다.");
        }
      } catch (error) {
        console.error("엑셀 데이터베이스 복구 실패:", error);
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
        throw new Error("엑셀 파일이 비어 있습니다..");
      }

      // Save Excel records permanently in IndexedDB
      await saveExcelToDB(json, file.name);

      // Update React state
      setProducts(json);
      setFileName(file.name);

      alert(`저장 완료! ${json.length}!`);
    } catch (error) {
      console.error(error);
      alert(error.message || "엑셀 파일 업로드에 실패했습니다..");
    } finally {
      setLoading(false);
      setSecretCode(false);
      e.target.value = "";
    }
  };

  const scannedCode = barcode.trim().toLowerCase();
  // SECRET CODE
  if (scannedCode === "1234567") {
    setSecretCode(true);
    setBarcode("");
    alert("엑셀 업로드 활성화!");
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
      alert("오류: 올바르지 않은 바코드 형식입니다.!");
      setBarcode("");
      return;
    }

    if (!scannedCode) return;

    // 1. Reject duplicate scans
    const isDuplicate = totalRoll.some((item) => item === scannedCode);

    if (isDuplicate) {
      alert("이미 스캔된 항목입니다.");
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
          `제품 코드가 일치하지 않습니다!.\n\nExpected: ${existingItemCode}\nScanned: ${scannedItemCode}`,
        );
        setBarcode("");
        return;
      }
    }

    // 3. Find product in Excel (Grade and Size)

    const found = productMap.get(scannedItemCode);

    if (!found) {
      alert("일치하는 제품이 없습니다.");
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
    setSpinner(true);

    setBarcodeData([]);
    setTotalRoll([]);
    setResult(null);
    setQuantity("");
    setBarcode("");

    setTimeout(() => {
      window.location.reload();
    }, 300);
  };

  const barcodeInputRef = useRef(null);

  useEffect(() => {
    barcodeInputRef.current?.focus();
  }, []);
  return (
    <div className="min-h-screen relative flex items-center justify-center p-5 bg-linear-to-br from-blue-100 via-blue-200 to-slate-100">
      {spinner && (
        <div className="fixed inset-0 z-999 flex items-center justify-center bg-white backdrop-blur-sm">
          <LoadingSpinner />
        </div>
      )}
      {isRestoring ? (
        <p>엑셀 데이터베이스 복원 중...</p>
      ) : products.length > 0 ? (
        <p className="text-green-600 absolute top-25"></p>
      ) : (
        <p className="text-red-500 absolute top-10">
          엑셀 데이터베이스를 찾을 수 없습니다.
        </p>
      )}

      {secretCode && (
        <div className="flex items-center gap-3 absolute top-40">
          <label className="cursor-pointer bg-blue-600 hover:bg-blue-700 text-white px-5 py-3 rounded-lg font-medium">
            엑셀 파일을 업로드하세요.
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
              <p className="text-sm text-slate-500 mt-1">바코드 스캔 기록</p>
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
                스캔된 바코드가 없습니다.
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
          바코드 조회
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
            placeholder="바코드를 입력하세요..."
            ref={barcodeInputRef}
          />
        </form>

        {result ? (
          <div className="result-container mt-6">
            {/* Printable Area */}
            <div className="print-area mx-auto p-3 bg-white">
              <div className="border-[3px] border-black rounded-lg overflow-hidden text-black bg-white text-center">
                <div className="grid grid-cols-[1fr_3fr]">
                  {/* Grade */}
                  <div className="flex items-center justify-center bg-slate-100 px-3 py-5 font-semibold border-r-[3px] border-b-[3px] border-black text-xl uppercase">
                    Grade
                  </div>
                  <div className="px-3 py-5 border-b-[3px] border-black flex items-center justify-center font-bold text-[28px] uppercase">
                    {result.Grade.length > 10
                      ? `${result.Grade.slice(0, 10)}*)`
                      : result.Grade}
                  </div>

                  {/* Size */}
                  <div className="flex items-center justify-center bg-slate-100 px-3 py-5 font-semibold border-r-[3px] border-b-[3px] border-black text-xl uppercase">
                    Size
                  </div>
                  <div className="px-3 py-5 border-b-[3px] border-black flex items-center justify-center font-bold text-[28px] uppercase">
                    {result.Size}
                    {result.Meter}
                  </div>

                  {/* Roll */}
                  <div className="flex items-center justify-center bg-slate-100 px-3 py-5 font-semibold border-r-[3px] border-b-[3px] border-black text-xl uppercase">
                    Qty
                  </div>
                  <div className="px-3 py-5 border-b-[3px] border-black flex items-center justify-center font-bold text-[28px] uppercase">
                    {quantity !== "" ? quantity : totalRoll.length} Roll
                  </div>
                  {/* rack number */}
                  <div className="flex items-center justify-center bg-slate-100 px-3 py-5 font-semibold border-r-[3px] border-b-[3px] border-black text-xl uppercase">
                    Rack
                  </div>
                  <div className="px-3 py-5 border-b-[3px] border-black flex items-center justify-center font-bold text-[28px] uppercase">
                    {result.Rack_no}
                  </div>

                  {/* Code */}
                  <div className="flex items-center justify-center bg-slate-100 px-3 py-5 font-semibold border-r-[3px] border-black text-xl uppercase">
                    Lot
                  </div>
                  <div className="px-3 py-5 flex items-center justify-center font-bold text-[28px] uppercase">
                    {formatDate(oldestDate)}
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
                placeholder="수량을 입력하세요."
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
              인쇄
            </button>
            {/**refresh button */}
            {result && (
              <button
                type="button"
                onClick={handleReset}
                className=" w-full px-6 py-3 mt-5 rounded-2xl
  bg-white/50 backdrop-blur-xl
  border border-white/70
  shadow-[0_15px_40px_rgba(30,64,175,0.12)]
  text-red-600 font-bold
  hover:bg-red-500 hover:text-white
  transition-all duration-200"
              >
                초기화
              </button>
            )}
          </div>
        ) : (
          barcode === "" && (
            <p className="text-sm text-slate-500 text-center mt-6">
              바코드를 입력하세요
            </p>
          )
        )}
      </div>
    </div>
  );
};

export default Home;
