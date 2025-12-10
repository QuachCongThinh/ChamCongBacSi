/* eslint-disable */
import React, { useState } from "react";
import * as XLSX from "xlsx";
import moment from "moment";
import "./index.css";

function App() {
  const [rawData, setRawData] = useState(null);
  const [attendanceSheet, setAttendanceSheet] = useState([]);
  const [doctors, setDoctors] = useState([]);
  // monthDays will be array of objects: { day: 1, weekday: 'T2' }
  const [monthDays, setMonthDays] = useState([]);
  const [currentMonthYear, setCurrentMonthYear] = useState("");
  const [errors, setErrors] = useState([]);

  // NEW: which cell is selected (row index and day number)
  const [selectedCell, setSelectedCell] = useState({ row: null, day: null });

  // Column headers (adjust to match your Excel)
  const KEY_CODE_HEADER = "NGUOI_THUC_HIEN"; // unique id
  const FULL_NAME_HEADER = "NGUOI_THUC_HIEN_1"; // full name preferred
  const BACKUP_NAME_HEADER = "TEN_BAC_SI"; // backup name
  const EXECUTION_DATE_HEADER = "NGAY_TH_YL"; // start
  const EXECUTION_END_HEADER = "NGAY_KQ"; // end

  // Utility: format weekday label in Vietnamese short form
  const weekdayLabelVN = (m) => {
    const day = m.day(); // 0 (Sunday) .. 6 (Saturday)
    if (day === 0) return "CN"; // Chủ nhật
    return `T${day + 1}`; // Monday(1) -> T2, Tuesday(2) -> T3, ...
  };

  // Parse either Excel serial number OR textual date like "dd/MM/YYYY HH:mm"
  const excelSerialDateToMoment = (value) => {
    if (value === null || value === undefined) return moment.invalid();

    // Numbers: Excel serial date (common) — keep compatibility
    if (typeof value === "number" && !Number.isNaN(value) && value > 0) {
      // Excel's epoch: 1899-12-31 == serial 1 (but Excel has leap-year bug for 1900)
      // Using standard conversion (subtract 25569 days to unix epoch)
      const ms = Math.round((value - 25569) * 86400 * 1000);
      return moment(new Date(ms));
    }

    // Strings: try multiple common formats, prefer strict parse
    if (typeof value === "string") {
      // Trim and normalize whitespace
      const s = value.trim();

      // Common formats we try (order matters)
      const formats = [
        "DD/MM/YYYY HH:mm",
        "DD/MM/YYYY H:mm",
        "DD/MM/YYYY",
        "YYYY-MM-DD HH:mm:ss",
        "YYYY-MM-DDTHH:mm:ss",
        moment.ISO_8601,
      ];

      for (const fmt of formats) {
        const m = moment(s, fmt, true);
        if (m.isValid()) return m;
      }

      // last-resort: let moment try to parse loosely
      const loose = moment(s);
      return loose.isValid() ? loose : moment.invalid();
    }

    // If it's already a Date object
    if (value instanceof Date && !isNaN(value)) {
      return moment(value);
    }

    return moment.invalid();
  };

  // Handle uploaded file
  const handleFileUpload = (e) => {
    const file = e.target.files[0];
    setErrors([]);
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target.result;
        const wb = XLSX.read(bstr, { type: "binary", cellDates: false });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];

        // Use sheet_to_json to get array of objects
        const excelData = XLSX.utils.sheet_to_json(ws, { defval: null });
        setRawData(excelData);
        processDataToAttendance(excelData);
      } catch (err) {
        console.error(err);
        setErrors((prev) => [
          ...prev,
          "Không thể đọc file Excel. Hãy kiểm tra file bạn chọn.",
        ]);
      }
    };
    reader.readAsBinaryString(file);
  };

  const processDataToAttendance = (excelData) => {
    setAttendanceSheet([]);
    setDoctors([]);
    setMonthDays([]);
    setCurrentMonthYear("");
    setErrors([]);
    setSelectedCell({ row: null, day: null }); // reset selection on new file

    if (!excelData || excelData.length === 0) {
      setErrors(["File Excel rỗng hoặc không có dữ liệu."]);
      return;
    }

    // --- Tìm ngày đầu tiên hợp lệ để xác định tháng/năm ---
    let firstValidDate = null;
    for (const row of excelData) {
      const d = excelSerialDateToMoment(row[EXECUTION_DATE_HEADER]);
      if (d.isValid()) {
        firstValidDate = d;
        break;
      }
    }

    if (!firstValidDate) {
      setErrors([
        "Không tìm thấy ngày hợp lệ trong cột NGAY_TH_YL. Hãy kiểm tra định dạng ngày trong file Excel.",
      ]);
      return;
    }

    const targetMonth = firstValidDate.month();
    const targetYear = firstValidDate.year();
    setCurrentMonthYear(firstValidDate.format("MM/YYYY"));

    const startOfMonth = moment([targetYear, targetMonth, 1]);
    const endOfMonth = moment(startOfMonth).endOf("month");

    // --- Tạo mảng ngày trong tháng (kèm thứ) ---
    const daysArray = [];
    for (
      let d = startOfMonth.clone();
      d.isSameOrBefore(endOfMonth);
      d.add(1, "day")
    ) {
      daysArray.push({ day: d.date(), weekday: weekdayLabelVN(d) });
    }
    setMonthDays(daysArray);

    // --- Nhóm dữ liệu theo bác sĩ ---
    const groupedData = {}; // { nguoiThucHien: { fullName, sessions: [] } }

    excelData.forEach((row, idx) => {
      const keyCode = row[KEY_CODE_HEADER]; // NGUOI_THUC_HIEN
      if (!keyCode) return;

      const fullName =
        row[FULL_NAME_HEADER] || row[BACKUP_NAME_HEADER] || keyCode;

      const startTime = excelSerialDateToMoment(row[EXECUTION_DATE_HEADER]);
      const endTime = excelSerialDateToMoment(row[EXECUTION_END_HEADER]);

      if (!startTime.isValid()) return; // NGAY_TH_YL hợp lệ là đủ

      if (!groupedData[keyCode])
        groupedData[keyCode] = { fullName, sessions: [] };

      groupedData[keyCode].sessions.push({
        start: startTime,
        end: endTime.isValid() ? endTime : null,
      });
    });

    const doctorKeys = Object.keys(groupedData).sort();
    setDoctors(doctorKeys);

    // --- Tạo bảng chấm công ---
    const finalAttendanceSheet = doctorKeys.map((keyCode) => {
      const row = { mainKey: keyCode, fullName: groupedData[keyCode].fullName };

      daysArray.forEach((dObj) => {
        const day = dObj.day;
        const daySessions = groupedData[keyCode].sessions.filter(
          (s) => s.start.month() === targetMonth && s.start.date() === day
        );

        if (daySessions.length === 0) {
          row[day] = { mark: "", start: null, end: null, hours: 0 };
          return;
        }

        // Tìm NGAY_TH_YL nhỏ nhất
        const minStart = daySessions.reduce(
          (min, s) => (s.start.isBefore(min) ? s.start : min),
          daySessions[0].start
        );

        // Tìm NGAY_KQ lớn nhất nếu có, nếu không thì lấy NGAY_TH_YL lớn nhất
        const maxEndCandidate = daySessions.reduce((max, s) => {
          if (s.end) return s.end.isAfter(max) ? s.end : max;
          else return s.start.isAfter(max) ? s.start : max;
        }, daySessions[0].start);

        // Tính tổng giờ
        const totalHours = maxEndCandidate.diff(minStart, "hours", true);

        // --- Logic đánh dấu mới ---
        const mark = totalHours <= 5 ? "Nn" : "X";

        row[day] = {
          mark,
          start: minStart.format("DD/MM/YYYY HH:mm"),
          end: maxEndCandidate.format("DD/MM/YYYY HH:mm"),
          hours: parseFloat(totalHours.toFixed(2)),
        };
      });

      return row;
    });

    setAttendanceSheet(finalAttendanceSheet);
  };

  const exportToExcel = () => {
    if (!attendanceSheet || attendanceSheet.length === 0) return;

    const exportData = attendanceSheet.map((r, i) => {
      const out = {
        STT: i + 1,
        MA_NGUOI_TH: r.mainKey,
        TEN_DAY_DU: r.fullName,
      };

      // Chỉ lấy ngày có dấu X hoặc Nn
      monthDays.forEach((dObj) => {
        const d = dObj.day;
        const cell = r[d];
        if (cell && cell.mark && (cell.mark === "X" || cell.mark === "Nn")) {
          out[`Ngày ${d}`] = cell.mark;
        }
      });

      return out;
    });

    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();

    // Fix lỗi ký tự "/" trong tên file hoặc tên sheet
    const safeMonth = currentMonthYear.replace("/", "-");

    XLSX.utils.book_append_sheet(wb, ws, `ChamCong_${safeMonth}`);

    XLSX.writeFile(wb, `Bang_Cham_Cong_${safeMonth}.xlsx`);
  };

  // --- NEW: handle clicking a cell ---
  const handleCellClick = (rowIndex, day) => {
    // Toggle: clicking same cell again clears selection
    if (selectedCell.row === rowIndex && selectedCell.day === day) {
      setSelectedCell({ row: null, day: null });
    } else {
      setSelectedCell({ row: rowIndex, day });
    }
  };

  // keyboard activation (Enter/Space)
  const handleCellKeyDown = (e, rowIndex, day) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      handleCellClick(rowIndex, day);
    }
  };

  const renderAttendanceTable = () => {
    if (!attendanceSheet || attendanceSheet.length === 0) return null;

    return (
      <div className="table-wrapper fade-in">
        <div className="top-actions">
          <button onClick={exportToExcel} className="button-animate export-btn">
            ⬇️ Xuất Excel
          </button>
        </div>

        <div className="scroll-x">
          {/* Inline styles for highlight colors so user doesn't need to edit index.css */}
          <style>{`
            /* Highlighting for selected row and column */
            .highlight-row td { background: #f0ebafff; }
            .highlight-col { background: #f0ebafff; }
            /* If both row & col selected (intersection) make slightly stronger */
            .selected-cell { background: #f0ebafff; font-weight: 700; }
            /* Hover effect for clickable cells */
            .clickable-cell { cursor: pointer; }
            .clickable-cell:focus { outline: 2px solid #ffd54f; outline-offset: -2px; }
          `}</style>

          <table className="attendance-table">
            <thead>
              {/* Row for weekday labels */}
              <tr>
                <th></th>
                <th></th>
                <th></th>
                {monthDays.map((d) => (
                  <th
                    key={`w-${d.day}`}
                    className={`weekday-cell ${
                      selectedCell.day === d.day ? "highlight-col" : ""
                    }`}
                  >
                    {d.weekday}
                  </th>
                ))}
              </tr>

              {/* Row for date numbers */}
              <tr>
                <th>STT</th>
                <th>MÃ</th>
                <th>TÊN ĐẦY ĐỦ</th>
                {monthDays.map((d) => (
                  <th
                    key={d.day}
                    className={selectedCell.day === d.day ? "highlight-col" : ""}
                  >
                    {d.day}
                  </th>
                ))}
              </tr>
            </thead>

            <tbody>
              {attendanceSheet.map((row, ri) => (
                <tr key={ri} className={selectedCell.row === ri ? "highlight-row" : ""}>
                  <td>{ri + 1}</td>
                  <td>{row.mainKey}</td>
                  <td style={{ fontWeight: 600 }}>{row.fullName}</td>

                  {monthDays.map((dObj) => {
                    const d = dObj.day;
                    const c = row[d];
                    const isCol = selectedCell.day === d;
                    const isRow = selectedCell.row === ri;
                    const isSelected = isRow && isCol;

                    // preserve existing mark classes (x-mark / nn-mark)
                    const markClass =
                      c && c.mark
                        ? c.mark === "X"
                          ? "x-mark"
                          : "nn-mark"
                        : "";

                    return (
                      <td
                        key={d}
                        onClick={() => handleCellClick(ri, d)}
                        onKeyDown={(e) => handleCellKeyDown(e, ri, d)}
                        role="button"
                        tabIndex={0}
                        className={`${markClass} clickable-cell ${
                          isSelected ? "selected-cell" : ""
                        } ${isCol && !isSelected ? "highlight-col" : ""}`}
                        title={c && c.mark ? `${c.mark} — ${c.hours}h` : ""
                        }
                      >
                        <div className="cell-mark">{c && c.mark ? c.mark : ""}</div>
                        {c && c.mark && (
                          <div className="cell-sub">
                            {c.start} — {c.end} ({c.hours}h)
                          </div>
                        )}
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    );
  };

  return (
    <div className="App fade-in">
      <h1 className="app-title">
        🏥 Bảng chấm công Bác sĩ - Y sĩ - Kỹ thuật viên
      </h1>

      {attendanceSheet.length > 0 && (
        <h2 className="attendance-title">Bảng chấm công tháng {currentMonthYear}</h2>
      )}

      <div className="upload-box fade-in">
        <label className="upload-label">📤 Chọn file Excel</label>
        <input
          type="file"
          accept=".xlsx, .xls"
          onChange={handleFileUpload}
          className="upload-input"
        />
      </div>

      {errors && errors.length > 0 && (
        <div className="errors">
          {errors.map((er, i) => (
            <div key={i} className="error-item">
              ⚠️ {er}
            </div>
          ))}
        </div>
      )}

      {renderAttendanceTable()}
    </div>
  );
}

export default App;
