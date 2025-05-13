import Excel from "exceljs";
import * as admin from "firebase-admin";
import dayjs from "dayjs";
import {Timestamp} from "firebase-admin/firestore";

interface LeaveRecord {
    no: number;
    status: string;
    startDate: string;
    endDate: string;
    fullDay: boolean;
    isMorning: boolean;
    member: { id: string; name: string }; // example shape
    reason: string;
  }

/**
 * Total leave.
 *
 * @param {admin.firestore.QuerySnapshot<admin.firestore.DocumentData>} leaveDocs - All leave result.
 * @param {FirebaseFirestore.DocumentSnapshot<FirebaseFirestore.DocumentData>} staffDocs - Staff info.
 * @param {number} fromDate - Start date select.
 * @param {number} toDate - End date select.
 * @param {string} canadiaBase64Image - canadiaBase64Image
 * @return {string} The total leave.
 */
export async function excelBase64(
  leaveDocs: admin.firestore.QuerySnapshot<admin.firestore.DocumentData>,
  staffDocs: FirebaseFirestore.DocumentSnapshot<FirebaseFirestore.DocumentData>,
  fromDate: number,
  toDate: number,
  canadiaBase64Image: string
): Promise<string> {
  const annualLeaveResults: LeaveRecord[] = [];
  const sickLeaveResults: LeaveRecord[] = [];

  let index = 0;
  leaveDocs.forEach((doc) => {
    const data = doc.data();
    const status = data.status;
    if (status === "APPROVED") {
      const leaveRecord = {
        no: ++index,
        status,
        startDate: formatDate(data.startDate),
        endDate: formatDate(data.endDate),
        fullDay: data.fullDay,
        isMorning: data.isMorning,
        member: data.member,
        reason: data.reason,
      };
      const leaveType = data.type;
      switch (leaveType) {
      case "ANNUAL_LEAVE":
        annualLeaveResults.push(leaveRecord);
        break;
      case "SICK_LEAVE":
        sickLeaveResults.push(leaveRecord);
        break;
      }
    }
  });

  const annualLeaveTableRows: string[][] = [];
  const sickLeaveTableRows: string[][] = [];

  setLeaveStatistic(annualLeaveResults, annualLeaveTableRows);
  setLeaveStatistic(sickLeaveResults, sickLeaveTableRows);

  const staffInfo = staffDocs.data();

  // Create workbook and sheet
  const workbook = new Excel.Workbook();
  const worksheet = workbook.addWorksheet("Leave Report");

  const addRows = (rows: string[][]) => {
    rows.forEach((row) => {
      worksheet.addRow(row);
    });
  };

  const summaryHeaders: string[][] = [];
  for (let idx = 0; idx < 10; idx++) {
    summaryHeaders[idx] = ["", "", "", "", "", "", "", ""];
  }

  const annualLeaveHeaders = [
    ["", "", "", "", "", "", "", ""],
    ["", "", "Annual Leave Record", "", "", "", "", ""],
    ["", "No.", "Name", "Type", "From", "To", "Multiplier", "Reason"],
  ];

  const sickLeaveHeaders = [
    ["", "", "", "", "", "", "", ""],
    ["", "", "", "", "", "", "", ""],
    ["", "", "", "", "", "", "", ""],
    ["", "", "Sick Leave Record", "", "", "", "", ""],
    ["", "No.", "Name", "Type", "From", "To", "Multiplier", "Reason"],
  ];

  addRows(summaryHeaders);
  addRows(annualLeaveHeaders);
  addRows(annualLeaveTableRows);
  addRows(sickLeaveHeaders);
  addRows(sickLeaveTableRows);

  worksheet.mergeCells("E2:F2");
  worksheet.getRow(2).height = 20;
  worksheet.getColumn("E").width = 25;
  worksheet.getColumn("F").width = 25;
  const staffLeaveReportCell = worksheet.getCell("E2");
  staffLeaveReportCell.value = "STAFF LEAVE REPORT";
  staffLeaveReportCell.style = {
    alignment: {horizontal: "center", vertical: "middle", wrapText: false},
  };
  staffLeaveReportCell.value = {
    richText: [{font:
    {size: 17, bold: true, name: "Calibri", scheme: "minor"}, text: "STAFF LEAVE REPORT"}],
  };

  worksheet.getRow(14).getCell(2).alignment = {horizontal: "center", vertical: "middle"}; // B = column 2
  worksheet.getRow(14).getCell(7).alignment = {horizontal: "center", vertical: "middle"}; // G = column 7


  worksheet.mergeCells("B5:C5");
  worksheet.mergeCells("B6:C6");
  worksheet.mergeCells("B7:C7");
  worksheet.mergeCells("B8:C8");
  worksheet.mergeCells("B9:C9");
  worksheet.mergeCells("B10:C10");

  const staffNameTitle = worksheet.getCell("B5");
  staffNameTitle.value = "NAME";

  const employeeIdTItle = worksheet.getCell("B6");
  employeeIdTItle.value = "EMPLOYEE ID";

  const positionTitle = worksheet.getCell("B7");
  positionTitle.value = "POSITION TITLE";

  const branchTitle = worksheet.getCell("B8");
  branchTitle.value = "DEPT./BRANCH";

  const divisionTitle = worksheet.getCell("B9");
  divisionTitle.value = "DIVISION";

  const joinTitle = worksheet.getCell("B10");
  joinTitle.value = "DATE OF JOINING";

  worksheet.mergeCells("D5:E5");
  worksheet.mergeCells("D6:E6");
  worksheet.mergeCells("D7:E7");
  worksheet.mergeCells("D8:E8");
  worksheet.mergeCells("D9:E9");
  worksheet.mergeCells("D10:E10");

  const staffNameVale = worksheet.getCell("D5");
  staffNameVale.value = staffInfo?.name;

  const employeeIdVale = worksheet.getCell("D6");
  employeeIdVale.value = staffInfo?.staffId;

  const positionVale = worksheet.getCell("D7");
  positionVale.value = staffInfo?.position;

  const branchVale = worksheet.getCell("D8");
  branchVale.value = staffInfo?.department;

  const divisionValue = worksheet.getCell("D9");
  divisionValue.value = "CTG Co., Ltd.";


  const joinValue = worksheet.getCell("D10");
  joinValue.value = formatDateDayMonthYear(staffInfo?.joinDate);

  const leaveRecord = worksheet.getCell("G5");
  leaveRecord.value = "Leave Records Period";

  const startDateTitle = worksheet.getCell("G6");
  startDateTitle.value = "From";
  const startDateValue = worksheet.getCell("H6");
  startDateValue.value = fromDate ? dayjs.tz(new Date(fromDate), "Asia/Phnom_Penh").format("DD-MMM-YYYY") :
    formatDateDayMonthYear(staffInfo?.joinDate);
  startDateValue.alignment = {horizontal: "left"};

  const endDateTitle = worksheet.getCell("G7");
  const today = new Date();
  today.setHours(0, 0, 0, 0); // Normalize to start of the day
  endDateTitle.value = "To";
  const endDateValue = worksheet.getCell("H7");
  endDateValue.value = toDate ? toDate && new Date(toDate) > today ?
    dayjs.tz(new Date(today), "Asia/Phnom_Penh").format("DD-MMM-YYYY") :
    dayjs.tz(new Date(toDate), "Asia/Phnom_Penh").format("DD-MMM-YYYY") : "";
  endDateValue.alignment = {horizontal: "left"};

  const totalAnnualLeaveTitle = worksheet.getCell("G9");
  totalAnnualLeaveTitle.value = "Total Annual Leave ";
  const totalAnnualLeaveValue = worksheet.getCell("H9");
  totalAnnualLeaveValue.value = `${getTotalLeave(annualLeaveTableRows)}`;
  totalAnnualLeaveValue.alignment = {horizontal: "left"};

  const totalSickLeaveTitle = worksheet.getCell("G10");
  totalSickLeaveTitle.value = "Total Sick Leave ";
  const totalSickLeaveValue = worksheet.getCell("H10");
  totalSickLeaveValue.value = `${getTotalLeave(sickLeaveTableRows)}`;
  totalSickLeaveValue.alignment = {horizontal: "left"};

  // Set columns width for leave records
  worksheet.getColumn("A").width = 2;
  worksheet.getColumn("B").width = 5;
  worksheet.getColumn("C").width = 20;
  worksheet.getColumn("D").width = 20;
  worksheet.getColumn("E").width = 20;
  worksheet.getColumn("F").width = 20;
  worksheet.getColumn("G").width = 20;
  worksheet.getColumn("H").width = 20;
  worksheet.getColumn("H").eachCell({includeEmpty: true}, (cell) => {
    cell.alignment = {wrapText: true, vertical: "top"};
  });

  // Disable all rows border for document sheets
  worksheet.views = [{
    showGridLines: false,
  }];

  // Apply borders to the data rows of the annual and sick leave tables
  const numAnnualLeaveRows = annualLeaveTableRows.length;
  const numSickLeaveRows = sickLeaveTableRows.length;
  const startAnnualLeaveDataRow = 13; // Row where annual leave data starts (after headers)
  const borderStyle = {
    top: {style: "thin", color: {argb: "FF000000"}}, // Black border
    left: {style: "thin", color: {argb: "FF000000"}},
    bottom: {style: "thin", color: {argb: "FF000000"}},
    right: {style: "thin", color: {argb: "FF000000"}},
  };

  worksheet.getRow(12).getCell(3).border = {...borderStyle} as Partial<Excel.Borders>;
  let annualLeaveRowsCount = startAnnualLeaveDataRow;
  for (let idx = 0; idx < numAnnualLeaveRows + 1; idx++) {
    annualLeaveRowsCount++;
    const row = worksheet.getRow(startAnnualLeaveDataRow + idx);
    row.eachCell({includeEmpty: true}, (cell, colNumber) => {
      if (colNumber === 1) return;
      cell.border = {...borderStyle} as Partial<Excel.Borders>;
      cell.alignment = {wrapText: true, vertical: "middle", horizontal: "center"};
      if (colNumber === 3 || colNumber === 4 || colNumber == 8) {
        cell.alignment = {wrapText: true, vertical: "middle", horizontal: "left"};
      }
    });
  }

  worksheet.getRow(annualLeaveRowsCount + 3).getCell(3).border = {...borderStyle} as Partial<Excel.Borders>;

  const sickLeaveRowsCount = annualLeaveRowsCount + 4;
  let sickLeaveCount = sickLeaveRowsCount;
  for (let idx = 0; idx < numSickLeaveRows + 1; idx++) {
    sickLeaveCount++;
    const row = worksheet.getRow(sickLeaveRowsCount + idx);
    row.eachCell({includeEmpty: true}, (cell, colNumber) => {
      if (colNumber === 1) return;
      cell.border = {...borderStyle} as Partial<Excel.Borders>;
      cell.alignment = {wrapText: true, vertical: "middle", horizontal: "center"};
      if (colNumber === 3 || colNumber === 4 || colNumber == 8) {
        cell.alignment = {wrapText: true, vertical: "middle", horizontal: "left"};
      }
    });
  }

  const image = workbook.addImage({
    base64: canadiaBase64Image,
    extension: "png",
  });
  worksheet.addImage(image, "A1:C4");

  // Preparing the footer signature
  const signatureRows = [3, 8, 9];

  worksheet.mergeCells(`B${sickLeaveCount + signatureRows[0]}:C${sickLeaveCount + signatureRows[0]}`);
  const prepare = worksheet.getCell(`B${sickLeaveCount + signatureRows[0]}`);
  prepare.value = "Prepare by, ";
  worksheet.mergeCells(`B${sickLeaveCount + signatureRows[1]}:C${sickLeaveCount + signatureRows[1]}`);
  const ctgHr = worksheet.getCell(`B${sickLeaveCount + signatureRows[1]}`);
  ctgHr.value = "Name :";
  worksheet.mergeCells(`B${sickLeaveCount + signatureRows[2]}:C${sickLeaveCount + signatureRows[2]}`);
  const nameCtgHr = worksheet.getCell(`B${sickLeaveCount + signatureRows[2]}`);
  nameCtgHr.value = "Role :";

  worksheet.mergeCells(`D${sickLeaveCount + signatureRows[0]}:E${sickLeaveCount + signatureRows[0]}`);
  const verifyBy = worksheet.getCell(`D${sickLeaveCount + signatureRows[0]}`);
  verifyBy.value = "Verified by,";
  worksheet.mergeCells(`D${sickLeaveCount + signatureRows[1]}:E${sickLeaveCount + signatureRows[1]}`);
  const offBoardStaff = worksheet.getCell(`D${sickLeaveCount + signatureRows[1]}`);
  offBoardStaff.value = "Name :";
  worksheet.mergeCells(`D${sickLeaveCount + signatureRows[2]}:E${sickLeaveCount + signatureRows[2]}`);
  const nameOffBoardStaff = worksheet.getCell(`D${sickLeaveCount + signatureRows[2]}`);
  nameOffBoardStaff.value = "Role :";

  worksheet.mergeCells(`G${sickLeaveCount + signatureRows[0]}:H${sickLeaveCount + signatureRows[0]}`);
  const approveBy = worksheet.getCell(`G${sickLeaveCount + signatureRows[0]}`);
  approveBy.value = "Approved by,";
  worksheet.mergeCells(`G${sickLeaveCount + signatureRows[1]}:H${sickLeaveCount + signatureRows[1]}`);
  const directorCtg = worksheet.getCell(`G${sickLeaveCount + signatureRows[1]}`);
  directorCtg.value = "Sean Visal";
  worksheet.mergeCells(`G${sickLeaveCount + signatureRows[2]}:H${sickLeaveCount + signatureRows[2]}`);
  const nameDirectorCtg = worksheet.getCell(`G${sickLeaveCount + signatureRows[2]}`);
  nameDirectorCtg.value = "Director, CTG";

  // Apply bold to header rows (manually for clarity)
  [2, 5, 6, 7, 8, 9, 10, 12, 13, annualLeaveRowsCount + 3, annualLeaveRowsCount + 4].forEach((rowIdx) => {
    const row = worksheet.getRow(rowIdx);
    row.eachCell((cell) => {
      cell.font = {bold: true};
    });
  });

  // Remove bold column B for rows 5 to 10 and column G for rows 6 and 7
  for (let rowIndex = 5; rowIndex <= 10; rowIndex++) {
    [2, 7].forEach((columnIndex) => {
      const cell = worksheet.getRow(rowIndex).getCell(columnIndex);
      cell.font = {bold: false};
      if (rowIndex == 5 || rowIndex == 9 || rowIndex == 10) {
        cell.font = {bold: columnIndex == 7};
      }
    });
  }

  // Export to buffer and return base64
  const buffer = await workbook.xlsx.writeBuffer();
  return Buffer.from(buffer).toString("base64");
}

/**
 * Formats a Firestore Timestamp into a readable date string.
 *
 * @param {Timestamp} startDate - A Firestore Timestamp object.
 * @return {string} The formatted date string (e.g., "Wednesday, August 6 2025").
 */
function formatDate(startDate: Timestamp): string {
  const date = startDate.toDate();

  // Apply UTC+7 offset
  const formattedDate = date.toLocaleDateString("en-US", {
    weekday: "long",
    year: "numeric",
    month: "long",
    day: "numeric",
    timeZone: "Asia/Bangkok",
  });
  const parts = formattedDate.replace(",", "").split(" ");
  return parts[0] + ", " + parts.slice(1).join(" ").replace(",", "");
}

/**
 * Formats a Firestore Timestamp into a readable date string.
 *
 * @param {Timestamp} startDate - A Firestore Timestamp object.
 * @return {string} The formatted date string (e.g., "22-Jan-25").
 */
function formatDateDayMonthYear(startDate: Timestamp): string {
  const date = startDate.toDate();
  return dayjs.tz(date, "Asia/Phnom_Penh").format("DD-MMM-YYYY");
}


/**
 * Total leave.
 *
 * @param {string[]} rows - All leave result.
 * @return {number} The total leave.
 */
function getTotalLeave(rows: string[][]): number {
  return rows.reduce((total, row) => {
    const val = parseFloat(row[6]);
    return isNaN(val) ? total : total + val;
  }, 0);
}

/**
 * Leave statistics.
 *
 * @param {string[]} leaves - Leave request object.
 * @param {string[]} tableRows - Leave response statistic table.
 */
function setLeaveStatistic(leaves: LeaveRecord[], tableRows: string[][]): void {
  leaves.forEach((leave: LeaveRecord) => {
    let type = "Full day";
    let leaveCount = 1;

    const start = new Date(leave.startDate);
    const end = new Date(leave.endDate);
    const isSameDaySaturday = start.getDay() === 6 && start.toDateString() === end.toDateString();

    if (!leave.fullDay) {
      if (isSameDaySaturday) {
        type = "Saturday";
      } else {
        type = leave.isMorning ? "Half Morning" : "Half Afternoon";
      }
      leaveCount = 0.5;
    } else {
      const msPerDay = 1000 * 60 * 60 * 24;
      const days = Math.floor((Date.UTC(end.getFullYear(), end.getMonth(), end.getDate()) -
        Date.UTC(start.getFullYear(), start.getMonth(), start.getDate())) / msPerDay) + 1;
      leaveCount = days;
    }

    tableRows.push([
      "",
      `${leave.no}`,
      leave.member?.name,
      type,
      leave.startDate,
      leave.endDate,
      `${leaveCount}`,
      leave.reason,
    ]);
  });
}
