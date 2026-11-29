let originalData = [];

const excelFile = document.getElementById("excelFile");

const dataTableHead = document.querySelector("#dataTable thead");
const dataTableBody = document.querySelector("#dataTable tbody");

const planningTable = document.getElementById("planningTable");

const copyBtn = document.getElementById("copyBtn");

const exportBtn =
    document.getElementById("exportBtn");

excelFile.addEventListener("change", handleFile);

function parseDate(dateValue) {

    if (!dateValue) return null;


    let date = String(dateValue)
        .trim()
        .replace(/\//g, "");


    // 040426

    if (date.length === 6) {

        const day = date.substring(0, 2);

        const month = date.substring(2, 4);

        const year =
            "20" + date.substring(4, 6);


        return {

            day: day,

            month: Number(month),

            monthName:
                monthOrder[
                Number(month) - 1
                ],

            year: year

        };

    }


    return null;

}

function handleFile(e) {

    const file = e.target.files[0];

    if (!file) return;

    const reader = new FileReader();

    reader.onload = function (event) {

        const data = new Uint8Array(event.target.result);

        const workbook = XLSX.read(data, { type: "array" });

        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];

        const jsonData = XLSX.utils.sheet_to_json(firstSheet);

        originalData = jsonData.map(row => {

            const fixedRow = { ...row };

            if (fixedRow.Date !== undefined) {

                fixedRow.Date = String(fixedRow.Date).padStart(6, "0");

            }

            if (fixedRow.date !== undefined) {

                fixedRow.date = String(fixedRow.date).padStart(6, "0");

            }

            return fixedRow;

        });

        populateFilters(originalData);

        populateYear();

        populateMonth();

        populateDate();

        displayTable(originalData);

        generatePlanning(originalData);

    };

    reader.readAsArrayBuffer(file);
}

function populateFilters(data) {

    populateSelect(
        "filterInvoice",
        data,
        ["Invoice", "invoice"]
    );

    populateSelect(
        "filterItem",
        data,
        ["Item", "item"]
    );

    populateSelect(
        "filterOperator",
        data,
        ["Operator", "operator"]
    );

    populateSelect(
        "filterDate",
        data,
        ["Date", "date"]
    );

}


function populateSelect(
    selectId,
    data,
    keys
) {

    const select =
        document.getElementById(selectId);

    const currentValue =
        select.value;

    select.innerHTML =
        `<option value="">All</option>`;

    const uniqueValues =
        [...new Set(

            data.map(row => {

                for (const key of keys) {

                    if (row[key]) {

                        return String(row[key]).trim();

                    }

                }

                return "";

            })

        )]

            .filter(Boolean)

            .sort((a, b) =>
                a.localeCompare(b)
            );

    uniqueValues.forEach(value => {

        const option =
            document.createElement("option");

        option.value = value;

        option.textContent = value;

        select.appendChild(option);

    });

    select.value = currentValue;

}

function displayTable(data) {

    dataTableHead.innerHTML = "";
    dataTableBody.innerHTML = "";

    if (data.length === 0) return;

    // TABLE HEADER
    const headers = Object.keys(data[0]);

    let headRow = "<tr>";

    headers.forEach(header => {
        headRow += `<th>${header}</th>`;
    });

    headRow += "</tr>";

    dataTableHead.innerHTML = headRow;

    // TABLE BODY
    data.forEach(row => {

        let bodyRow = "<tr>";

        headers.forEach(header => {
            bodyRow += `<td>${row[header] ?? ""}</td>`;
        });

        bodyRow += "</tr>";

        dataTableBody.innerHTML += bodyRow;
    });

}

function generatePlanning(data) {

    const operatorOrder = [

        "R",
        "MR",
        "E",
        "P",
        "S",
        "MA",
        "A",
        "Y",
        "HF",
        "SH",
        "MH"

    ];

    data.sort((a, b) => {

        const opA =
            String(
                a.Operator ||
                a.operator ||
                ""
            );

        const opB =
            String(
                b.Operator ||
                b.operator ||
                ""
            );

        return (
            operatorOrder.indexOf(opA)
            -
            operatorOrder.indexOf(opB)
        );

    });

    planningTable.innerHTML = "";

    const perRow = 5;

    let tr;

    data.forEach((row, index) => {

        if (index % perRow === 0) {

            tr = document.createElement("tr");

            planningTable.appendChild(tr);
        }

        const td = document.createElement("td");

        // AUTO ANALYZE EXCEL CONTENT
        // CHANGE COLUMN NAME HERE IF NEEDED

        const invoice =
            row.Invoice ||
            row.invoice ||
            row.INVOICE ||
            "";

        const qty =
            row.Qty ||
            row.qty ||
            row.QTY ||
            "";

        td.innerHTML = `
            <div>${qty}--${invoice}</div>
        `;

        tr.appendChild(td);

    });

}

copyBtn.addEventListener("click", copyPlanning);

function copyPlanning() {

    const range = document.createRange();

    range.selectNode(planningTable);

    window.getSelection().removeAllRanges();

    window.getSelection().addRange(range);

    try {
        document.execCommand("copy");
        alert("Planning copied! Paste into Excel.");
    }
    catch (err) {
        alert("Copy failed.");
    }

    window.getSelection().removeAllRanges();
}



document
    .getElementById("filterInvoice")
    .addEventListener("change", applyFilters);

document
    .getElementById("filterItem")
    .addEventListener("change", applyFilters);

document
    .getElementById("filterOperator")
    .addEventListener("change", applyFilters);

document
    .getElementById("filterDate")
    .addEventListener("change", applyFilters);


function applyFilters() {

    const invoiceFilter =
        document
            .getElementById("filterInvoice")
            .value
            .toLowerCase();

    const itemFilter =
        document
            .getElementById("filterItem")
            .value
            .toLowerCase();

    const operatorFilter =
        document
            .getElementById("filterOperator")
            .value
            .toLowerCase();

    const dateFilter =
        document
            .getElementById("filterDate")
            .value
            .toLowerCase();

    const yearFilter =
        document
            .getElementById("filterYear")
            .value;

    const monthFilter =
        document
            .getElementById("filterMonth")
            .value;

    const filteredData = originalData.filter(row => {

        const invoice =
            String(
                row.Invoice ||
                row.invoice ||
                ""
            ).toLowerCase();

        const item =
            String(
                row.Item ||
                row.item ||
                ""
            ).toLowerCase();

        const operator =
            String(
                row.Operator ||
                row.operator ||
                ""
            ).toLowerCase();

        const parsed =
            parseDate(
                row.Date ||
                row.date
            );


        const year =
            parsed
                ? parsed.year
                : "";


        const month =
            parsed
                ? parsed.monthName
                : "";


        const day =
            parsed
                ? parsed.day
                : "";

        return (

            (!invoiceFilter || invoice === invoiceFilter)

            &&

            (!itemFilter || item === itemFilter)

            &&

            (!operatorFilter || operator === operatorFilter)

            &&

            (!dateFilter || day === dateFilter)

            &&

            (
                !yearFilter ||

                (!yearFilter || year === yearFilter)
            )

            &&

            (
                !monthFilter ||

                (!monthFilter || month === monthFilter)
            )

        );

    });

    displayTable(filteredData);

    generatePlanning(filteredData);
}





exportBtn.addEventListener("click", exportDailyOutputExcel);

async function exportDailyOutputExcel() {
    const dateFilter = document.getElementById("filterDate");

    if (!dateFilter.value) {
        alert("Select a specific Production Date before exporting.");
        dateFilter.focus();
        return;
    }

    const filteredData = getFilteredData();
    if (!filteredData.length) {
        alert("No production records match the selected filters.");
        return;
    }

    // The Date filter holds only the day. Resolve its month and year from the matching records.
    const productionDates = new Set(filteredData.map(row => {
        const { day, month, year } = parseDate(row.Date || row.date);
        return `${day}-${String(month).padStart(2, "0")}-${year}`;
    }));

    if (productionDates.size > 1) {
        alert("The selected day matches multiple Production Dates. Select a Year and Month to narrow the export.");
        return;
    }

    const [productionDate] = productionDates;
    exportBtn.disabled = true;

    try {
        if (typeof ExcelJS === "undefined") {
            throw new Error("ExcelJS could not load. Reload the page and try again.");
        }

        const logo = await loadWeldingLogo();
        const workbook = buildWeldingWorkbook(filteredData, productionDate, logo);
        const buffer = await workbook.xlsx.writeBuffer();
        const url = URL.createObjectURL(new Blob([buffer], {
            type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        }));
        const link = document.createElement("a");
        link.href = url;
        link.download = `Welding Production Record - ${productionDate}.xlsx`;
        document.body.appendChild(link);
        link.click();
        link.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (error) {
        alert(`Could not export the Welding Production Record. ${error.message}`);
    } finally {
        exportBtn.disabled = false;
    }
}

async function loadWeldingLogo() {
    try {
        const response = await fetch("assets/jun-logo.png");
        if (!response.ok) throw new Error(`HTTP ${response.status}`);
        const logo = new Uint8Array(await response.arrayBuffer());
        const pngSignature = [137, 80, 78, 71, 13, 10, 26, 10];
        if (!pngSignature.every((byte, index) => logo[index] === byte)) {
            throw new Error("Expected a PNG image.");
        }
        return logo;
    } catch {
        const hint = window.location.protocol === "file:"
            ? " Open Manual Planning through a web server to load the image."
            : " Check that the PNG is available on the server.";
        throw new Error(`Could not load assets/jun-logo.png.${hint}`);
    }
}

function buildWeldingWorkbook(data, productionDate, logo) {
    const workers = new Map();
    for (const row of data) {
        const operator = row.Operator || row.operator || "";
        const item = row.Item || row.item || "";
        const qty = Number(row.Qty || row.qty || 0);
        const invoice = row.Invoice || row.invoice || "";
        const operatorCode = String(operator);
        const itemKey = String(item);

        if (!Number.isFinite(qty)) {
            throw new Error(`Invalid Qty for item "${item}" (invoice "${invoice}").`);
        }
        if (!workers.has(operatorCode)) {
            workers.set(operatorCode, new Map());
        }

        const items = workers.get(operatorCode);
        if (!items.has(itemKey)) {
            items.set(itemKey, { operator, item, totalQty: 0, matrix: [], type: new Set(), remarks: new Set() });
        }

        const group = items.get(itemKey);
        group.totalQty += qty;
        group.matrix.push(`${qty}--${invoice}`);

        for (const [header, value] of Object.entries(row)) {
            const field = header.trim().toLowerCase();
            if ((field === "type" || field === "remarks") && value != null && String(value).trim()) {
                group[field].add(String(value));
            }
        }
    }

    const workbook = new ExcelJS.Workbook();
    const tableHeadingRow = 10;
    const worksheet = workbook.addWorksheet("Welding Production Record", {
        views: [{ showGridLines: false }],
        pageSetup: {
            paperSize: 9, // A4
            orientation: "landscape",
            fitToPage: true,
            fitToWidth: 1,
            fitToHeight: 0,
            horizontalCentered: true,
            printTitlesRow: `${tableHeadingRow}:${tableHeadingRow}`,
            margins: { left: 0.35, right: 0.35, top: 0.35, bottom: 0.35, header: 0.15, footer: 0.15 }
        }
    });

    const headings = ["No.", "Type", "Operator", "Product Code", "Qty", "Delivered", null, null, null, null, "Remarks"];
    const columnWidths = [6, 12, 11, 40, 8, 12, 12, 12, 12, 12, 19, 4, 15];
    worksheet.columns = columnWidths.map(width => ({ width }));

    const font = { name: "Times New Roman", size: 11 };
    const boldFont = { ...font, bold: true };
    const black = { argb: "FF000000" };
    const thinBorder = { style: "thin", color: black };
    const outerBorder = { style: "medium", color: black };

    worksheet.mergeCells("A1:K2");
    worksheet.getCell("A1").value = "Jun Manufacturing Sdn. Bhd.";
    worksheet.getCell("A1").font = { ...boldFont, size: 16 };
    worksheet.getCell("A1").alignment = { horizontal: "center", vertical: "middle" };
    worksheet.getRow(1).height = 19;
    worksheet.getRow(2).height = 19;

    const logoId = workbook.addImage({ buffer: logo, extension: "png" });
    worksheet.addImage(logoId, {
        tl: { col: 0.06, row: 0.08 },
        ext: { width: 99, height: 44 },
        editAs: "oneCell"
    });

    worksheet.mergeCells("A3:K3");
    worksheet.getCell("A3").value = "Welding Production Record (Door Frame, Window Frame & Exhaust Fan)";
    worksheet.getCell("A3").font = { ...boldFont, size: 14 };
    worksheet.getCell("A3").alignment = { horizontal: "center", vertical: "middle" };
    worksheet.getRow(3).height = 24;
    worksheet.getRow(4).height = 7;

    const dateText = { richText: [
        { text: "Date: ", font: boldFont },
        { text: productionDate, font: { ...boldFont, underline: true } }
    ] };
    for (const [row, value] of [[5, "F01-02"], [6, "Rev. 01"], [8, dateText]]) {
        worksheet.mergeCells(`J${row}:K${row}`);
        const cell = worksheet.getCell(`J${row}`);
        cell.value = value;
        cell.font = boldFont;
        cell.alignment = { horizontal: "right", vertical: "middle" };
        worksheet.getRow(row).height = 15;
    }
    worksheet.getRow(7).height = 18;
    worksheet.getRow(9).height = 7;

    worksheet.getRow(tableHeadingRow).values = headings;
    worksheet.mergeCells(`F${tableHeadingRow}:J${tableHeadingRow}`);
    worksheet.getRow(tableHeadingRow).height = 32;

    const workerStyle = {
        font: boldFont,
        alignment: { horizontal: "center", vertical: "middle", wrapText: true }
    };
    const workerHeading = worksheet.getCell(`M${tableHeadingRow}`);
    workerHeading.value = "Total Qty per Worker";
    workerHeading.style = {
        ...workerStyle,
        border: { top: outerBorder, bottom: outerBorder, left: outerBorder, right: outerBorder }
    };

    const measure = document.createElement("canvas").getContext("2d");
    measure.font = `${font.size}pt "${font.name}"`;

    let overallTotal = 0;
    let nextNumber = 1;
    // Keep the existing operator order and first-seen item order within each operator.
    for (const [operatorCode, items] of workers) {
        const firstWorkerRow = worksheet.lastRow.number + 1;
        let workerTotal = 0;

        for (const { operator, item, totalQty, matrix, type, remarks } of items.values()) {
            overallTotal += totalQty;
            workerTotal += totalQty;
            for (let start = 0; start < matrix.length; start += 5) {
                const values = Array(11).fill(null);
                values[0] = nextNumber++;
                if (start === 0) {
                    values[1] = [...type].join("\n") || null;
                    values[2] = operator;
                    values[3] = item;
                    values[4] = totalQty;
                    values[10] = [...remarks].join("\n") || null;
                }
                matrix.slice(start, start + 5).forEach((value, index) => {
                    values[5 + index] = value;
                });

                const row = worksheet.addRow(values);
                row.height = getWeldingRowHeight(values, columnWidths, measure);
            }
        }

        const lastWorkerRow = worksheet.lastRow.number;
        if (lastWorkerRow > firstWorkerRow) {
            worksheet.mergeCells(`M${firstWorkerRow}:M${lastWorkerRow}`);
        }
        if (operatorCode) {
            worksheet.getCell(`M${firstWorkerRow}`).value = {
                formula: `SUM(E${firstWorkerRow}:E${lastWorkerRow})`,
                result: workerTotal
            };
        }
        for (let rowNumber = firstWorkerRow; rowNumber <= lastWorkerRow; rowNumber++) {
            worksheet.getCell(`M${rowNumber}`).style = {
                ...workerStyle,
                numFmt: Number.isInteger(workerTotal) ? "#,##0" : "General",
                border: {
                    top: rowNumber === firstWorkerRow ? thinBorder : undefined,
                    bottom: rowNumber === lastWorkerRow ? thinBorder : undefined,
                    left: outerBorder,
                    right: outerBorder
                }
            };
        }
    }

    const lastDataRow = worksheet.lastRow.number;
    worksheet.getCell(`M${lastDataRow}`).border.bottom = outerBorder;

    const totalRow = worksheet.addRow([
        "Overall Total Qty", null, null, null,
        { formula: `SUM(E${tableHeadingRow + 1}:E${lastDataRow})`, result: overallTotal }
    ]);
    totalRow.height = 23;
    worksheet.mergeCells(`A${totalRow.number}:D${totalRow.number}`);

    for (let rowNumber = tableHeadingRow; rowNumber <= totalRow.number; rowNumber++) {
        const row = worksheet.getRow(rowNumber);
        const isHeading = rowNumber === tableHeadingRow;
        const isTotal = rowNumber === totalRow.number;
        const [mergeStart, mergeEnd] = isHeading ? [6, 10] : isTotal ? [1, 4] : [0, 0];

        for (let column = 1; column <= headings.length; column++) {
            const cell = row.getCell(column);
            const leftAligned = !isHeading && (column === 4 || column === 11 || (isTotal && column === 1));
            cell.style = {
                font: isHeading || isTotal ? boldFont : font,
                alignment: {
                    horizontal: leftAligned ? "left" : "center",
                    vertical: "middle",
                    wrapText: true
                },
                border: {
                    top: isHeading ? outerBorder : thinBorder,
                    bottom: isTotal || isHeading ? outerBorder : thinBorder,
                    left: column === 1 ? outerBorder : thinBorder,
                    right: column === headings.length ? outerBorder : thinBorder
                }
            };

            if (column > mergeStart && column <= mergeEnd) delete cell.border.left;
            if (column >= mergeStart && column < mergeEnd) delete cell.border.right;
            if (column === 5 && Number.isInteger(isTotal ? overallTotal : cell.value)) {
                cell.numFmt = "#,##0";
            }
        }
    }

    worksheet.pageSetup.printArea = `A1:M${totalRow.number}`;
    return workbook;
}

function getWeldingRowHeight(values, columnWidths, measure) {
    const spaceWidth = measure.measureText(" ").width;
    let maxLines = 1;

    values.forEach((value, index) => {
        // Excel column widths are roughly seven pixels per character at the default zoom.
        const cellWidth = columnWidths[index] * 7 - 10;
        let lines = 0;

        for (const text of String(value ?? "").split(/\r\n?|\n/)) {
            lines++;
            let lineWidth = 0;
            for (const word of text.trim().split(/\s+/)) {
                const wordWidth = measure.measureText(word).width;
                if (lineWidth && lineWidth + spaceWidth + wordWidth > cellWidth) {
                    lines++;
                    lineWidth = 0;
                }

                lineWidth += (lineWidth ? spaceWidth : 0) + wordWidth;
                const extraLines = Math.max(0, Math.ceil(lineWidth / cellWidth) - 1);
                lines += extraLines;
                lineWidth -= extraLines * cellWidth;
            }
        }

        maxLines = Math.max(maxLines, lines);
    });

    return Math.min(409, 5 + maxLines * 14);
}



function getFilteredData() {

    const invoiceFilter =
        document
            .getElementById("filterInvoice")
            .value
            .toLowerCase();

    const itemFilter =
        document
            .getElementById("filterItem")
            .value
            .toLowerCase();

    const operatorFilter =
        document
            .getElementById("filterOperator")
            .value
            .toLowerCase();

    const dateFilter =
        document
            .getElementById("filterDate")
            .value
            .toLowerCase();

    const yearFilter =
        document.getElementById("filterYear")
            .value;

    const monthFilter =
        document.getElementById("filterMonth")
            .value;

    return originalData.filter(row => {

        const invoice =
            String(
                row.Invoice ||
                row.invoice ||
                ""
            ).toLowerCase();

        const item =
            String(
                row.Item ||
                row.item ||
                ""
            ).toLowerCase();

        const operator =
            String(
                row.Operator ||
                row.operator ||
                ""
            ).toLowerCase();

        const parsed =
            parseDate(
                row.Date ||
                row.date
            );


        const year =
            parsed ? parsed.year : "";


        const month =
            parsed ? parsed.monthName : "";


        const day =
            parsed ? parsed.day : "";


        return (

            (!invoiceFilter || invoice === invoiceFilter)

            &&

            (!itemFilter || item === itemFilter)

            &&

            (!operatorFilter || operator === operatorFilter)

            &&

            (!yearFilter || year === yearFilter)

            &&

            (!monthFilter || month === monthFilter)

            &&

            (!dateFilter || day === dateFilter)

        );

    });

}


function populateYear() {

    const select =
        document.getElementById("filterYear");

    select.innerHTML =
        `<option value="">All Years</option>`;

    const years =
        [...new Set(

            originalData.map(row => {

                const date =
                    row.Date ||
                    row.date ||
                    "";

                if (!date) return "";

                const parsed =
                    parseDate(date);

                return parsed
                    ? parsed.year
                    : "";

            })

        )]
            .filter(Boolean)
            .sort();

    years.forEach(year => {

        select.innerHTML +=
            `<option value="${year}">
                ${year}
            </option>`;

    });

}


const monthOrder = [

    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December"

];


function populateMonth() {

    const year =
        document.getElementById("filterYear").value;


    const select =
        document.getElementById("filterMonth");


    select.innerHTML =
        `<option value="">All Months</option>`;


    let months =
        originalData.filter(row => {


            const parsed =
                parseDate(
                    row.Date ||
                    row.date
                );


            if (!parsed) return false;


            return (
                !year ||
                parsed.year === year
            );


        });


    months =
        [...new Set(

            months.map(row => {


                const parsed =
                    parseDate(
                        row.Date ||
                        row.date
                    );


                return parsed.monthName;


            })

        )];


    months.sort(
        (a, b) =>
            monthOrder.indexOf(a)
            -
            monthOrder.indexOf(b)
    );


    months.forEach(month => {


        select.innerHTML +=

            `<option value="${month}">
            ${month}
        </option>`;


    });

}

function populateDate() {

    const year =
        document.getElementById("filterYear").value;

    const month =
        document.getElementById("filterMonth").value;


    const select =
        document.getElementById("filterDate");


    select.innerHTML =
        `<option value="">All Dates</option>`;


    let dates =
        originalData.filter(row => {


            const parsed =
                parseDate(
                    row.Date ||
                    row.date
                );


            if (!parsed) return false;


            return (

                (!year ||
                    parsed.year === year)

                &&

                (!month ||
                    parsed.monthName === month)

            );


        });


    dates =
        [...new Set(

            dates.map(row => {

                const parsed =
                    parseDate(
                        row.Date ||
                        row.date
                    );


                return parsed
                    ? parsed.day
                    : "";


            })

        )];


    dates.sort(
        (a, b) => Number(a) - Number(b)
    );


    dates.forEach(day => {


        select.innerHTML +=

            `<option value="${day}">
            ${day}
        </option>`;


    });


}






document
    .getElementById("filterYear")
    .addEventListener("change", () => {

        populateMonth();

        populateDate();

        applyFilters();

    });

document
    .getElementById("filterMonth")
    .addEventListener("change", () => {

        populateDate();

        applyFilters();

    });