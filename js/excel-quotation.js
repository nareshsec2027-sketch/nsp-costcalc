/**
 * NSP CostCalc — Professional Quotation Excel Generator (Debug 02 Reconstruction)
 * 
 * Establishes an authentic, executive-grade industrial quotation document:
 * 1. Strict 4-column document grid: DESCRIPTION (Col A) | PRICE (Rs.) (Col B) | QTY (Col C) | TOTAL (Rs.) (Col D)
 * 2. Mathematically precise image anchoring spanning columns A to D at native aspect ratio.
 * 3. Dedicated component subtotal rows with subtle gray fill.
 * 4. Transparent specs showing exact weight, chargeable weight, and material rate.
 * 5. Integrated commercial summary reconciling to the final quote total.
 * 6. Clean A4 portrait page setup with fit-to-width and zero horizontal overflow.
 */

(function (root) {
    'use strict';

    // Exact 4-Column Grid Widths (in Excel character width units)
    // Col A: 46 (Description) | Col B: 15 (Price) | Col C: 15 (Qty / Reference Labels) | Col D: 19 (Total)
    // Combined width = 95 units = 685 px (Calculated combined width)
    // Col C width 15 ensures 'Quotation No.:' and 'Product Code:' fit with zero clipping in document meta
    const GRID_COLUMNS = [
        { key: 'A', width: 46 }, // DESCRIPTION
        { key: 'B', width: 16 }, // PRICE (Rs.)
        { key: 'C', width: 15 }, // QTY
        { key: 'D', width: 19 }  // TOTAL (Rs.)
    ];

    const TOTAL_GRID_PIXELS = 692; // Combined pixel width of Cols A through D

    // Color Palette matching NSP Engineering Products official branding
    const COLOR_NAVY = 'FF142E60';      // Deep Navy Blue for primary headers
    const COLOR_TEXT_NAVY = 'FF142E60'; // Navy for title
    const COLOR_SUBTOTAL_BG = 'FFF1F5F9';// Professional subtle gray for subtotal rows
    const COLOR_TOTAL_BG = 'FFD9EAD3';   // Light green highlight for Final Quote Total
    const COLOR_BOX_BG = 'FFF8FAFC';     // Clean off-white background
    const COLOR_BORDER = 'FFCBD5E1';     // Crisp border gray
    const COLOR_DARK_BORDER = 'FF475569';// Dark border for summaries

    // Border Styles
    const borderThin = {
        top: { style: 'thin', color: { argb: COLOR_BORDER } },
        bottom: { style: 'thin', color: { argb: COLOR_BORDER } },
        left: { style: 'thin', color: { argb: COLOR_BORDER } },
        right: { style: 'thin', color: { argb: COLOR_BORDER } }
    };

    const borderTableHeader = {
        top: { style: 'thin', color: { argb: 'FF000000' } },
        bottom: { style: 'medium', color: { argb: 'FF000000' } },
        left: { style: 'thin', color: { argb: 'FF000000' } },
        right: { style: 'thin', color: { argb: 'FF000000' } }
    };

    const borderSubtotal = {
        top: { style: 'thin', color: { argb: 'FF64748B' } },
        bottom: { style: 'thin', color: { argb: 'FF64748B' } },
        left: { style: 'thin', color: { argb: COLOR_BORDER } },
        right: { style: 'thin', color: { argb: COLOR_BORDER } }
    };

    const borderFinalTotal = {
        top: { style: 'medium', color: { argb: 'FF142E60' } },
        bottom: { style: 'double', color: { argb: 'FF142E60' } },
        left: { style: 'medium', color: { argb: 'FF142E60' } },
        right: { style: 'medium', color: { argb: 'FF142E60' } }
    };

    /**
     * Format shape dimensions dynamically
     */
    function formatShapeDimensions(mat) {
        const d = mat.dimensions || {};
        switch (mat.shape) {
            case 'Flat Plate':
            case 'Rectangular Bar':
                return `${d.length || 0} × ${d.width || 0} × ${d.thickness || 0} mm`;
            case 'Round Bar':
                return `Ø${d.diameter || 0} × ${d.length || 0} mm`;
            case 'Square Bar':
                return `${d.side || 0} × ${d.side || 0} × ${d.length || 0} mm`;
            case 'Circular Plate':
                return `Ø${d.diameter || 0} × ${d.thickness || 0} mm`;
            case 'Hollow Round Pipe':
                return `OD Ø${d.outer_diameter || 0} × ID Ø${d.inner_diameter || 0} × ${d.length || 0} mm`;
            case 'Square Hollow Section':
                return `${d.outer_width || 0} × ${d.outer_width || 0} × ${d.wall_thickness || 0} thk × ${d.length || 0} mm`;
            case 'Rectangular Hollow Section':
                return `${d.outer_width || 0} × ${d.outer_height || 0} × ${d.wall_thickness || 0} thk × ${d.length || 0} mm`;
            default:
                return Object.entries(d).map(([k, v]) => `${k}:${v}`).join(' × ') + ' mm';
        }
    }

    /**
     * Format date to DD.MM.YYYY
     */
    function formatDisplayDate(dateStr) {
        if (!dateStr) return '';
        if (dateStr.includes('-')) {
            const parts = dateStr.split('-');
            if (parts.length === 3) return `${parts[2]}.${parts[1]}.${parts[0]}`;
        }
        return dateStr;
    }

    function round2(v) {
        return Math.round((Number(v) || 0) * 100) / 100;
    }

    function round3(v) {
        return Math.round((Number(v) || 0) * 1000) / 1000;
    }

    /**
     * Calculate readable Excel row height (in pt) for wrapped text.
     * Accounts for column width (single or merged), indentation, font size,
     * explicit newline characters, and word-wrapping.
     */
    function calculateRowHeight(text, options) {
        const opts = options || {};
        const fontSize = opts.fontSize || 10;
        const indentSpaces = opts.indentSpaces || 0;
        const colWidth = opts.colWidth || 46;
        const minHeight = opts.minHeight || 18;
        const padding = opts.padding !== undefined ? opts.padding : 4;

        if (text === null || text === undefined || text === '') {
            return minHeight;
        }

        const fontScale = 11 / fontSize;
        const effectiveCharsPerLine = Math.max(
            12,
            Math.floor((colWidth - 2 - indentSpaces * 0.65) * fontScale * 0.90)
        );

        const paragraphs = String(text).split(/\r?\n/);
        let totalLines = 0;

        paragraphs.forEach(para => {
            const trimmed = para.trimEnd();
            if (!trimmed) {
                totalLines += 1;
                return;
            }
            const words = trimmed.split(/\s+/);
            let currentLineLen = 0;
            let paraLines = 1;

            words.forEach(word => {
                if (word.length > effectiveCharsPerLine) {
                    if (currentLineLen > 0) {
                        paraLines++;
                        currentLineLen = 0;
                    }
                    const extraLines = Math.ceil(word.length / effectiveCharsPerLine) - 1;
                    paraLines += extraLines;
                    currentLineLen = word.length % effectiveCharsPerLine || effectiveCharsPerLine;
                } else if (currentLineLen === 0) {
                    currentLineLen = word.length;
                } else if (currentLineLen + 1 + word.length <= effectiveCharsPerLine) {
                    currentLineLen += 1 + word.length;
                } else {
                    paraLines++;
                    currentLineLen = word.length;
                }
            });

            totalLines += paraLines;
        });

        const lineHeight = Math.max(13, fontSize * 1.4);
        const computed = Math.ceil(totalLines * lineHeight + padding);
        return Math.max(minHeight, computed);
    }

    /**
     * Generate the official ExcelJS Workbook
     */
    async function generateQuotationWorkbook(state, batch) {
        const Excel = (typeof ExcelJS !== 'undefined') ? ExcelJS : root.ExcelJS;
        if (!Excel) {
            throw new Error('ExcelJS library is not available.');
        }

        const Core = (typeof NSPCostCalcCore !== 'undefined')
            ? NSPCostCalcCore
            : (root.NSPCostCalcCore || (typeof require !== 'undefined' ? require('./calculator-core.js') : null));
        if (!Core || typeof Core.buildNormalizedQuotation !== 'function') {
            throw new Error('NSPCostCalcCore.buildNormalizedQuotation is not available.');
        }

        const norm = Core.buildNormalizedQuotation(state, batch);

        const branding = (typeof NSP_BRANDING !== 'undefined')
            ? NSP_BRANDING
            : (root.NSP_BRANDING || (typeof require !== 'undefined' ? require('./company-assets.js') : null));

        const wb = new Excel.Workbook();
        wb.creator = 'NSP Engineering Products';
        wb.lastModifiedBy = 'NSP CostCalc';
        wb.created = new Date();
        wb.modified = new Date();

        // -------------------------------------------------------------
        // PRE-CALCULATE DYNAMIC ROW HEIGHTS & DOCUMENT PAGINATION
        // -------------------------------------------------------------
        const mergedMetaLeftWidth = GRID_COLUMNS[0].width + GRID_COLUMNS[1].width; // A:B = 62
        const mergedFullWidth = GRID_COLUMNS.reduce((s, c) => s + c.width, 0);     // A:D = 96
        const colAWidth = GRID_COLUMNS[0].width;                                   // A = 46

        const subjectFullText = norm.meta.subjectLine ? `Subject: ${norm.meta.subjectLine}` : '';
        const subjectRowHeight = subjectFullText
            ? calculateRowHeight(subjectFullText, { fontSize: 9.5, colWidth: mergedFullWidth, minHeight: 20, padding: 6 })
            : 0;
        const customerAddressText = norm.meta.customerAddress || '';
        const addrRowHeight = calculateRowHeight(customerAddressText, { fontSize: 9.5, colWidth: mergedMetaLeftWidth, minHeight: 18, padding: 5 });
        const custNameRowHeight = calculateRowHeight('To: ' + norm.meta.customerName, { fontSize: 10.5, colWidth: mergedMetaLeftWidth, minHeight: 18, padding: 5 });
        const attnRowHeight = norm.meta.kindAttention
            ? calculateRowHeight(`Kind Attn: ${norm.meta.kindAttention}`, { fontSize: 9.5, colWidth: mergedMetaLeftWidth, minHeight: 18, padding: 5 })
            : 18;
        const headerAndRefHeight = 109.25 + 4 + 22 + 4 + (custNameRowHeight + addrRowHeight + attnRowHeight + subjectRowHeight) + 4 + 22;

        let totalComponentsHeight = 0;
        const compPlans = norm.components.map(comp => {
            const titleText = `${comp.sNo}. ${comp.componentName}`;
            const titleHeight = calculateRowHeight(titleText, { fontSize: 10.5, colWidth: colAWidth, indentSpaces: 1, minHeight: 18 });

            const specLines = [
                `    Matl: ${comp.materialName}  |  Size: ${comp.dimensionsText}`,
                `    Chargeable Weight: ${comp.chargeableWeightText}  |  Rate: ${comp.rateText}`
            ];
            const specHeights = specLines.map(line =>
                calculateRowHeight(line, { fontSize: 9, colWidth: colAWidth, indentSpaces: 4, minHeight: 17 })
            );

            const matHeight = calculateRowHeight('    Material', { fontSize: 10, colWidth: colAWidth, indentSpaces: 4, minHeight: 18 });

            const opHeights = comp.operations.map(op =>
                calculateRowHeight(`    ${op.label}`, { fontSize: 10, colWidth: colAWidth, indentSpaces: 4, minHeight: 18 })
            );

            const subtotalText = `Subtotal — ${comp.componentName}`;
            const subtotalHeight = calculateRowHeight(subtotalText, { fontSize: 10.5, colWidth: colAWidth, indentSpaces: 1, minHeight: 19 });

            const totalH = titleHeight
                + specHeights.reduce((a, b) => a + b, 0)
                + matHeight
                + opHeights.reduce((a, b) => a + b, 0)
                + subtotalHeight
                + 4;
            totalComponentsHeight += totalH;

            return {
                titleText,
                titleHeight,
                specLines,
                specHeights,
                matHeight,
                opHeights,
                subtotalText,
                subtotalHeight,
                height: totalH
            };
        });

        let unlinkedOpsHeight = 0;
        const unlinkedOpHeights = norm.unlinkedOperations.map(op => {
            const h = calculateRowHeight(`    ${op.label}`, { fontSize: 10, colWidth: colAWidth, indentSpaces: 4, minHeight: 18 });
            unlinkedOpsHeight += h;
            return h;
        });
        if (norm.unlinkedOperations.length > 0) {
            unlinkedOpsHeight += 18 + 4;
        }

        let accHeight = 0;
        const accHeights = norm.accessories.map(a => {
            const h = calculateRowHeight(`    ${a.description}`, { fontSize: 10, colWidth: colAWidth, indentSpaces: 4, minHeight: 18 });
            accHeight += h;
            return h;
        });
        if (norm.accessories.length > 0) {
            accHeight += 18 + 18 + 4;
        }

        let summaryHeight = 18 + 18 + 18 + 18; // mfg cost + margin/markup + pre-discount + gst/excl-gst
        if (norm.commercial.hasDiscount) summaryHeight += 36;
        summaryHeight += 24; // final total
        const footerHeight = 4 + 98.0;
        const summaryAndFooterHeight = summaryHeight + footerHeight;

        const estimatedTotalHeight = headerAndRefHeight + totalComponentsHeight + unlinkedOpsHeight + accHeight + summaryAndFooterHeight;
        const isSinglePage = estimatedTotalHeight <= 880;

        const quoteRefNo = norm.meta.quoteNo;

        const ws = wb.addWorksheet('Quotation', {
            views: [{ showGridLines: false, zoomScale: 100 }],
            pageSetup: {
                paperSize: 9, // A4
                orientation: 'portrait',
                fitToPage: true,
                fitToWidth: 1,
                fitToHeight: isSinglePage ? 1 : 0, // Automatically fits single-page documents without overflow
                margins: {
                    left: 0.35,
                    right: 0.35,
                    top: 0.65,
                    bottom: 0.65,
                    header: 0.30,
                    footer: 0.30
                },
                horizontalCentered: true
            },
            headerFooter: {
                differentFirst: true,
                firstHeader: '',
                firstFooter: '&R&8Page &P of &N',
                oddHeader: `&L&9&BNSP ENGINEERING PRODUCTS&R&9Quotation Ref: ${quoteRefNo}`,
                oddFooter: `&L&8NSP Engineering Products — Ref: ${quoteRefNo}&R&8Page &P of &N`
            }
        });

        // Set direct headerFooter properties on worksheet for complete ExcelJS compatibility
        ws.headerFooter = {
            differentFirst: true,
            firstHeader: '',
            firstFooter: '&R&8Page &P of &N',
            oddHeader: `&L&9&BNSP ENGINEERING PRODUCTS&R&9Quotation Ref: ${quoteRefNo}`,
            oddFooter: `&L&8NSP Engineering Products — Ref: ${quoteRefNo}&R&8Page &P of &N`
        };

        // Set strictly the 4 columns
        ws.columns = GRID_COLUMNS;

        // -------------------------------------------------------------
        // 1. EMBED COMPANY LETTERHEAD HEADER BANNER
        // Original PNG: 1187 × 242 px (Aspect ratio: 0.203875)
        // Calculated height for 685 px (513.75 pt) width:
        // Height = 513.75 * (242 / 1187) = 104.74 pt = 139.65 px
        // Reserve rows 1 to 5: 4 rows @ 21 pt + 1 row @ 20.75 pt = 104.75 pt (0.008% precision!)
        // -------------------------------------------------------------
        if (branding && branding.headerBase64) {
            const headerImgId = wb.addImage({
                base64: branding.headerBase64,
                extension: 'png'
            });

            // Anchor across col 0 (left of A) to col 4 (right of D)
            ws.addImage(headerImgId, {
                tl: { col: 0, row: 0 },
                br: { col: 4, row: 5 }
            });
        }

        for (let r = 1; r <= 4; r++) {
            ws.getRow(r).height = 22;
        }
        ws.getRow(5).height = 21.25;

        // Row 6: Small vertical gap
        ws.getRow(6).height = 4;

        // -------------------------------------------------------------
        // 2. DOCUMENT TITLE: QUOTATION
        // Centered across columns A to D
        // -------------------------------------------------------------
        ws.mergeCells('A7:D7');
        const titleCell = ws.getCell('A7');
        titleCell.value = 'QUOTATION';
        titleCell.font = { name: 'Arial', size: 15, bold: true, color: { argb: COLOR_TEXT_NAVY } };
        titleCell.alignment = { horizontal: 'center', vertical: 'middle' };
        ws.getRow(7).height = 22;

        // Row 8: Small gap
        ws.getRow(8).height = 4;

        // -------------------------------------------------------------
        // 3. CUSTOMER DETAILS & QUOTATION REFERENCE (Rows 9–13)
        // Neatly framed in a 4-column structured box:
        // Left: Cols A:B (Customer Address & Attention)
        // Right: Col C (Labels, right-aligned) & Col D (Values, left/center-aligned)
        // -------------------------------------------------------------
        const customerName = norm.meta.customerName;
        const customerAddress = norm.meta.customerAddress;
        const kindAttention = norm.meta.kindAttention;
        const quoteNo = norm.meta.quoteNo;
        const quoteDate = norm.meta.quoteDate;
        const hsnCode = norm.meta.hsnCode;
        const productCode = norm.meta.productCode;

        // Row 9: Customer Name / Quotation No.
        ws.mergeCells('A9:B9');
        ws.getCell('A9').value = 'To: ' + customerName;
        ws.getCell('A9').font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
        ws.getCell('A9').alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };

        ws.getCell('C9').value = 'Quotation No.:';
        ws.getCell('C9').font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF334155' } };
        ws.getCell('C9').alignment = { vertical: 'middle', horizontal: 'right' };

        ws.getCell('D9').value = quoteNo;
        ws.getCell('D9').font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF0F172A' } };
        ws.getCell('D9').alignment = { vertical: 'middle', horizontal: 'left' };
        ws.getRow(9).height = custNameRowHeight;

        // Row 10: Address / Date
        ws.mergeCells('A10:B10');
        ws.getCell('A10').value = customerAddress;
        ws.getCell('A10').font = { name: 'Arial', size: 9.5, color: { argb: 'FF334155' } };
        ws.getCell('A10').alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };

        ws.getCell('C10').value = 'Date:';
        ws.getCell('C10').font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF334155' } };
        ws.getCell('C10').alignment = { vertical: 'middle', horizontal: 'right' };

        ws.getCell('D10').value = quoteDate;
        ws.getCell('D10').font = { name: 'Arial', size: 10, color: { argb: 'FF0F172A' } };
        ws.getCell('D10').alignment = { vertical: 'middle', horizontal: 'left' };
        ws.getRow(10).height = addrRowHeight;

        // Row 11: Attention / HSN Code (or Product Code)
        ws.mergeCells('A11:B11');
        ws.getCell('A11').value = kindAttention ? `Kind Attn: ${kindAttention}` : '';
        ws.getCell('A11').font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF1E293B' } };
        ws.getCell('A11').alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };

        if (hsnCode) {
            ws.getCell('C11').value = 'HSN Code:';
            ws.getCell('C11').font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF334155' } };
            ws.getCell('C11').alignment = { vertical: 'middle', horizontal: 'right' };

            ws.getCell('D11').value = hsnCode;
            ws.getCell('D11').font = { name: 'Arial', size: 10, color: { argb: 'FF0F172A' } };
            ws.getCell('D11').alignment = { vertical: 'middle', horizontal: 'left' };
        } else if (productCode) {
            ws.getCell('C11').value = 'Product Code:';
            ws.getCell('C11').font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF334155' } };
            ws.getCell('C11').alignment = { vertical: 'middle', horizontal: 'right' };

            ws.getCell('D11').value = productCode;
            ws.getCell('D11').font = { name: 'Arial', size: 10, color: { argb: 'FF0F172A' } };
            ws.getCell('D11').alignment = { vertical: 'middle', horizontal: 'left' };
        }
        ws.getRow(11).height = attnRowHeight;

        // Row 12: Project / Job Subject Line
        const hasSubject = !!norm.meta.subjectLine;
        if (hasSubject) {
            ws.mergeCells('A12:D12');
            ws.getCell('A12').value = `Subject: ${norm.meta.subjectLine}`;
            ws.getCell('A12').font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF1E293B' } };
            ws.getCell('A12').alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
            ws.getRow(12).height = subjectRowHeight || 20;
        }

        // Apply clean border around the customer/reference header box (Rows 9–12)
        const headerEndRow = hasSubject ? 12 : 11;
        for (let r = 9; r <= headerEndRow; r++) {
            ['A', 'B', 'C', 'D'].forEach(c => {
                const cell = ws.getCell(`${c}${r}`);
                cell.border = {
                    top: r === 9 ? { style: 'thin', color: { argb: COLOR_BORDER } } : undefined,
                    bottom: r === headerEndRow ? { style: 'thin', color: { argb: COLOR_BORDER } } : undefined,
                    left: c === 'A' ? { style: 'thin', color: { argb: COLOR_BORDER } } : undefined,
                    right: c === 'D' ? { style: 'thin', color: { argb: COLOR_BORDER } } : undefined
                };
            });
        }

        // Gap row before table
        let curRow = headerEndRow + 1;
        ws.getRow(curRow).height = 4;
        curRow++;

        // -------------------------------------------------------------
        // 4. MAIN MANUFACTURING TABLE HEADER
        // DESCRIPTION | UNIT PRICE (Rs.) | QTY | TOTAL (Rs.)
        // Deep Navy Blue (#142E60), White Bold Text, Height: 22 pt
        // -------------------------------------------------------------
        const tableHeaderRow = curRow;
        ws.getRow(tableHeaderRow).height = 22;

        const headers = [
            { col: 'A', text: 'DESCRIPTION', align: 'center' },
            { col: 'B', text: 'PRICE (Rs.)', align: 'center' },
            { col: 'C', text: 'QTY', align: 'center' },
            { col: 'D', text: 'TOTAL (Rs.)', align: 'center' }
        ];

        headers.forEach(h => {
            const cell = ws.getCell(`${h.col}${tableHeaderRow}`);
            cell.value = h.text;
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_NAVY } };
            cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
            cell.alignment = { vertical: 'middle', horizontal: h.align };
            cell.border = borderTableHeader;
        });
        curRow++;

        if (!isSinglePage) {
            ws.pageSetup.printTitlesRow = `${tableHeaderRow}:${tableHeaderRow}`;
        }

        let currentPageRemainingHeight = 748 - headerAndRefHeight;

        // -------------------------------------------------------------
        // 5. COMPONENT MANUFACTURING SECTIONS
        // -------------------------------------------------------------
        norm.components.forEach((comp, idx) => {
            const compPlan = compPlans[idx];

            const isLastComp = (idx === norm.components.length - 1);
            const wouldOrphanSummary = isLastComp && (currentPageRemainingHeight - compPlan.height < summaryAndFooterHeight);

            if (!isSinglePage && idx > 0 && (compPlan.height > currentPageRemainingHeight || wouldOrphanSummary)) {
                if (curRow > 1) {
                    ws.getRow(curRow - 1).addPageBreak();
                }
                currentPageRemainingHeight = 748 - compPlan.height;
            } else {
                currentPageRemainingHeight -= compPlan.height;
            }

            // 5.1 Component Title Row
            ws.getCell(`A${curRow}`).value = compPlan.titleText;
            ws.getCell(`A${curRow}`).font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
            ws.getCell(`A${curRow}`).alignment = { vertical: 'middle', horizontal: 'left', indent: 1, wrapText: true };
            ws.getCell(`B${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };
            ws.getCell(`C${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };
            ws.getCell(`D${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };
            ws.getCell(`A${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };

            ['A', 'B', 'C', 'D'].forEach(c => {
                ws.getCell(`${c}${curRow}`).border = borderThin;
            });
            ws.getRow(curRow).height = compPlan.titleHeight;
            curRow++;

            // 5.2 Compact Customer-Facing Material Specifications
            compPlan.specLines.forEach((spec, sIdx) => {
                const cell = ws.getCell(`A${curRow}`);
                cell.value = spec;
                cell.font = { name: 'Arial', size: 9, color: { argb: 'FF475569' } };
                cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };

                ['A', 'B', 'C', 'D'].forEach(c => {
                    ws.getCell(`${c}${curRow}`).border = {
                        left: { style: 'thin', color: { argb: COLOR_BORDER } },
                        right: { style: 'thin', color: { argb: COLOR_BORDER } }
                    };
                });
                ws.getRow(curRow).height = compPlan.specHeights[sIdx];
                curRow++;
            });

            // 5.3 Material Cost Row
            const rawCell = ws.getCell(`A${curRow}`);
            rawCell.value = '    Material';
            rawCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
            rawCell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };

            if (comp.materialUnitPrice !== null) {
                const rawPriceCell = ws.getCell(`B${curRow}`);
                rawPriceCell.value = comp.materialUnitPrice;
                rawPriceCell.numFmt = '#,##0.00';
                rawPriceCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                rawPriceCell.alignment = { vertical: 'middle', horizontal: 'right' };
            }
            if (comp.materialQuantity !== null) {
                const rawQtyCell = ws.getCell(`C${curRow}`);
                rawQtyCell.value = comp.materialQuantity;
                rawQtyCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                rawQtyCell.alignment = { vertical: 'middle', horizontal: 'center' };
            }

            const rawTotCell = ws.getCell(`D${curRow}`);
            rawTotCell.value = comp.materialCost;
            rawTotCell.numFmt = '#,##0.00';
            rawTotCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
            rawTotCell.alignment = { vertical: 'middle', horizontal: 'right' };

            ['A', 'B', 'C', 'D'].forEach(c => {
                ws.getCell(`${c}${curRow}`).border = {
                    left: { style: 'thin', color: { argb: COLOR_BORDER } },
                    right: { style: 'thin', color: { argb: COLOR_BORDER } }
                };
            });
            ws.getRow(curRow).height = compPlan.matHeight;
            curRow++;

            // 5.4 Machining Operations
            comp.operations.forEach((op, oIdx) => {
                const opCell = ws.getCell(`A${curRow}`);
                opCell.value = `    ${op.label}`;
                opCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                opCell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };

                if (op.unitPrice !== null) {
                    const opPriceCell = ws.getCell(`B${curRow}`);
                    opPriceCell.value = op.unitPrice;
                    opPriceCell.numFmt = '#,##0.00';
                    opPriceCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                    opPriceCell.alignment = { vertical: 'middle', horizontal: 'right' };
                }
                if (op.quantity !== null) {
                    const opQtyCell = ws.getCell(`C${curRow}`);
                    opQtyCell.value = op.quantity;
                    opQtyCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                    opQtyCell.alignment = { vertical: 'middle', horizontal: 'center' };
                }

                const opTotCell = ws.getCell(`D${curRow}`);
                opTotCell.value = op.total;
                opTotCell.numFmt = '#,##0.00';
                opTotCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                opTotCell.alignment = { vertical: 'middle', horizontal: 'right' };

                ['A', 'B', 'C', 'D'].forEach(c => {
                    ws.getCell(`${c}${curRow}`).border = {
                        left: { style: 'thin', color: { argb: COLOR_BORDER } },
                        right: { style: 'thin', color: { argb: COLOR_BORDER } }
                    };
                });
                ws.getRow(curRow).height = compPlan.opHeights[oIdx];
                curRow++;
            });

            // 5.5 Component Subtotal Row
            ws.getCell(`A${curRow}`).value = compPlan.subtotalText;
            ws.getCell(`A${curRow}`).font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
            ws.getCell(`A${curRow}`).alignment = { vertical: 'middle', horizontal: 'left', indent: 1, wrapText: true };

            const compSubtotalCell = ws.getCell(`D${curRow}`);
            compSubtotalCell.value = comp.subtotal;
            compSubtotalCell.numFmt = '#,##0.00';
            compSubtotalCell.font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
            compSubtotalCell.alignment = { vertical: 'middle', horizontal: 'right' };

            ['A', 'B', 'C', 'D'].forEach(c => {
                const cell = ws.getCell(`${c}${curRow}`);
                cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_SUBTOTAL_BG } };
                cell.border = borderSubtotal;
            });
            ws.getRow(curRow).height = compPlan.subtotalHeight;
            curRow++;

            ws.getRow(curRow).height = 4;
            curRow++;
        });

        // 5.6 General / Unlinked Operations (if any)
        if (norm.unlinkedOperations.length > 0) {
            if (!isSinglePage && unlinkedOpsHeight > currentPageRemainingHeight) {
                if (curRow > 1) {
                    ws.getRow(curRow - 1).addPageBreak();
                }
                currentPageRemainingHeight = 748 - unlinkedOpsHeight;
            } else {
                currentPageRemainingHeight -= unlinkedOpsHeight;
            }

            ws.getCell(`A${curRow}`).value = 'GENERAL / BATCH OPERATIONS';
            ws.getCell(`A${curRow}`).font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
            ws.getCell(`A${curRow}`).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
            ['A', 'B', 'C', 'D'].forEach(c => {
                const cell = ws.getCell(`${c}${curRow}`);
                cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };
                cell.border = borderThin;
            });
            ws.getRow(curRow).height = 18;
            curRow++;

            norm.unlinkedOperations.forEach((op, uIdx) => {
                ws.getCell(`A${curRow}`).value = `    ${op.label}`;
                ws.getCell(`A${curRow}`).font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                ws.getCell(`A${curRow}`).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };

                const opTotCell = ws.getCell(`D${curRow}`);
                opTotCell.value = op.total;
                opTotCell.numFmt = '#,##0.00';
                opTotCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                opTotCell.alignment = { vertical: 'middle', horizontal: 'right' };

                ['A', 'B', 'C', 'D'].forEach(c => {
                    ws.getCell(`${c}${curRow}`).border = {
                        left: { style: 'thin', color: { argb: COLOR_BORDER } },
                        right: { style: 'thin', color: { argb: COLOR_BORDER } }
                    };
                });
                ws.getRow(curRow).height = unlinkedOpHeights[uIdx];
                curRow++;
            });

            ws.getRow(curRow).height = 4;
            curRow++;
        }

        // -------------------------------------------------------------
        // 6. ACCESSORIES & BOUGHT-OUT ITEMS (Empty rows already excluded)
        // -------------------------------------------------------------
        if (norm.accessories.length > 0) {
            if (!isSinglePage && accHeight > currentPageRemainingHeight) {
                if (curRow > 1) {
                    ws.getRow(curRow - 1).addPageBreak();
                }
                currentPageRemainingHeight = 748 - accHeight;
            } else {
                currentPageRemainingHeight -= accHeight;
            }

            ws.getCell(`A${curRow}`).value = 'ACCESSORIES & BOUGHT-OUT ITEMS';
            ws.getCell(`A${curRow}`).font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
            ws.getCell(`A${curRow}`).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
            ['A', 'B', 'C', 'D'].forEach(c => {
                const cell = ws.getCell(`${c}${curRow}`);
                cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };
                cell.border = borderThin;
            });
            ws.getRow(curRow).height = 18;
            curRow++;

            norm.accessories.forEach((acc, aIdx) => {
                const accCell = ws.getCell(`A${curRow}`);
                accCell.value = `    ${acc.description}`;
                accCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                accCell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };

                if (acc.unitPrice !== null) {
                    const accRate = ws.getCell(`B${curRow}`);
                    accRate.value = acc.unitPrice;
                    accRate.numFmt = '#,##0.00';
                    accRate.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                    accRate.alignment = { vertical: 'middle', horizontal: 'right' };
                }

                if (acc.quantity !== null) {
                    const accQtyCell = ws.getCell(`C${curRow}`);
                    accQtyCell.value = acc.quantity;
                    accQtyCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                    accQtyCell.alignment = { vertical: 'middle', horizontal: 'center' };
                }

                const accTotal = ws.getCell(`D${curRow}`);
                accTotal.value = acc.total;
                accTotal.numFmt = '#,##0.00';
                accTotal.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                accTotal.alignment = { vertical: 'middle', horizontal: 'right' };

                ['A', 'B', 'C', 'D'].forEach(c => {
                    ws.getCell(`${c}${curRow}`).border = {
                        left: { style: 'thin', color: { argb: COLOR_BORDER } },
                        right: { style: 'thin', color: { argb: COLOR_BORDER } }
                    };
                });
                ws.getRow(curRow).height = accHeights[aIdx];
                curRow++;
            });

            ws.getCell(`A${curRow}`).value = 'Subtotal — Accessories & Bought-outs';
            ws.getCell(`A${curRow}`).font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
            ws.getCell(`A${curRow}`).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };

            const accSubtotalCell = ws.getCell(`D${curRow}`);
            accSubtotalCell.value = norm.accessoriesSubtotal;
            accSubtotalCell.numFmt = '#,##0.00';
            accSubtotalCell.font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
            accSubtotalCell.alignment = { vertical: 'middle', horizontal: 'right' };

            ['A', 'B', 'C', 'D'].forEach(c => {
                const cell = ws.getCell(`${c}${curRow}`);
                cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_SUBTOTAL_BG } };
                cell.border = borderSubtotal;
            });
            ws.getRow(curRow).height = 18;
            curRow++;

            ws.getRow(curRow).height = 4;
            curRow++;
        }

        // -------------------------------------------------------------
        // 7. COMMERCIAL SUMMARY SECTION
        // -------------------------------------------------------------
        if (!isSinglePage && summaryAndFooterHeight > currentPageRemainingHeight) {
            if (curRow > 1) {
                ws.getRow(curRow - 1).addPageBreak();
            }
            currentPageRemainingHeight = 748 - summaryAndFooterHeight;
        }

        const comm = norm.commercial;

        // 7.1 Total Manufacturing Cost Subtotal
        ws.mergeCells(`A${curRow}:C${curRow}`);
        const mfgLabel = ws.getCell(`A${curRow}`);
        mfgLabel.value = 'Total Manufacturing Cost:';
        mfgLabel.font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
        mfgLabel.alignment = { vertical: 'middle', horizontal: 'right' };

        const mfgVal = ws.getCell(`D${curRow}`);
        mfgVal.value = comm.manufacturingCost;
        mfgVal.numFmt = '#,##0.00';
        mfgVal.font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
        mfgVal.alignment = { vertical: 'middle', horizontal: 'right' };

        ['A', 'B', 'C', 'D'].forEach(c => {
            ws.getCell(`${c}${curRow}`).border = {
                top: { style: 'thin', color: { argb: COLOR_DARK_BORDER } },
                bottom: { style: 'thin', color: { argb: COLOR_BORDER } }
            };
        });
        ws.getRow(curRow).height = 18;
        curRow++;

        // 7.2 Profit Margin or Cost Markup Row
        ws.mergeCells(`A${curRow}:C${curRow}`);
        const marginLabel = ws.getCell(`A${curRow}`);
        marginLabel.value = comm.pricingLabel;
        marginLabel.font = { name: 'Arial', size: 9.5, color: { argb: 'FF334155' } };
        marginLabel.alignment = { vertical: 'middle', horizontal: 'right' };

        const marginVal = ws.getCell(`D${curRow}`);
        marginVal.value = comm.profitAmount;
        marginVal.numFmt = '#,##0.00';
        marginVal.font = { name: 'Arial', size: 9.5, color: { argb: 'FF334155' } };
        marginVal.alignment = { vertical: 'middle', horizontal: 'right' };
        ws.getRow(curRow).height = 16;
        curRow++;

        // 7.3 Selling Price Before Discount
        ws.mergeCells(`A${curRow}:C${curRow}`);
        const preDiscLabel = ws.getCell(`A${curRow}`);
        preDiscLabel.value = comm.hasDiscount ? 'Selling Price (Pre-Discount):' : 'Selling Price:';
        preDiscLabel.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
        preDiscLabel.alignment = { vertical: 'middle', horizontal: 'right' };

        const preDiscVal = ws.getCell(`D${curRow}`);
        preDiscVal.value = comm.sellingPriceBeforeDiscount;
        preDiscVal.numFmt = '#,##0.00';
        preDiscVal.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
        preDiscVal.alignment = { vertical: 'middle', horizontal: 'right' };
        ws.getRow(curRow).height = 16;
        curRow++;

        // 7.4 Discount (hidden when zero)
        if (comm.hasDiscount) {
            ws.mergeCells(`A${curRow}:C${curRow}`);
            const discLabel = ws.getCell(`A${curRow}`);
            discLabel.value = comm.discountType === 'PERCENT'
                ? `Discount (${comm.discountValue}%):`
                : 'Discount (Flat):';
            discLabel.font = { name: 'Arial', size: 9.5, color: { argb: 'FFB91C1C' } };
            discLabel.alignment = { vertical: 'middle', horizontal: 'right' };

            const discVal = ws.getCell(`D${curRow}`);
            discVal.value = -comm.discountAmount;
            discVal.numFmt = '#,##0.00';
            discVal.font = { name: 'Arial', size: 9.5, color: { argb: 'FFB91C1C' } };
            discVal.alignment = { vertical: 'middle', horizontal: 'right' };
            ws.getRow(curRow).height = 16;
            curRow++;

            ws.mergeCells(`A${curRow}:C${curRow}`);
            const afterDiscLabel = ws.getCell(`A${curRow}`);
            afterDiscLabel.value = 'Subtotal After Discount:';
            afterDiscLabel.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
            afterDiscLabel.alignment = { vertical: 'middle', horizontal: 'right' };

            const afterDiscVal = ws.getCell(`D${curRow}`);
            afterDiscVal.value = comm.sellingPriceAfterDiscount;
            afterDiscVal.numFmt = '#,##0.00';
            afterDiscVal.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
            afterDiscVal.alignment = { vertical: 'middle', horizontal: 'right' };
            ws.getRow(curRow).height = 16;
            curRow++;
        }

        // 7.5 GST Tax Explicit Display (APPLIED vs ZERO_RATED vs EXCLUDED)
        if (comm.gstMode === 'APPLIED' || comm.gstMode === 'ZERO_RATED') {
            ws.mergeCells(`A${curRow}:C${curRow}`);
            const gstLabel = ws.getCell(`A${curRow}`);
            gstLabel.value = `GST (${comm.gstRate}%):`;
            gstLabel.font = { name: 'Arial', size: 9.5, color: { argb: 'FF334155' } };
            gstLabel.alignment = { vertical: 'middle', horizontal: 'right' };

            const gstVal = ws.getCell(`D${curRow}`);
            gstVal.value = comm.gstAmount;
            gstVal.numFmt = '#,##0.00';
            gstVal.font = { name: 'Arial', size: 9.5, color: { argb: 'FF334155' } };
            gstVal.alignment = { vertical: 'middle', horizontal: 'right' };
            ws.getRow(curRow).height = 16;
            curRow++;
        } else {
            ws.mergeCells(`A${curRow}:D${curRow}`);
            const gstNote = ws.getCell(`A${curRow}`);
            gstNote.value = 'GST: Extra as applicable (Quotation excludes GST)';
            gstNote.font = { name: 'Arial', size: 9, italic: true, color: { argb: 'FF475569' } };
            gstNote.alignment = { vertical: 'middle', horizontal: 'right' };
            ws.getRow(curRow).height = 15;
            curRow++;
        }

        // 7.6 FINAL QUOTE TOTAL
        ws.mergeCells(`A${curRow}:C${curRow}`);
        const totalLabel = ws.getCell(`A${curRow}`);
        totalLabel.value = comm.gstMode === 'APPLIED'
            ? 'FINAL QUOTE TOTAL (Incl. GST):'
            : (comm.gstMode === 'ZERO_RATED' ? 'FINAL QUOTE TOTAL (Incl. 0% GST):' : 'QUOTE TOTAL (Excl. GST):');
        totalLabel.font = { name: 'Arial', size: 12, bold: true, color: { argb: 'FF142E60' } };
        totalLabel.alignment = { vertical: 'middle', horizontal: 'right' };

        const totalVal = ws.getCell(`D${curRow}`);
        totalVal.value = comm.finalAmount;
        totalVal.numFmt = '#,##0.00';
        totalVal.font = { name: 'Arial', size: 12, bold: true, color: { argb: 'FF142E60' } };
        totalVal.alignment = { vertical: 'middle', horizontal: 'right' };

        ['A', 'B', 'C', 'D'].forEach(c => {
            const cell = ws.getCell(`${c}${curRow}`);
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_TOTAL_BG } };
            cell.border = borderFinalTotal;
        });
        ws.getRow(curRow).height = 22;
        curRow++;

        // -------------------------------------------------------------
        // 8. EMBED COMPANY LETTERHEAD FOOTER BANNER
        // Original PNG: 1208 × 221 px (Aspect ratio: 0.182947)
        // Calculated height for 535.8 pt rendered width:
        // Height = 535.8 * (221 / 1208) = 98.02 pt
        // Reserve rows: 5 rows @ 19.6 pt = 98.0 pt (0.02% precision!)
        // Anchored from col 0 (left of A) to col 4 (right of D)
        // -------------------------------------------------------------
        ws.getRow(curRow).height = 4;
        curRow++;

        const footerStartRow = curRow;
        if (branding && branding.footerBase64) {
            const footerImgId = wb.addImage({
                base64: branding.footerBase64,
                extension: 'png'
            });

            ws.addImage(footerImgId, {
                tl: { col: 0, row: footerStartRow - 1 },
                br: { col: 4, row: footerStartRow + 4 }
            });
        }

        for (let r = footerStartRow; r <= footerStartRow + 4; r++) {
            ws.getRow(r).height = 19.6;
        }

        const footerEndRow = footerStartRow + 4;

        // Set explicit A4 print area
        ws.pageSetup.printArea = `A1:D${footerEndRow}`;

        return wb;
    }

    /**
     * Download the official Excel quotation in browser
     */
    async function downloadQuotationExcel(state, batch) {
        const wb = await generateQuotationWorkbook(state, batch);
        const buffer = await wb.xlsx.writeBuffer();
        const blob = new Blob([buffer], {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        });

        const cleanQuoteNo = (state.jobInfo.referenceNumber || state.jobInfo.productCode || 'Quotation')
            .replace(/[^a-zA-Z0-9_-]/g, '_');
        const cleanDate = (state.jobInfo.date || new Date().toISOString().split('T')[0])
            .replace(/[^a-zA-Z0-9_-]/g, '_');
        const fileName = `Quotation_${cleanQuoteNo}_${cleanDate}.xlsx`;

        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = fileName;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    const NspExcelQuotation = {
        GRID_COLUMNS,
        TOTAL_GRID_PIXELS,
        calculateRowHeight,
        formatShapeDimensions,
        formatDisplayDate,
        generateQuotationWorkbook,
        downloadQuotationExcel
    };

    if (typeof module !== 'undefined' && module.exports) {
        module.exports = NspExcelQuotation;
    } else {
        root.NspExcelQuotation = NspExcelQuotation;
    }
})(typeof window !== 'undefined' ? window : this);
