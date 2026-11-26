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
        { key: 'B', width: 15 }, // PRICE (Rs.)
        { key: 'C', width: 15 }, // QTY
        { key: 'D', width: 19 }  // TOTAL (Rs.)
    ];

    const TOTAL_GRID_PIXELS = 685; // Calculated combined pixel width of Cols A through D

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
     * Generate the official ExcelJS Workbook
     */
    async function generateQuotationWorkbook(state, batch) {
        const Excel = (typeof ExcelJS !== 'undefined') ? ExcelJS : root.ExcelJS;
        if (!Excel) {
            throw new Error('ExcelJS library is not available.');
        }

        const branding = (typeof NSP_BRANDING !== 'undefined')
            ? NSP_BRANDING
            : (root.NSP_BRANDING || (typeof require !== 'undefined' ? require('./company-assets.js') : null));

        const wb = new Excel.Workbook();
        wb.creator = 'NSP Engineering Products';
        wb.lastModifiedBy = 'NSP CostCalc';
        wb.created = new Date();
        wb.modified = new Date();

        // -------------------------------------------------------------
        // PRE-CALCULATE DOCUMENT HEIGHT FOR SMART INDUSTRIAL PAGINATION
        // Determines whether to scale cleanly onto a single A4 page or
        // apply intelligent section-aware page breaks so components
        // never split across pages and the footer never hangs alone.
        // -------------------------------------------------------------
        const subjectText = (state.jobInfo.productName ? `Subject: Quotation for ${state.jobInfo.productName}` : '') + (state.jobInfo.description ? ` — ${state.jobInfo.description}` : '');
        const subjectLines = subjectText.length > 70 ? Math.ceil(subjectText.length / 65) : (subjectText ? 1 : 0);
        const subjectRowHeight = subjectLines > 1 ? (14 + subjectLines * 12) : (subjectLines === 1 ? 20 : 0);
        const customerAddressText = state.jobInfo.customerAddress || '';
        const addrRowHeight = customerAddressText.length > 45 ? 26 : 17;
        const headerAndRefHeight = 109.25 + 4 + 22 + 4 + (17 + addrRowHeight + 17 + subjectRowHeight) + 4 + 22; // ~236 pt
        
        let totalComponentsHeight = 0;
        const compHeights = batch.materials.map((mat, idx) => {
            const compName = mat.componentName || `Component ${idx + 1}`;
            const compOps = batch.operations.filter(o =>
                (o.componentName || '').trim().toLowerCase() === compName.trim().toLowerCase()
            );
            const specsHeight = 3 * 15; // 45 pt for 3 compact, consolidated spec rows
            let opsHeight = 0;
            compOps.forEach(op => {
                const isPerPiece = op.scope === 'PER_PIECE';
                let isTwoLines = false;
                if (op.method === 'HOURLY') {
                    const detail = isPerPiece
                        ? `${op.hours} hrs @ Rs. ${round2(op.rate)}/hr/pc`
                        : `Batch: ${op.hours} hrs x Rs. ${round2(op.rate)}/hr`;
                    if ((op.operationName.length + detail.length) > 34) isTwoLines = true;
                }
                opsHeight += (isTwoLines ? 28 : 17);
            });
            const h = 18 + specsHeight + 17 + opsHeight + 18 + 4; // title + specs + raw mat + ops + subtotal + gap
            totalComponentsHeight += h;
            return { compName, compOps, height: h };
        });

        let accHeight = 0;
        if (batch.accessories && batch.accessories.length > 0) {
            let accItemsHeight = 0;
            batch.accessories.forEach(a => {
                accItemsHeight += (((a.description || '').length > 46) ? 28 : 17);
            });
            accHeight = 18 + accItemsHeight + 18 + 4;
        }

        let summaryHeight = 18 + 16 + 16; // mfg cost + margin/markup + pre-discount
        if (batch.commercial && batch.commercial.discountAmount > 0) summaryHeight += 32;
        if (batch.commercial && batch.commercial.gstRate > 0) summaryHeight += 16;
        summaryHeight += 22; // final total
        const footerHeight = 4 + 98.0; // gap + footer banner
        const summaryAndFooterHeight = summaryHeight + footerHeight;

        const estimatedTotalHeight = headerAndRefHeight + totalComponentsHeight + accHeight + summaryAndFooterHeight;
        // Standard demonstration quotation (~830 pt) fits on one single A4 page cleanly with fitToHeight: 1
        // Genuinely long quotations (>880 pt, like the 4-component mould set) paginate across multiple pages
        const isSinglePage = estimatedTotalHeight <= 880;

        const quoteRefNo = state.jobInfo.referenceNumber || 'NSP-QUO-001';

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
        const customerName = state.jobInfo.customerName || 'Customer';
        const customerAddress = state.jobInfo.customerAddress || '';
        const kindAttention = state.jobInfo.kindAttention || '';
        const quoteNo = state.jobInfo.referenceNumber || 'NSP-QUO-001';
        const quoteDate = formatDisplayDate(state.jobInfo.date) || formatDisplayDate(new Date().toISOString().split('T')[0]);
        const hsnCode = state.jobInfo.hsnCode || '';
        const productCode = state.jobInfo.productCode || '';
        const productName = state.jobInfo.productName || '';

        // Row 9: Customer Name / Quotation No.
        ws.mergeCells('A9:B9');
        ws.getCell('A9').value = 'To: ' + customerName;
        ws.getCell('A9').font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
        ws.getCell('A9').alignment = { vertical: 'middle', horizontal: 'left' };

        ws.getCell('C9').value = 'Quotation No.:';
        ws.getCell('C9').font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF334155' } };
        ws.getCell('C9').alignment = { vertical: 'middle', horizontal: 'right' };

        ws.getCell('D9').value = quoteNo;
        ws.getCell('D9').font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF0F172A' } };
        ws.getCell('D9').alignment = { vertical: 'middle', horizontal: 'left' };
        ws.getRow(9).height = 17;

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
        ws.getCell('A11').alignment = { vertical: 'middle', horizontal: 'left' };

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
        ws.getRow(11).height = 17;

        // Row 12: Project / Job Subject Line
        if (productName || state.jobInfo.description) {
            ws.mergeCells('A12:D12');
            const jobTitle = productName 
                ? `Subject: Quotation for ${productName}${state.jobInfo.description ? ' — ' + state.jobInfo.description : ''}`
                : `Subject: ${state.jobInfo.description}`;
            ws.getCell('A12').value = jobTitle;
            ws.getCell('A12').font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF1E293B' } };
            ws.getCell('A12').alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
            ws.getRow(12).height = subjectRowHeight || 20;
        }

        // Apply clean border around the customer/reference header box (Rows 9–12)
        const headerEndRow = (productName || state.jobInfo.description) ? 12 : 11;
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
            { col: 'A', text: 'DESCRIPTION', align: 'left' },
            { col: 'B', text: 'UNIT PRICE (Rs.)', align: 'right' },
            { col: 'C', text: 'QTY', align: 'center' },
            { col: 'D', text: 'TOTAL (Rs.)', align: 'right' }
        ];

        headers.forEach(h => {
            const cell = ws.getCell(`${h.col}${tableHeaderRow}`);
            cell.value = h.text;
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_NAVY } };
            cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
            cell.alignment = { vertical: 'middle', horizontal: h.align, indent: h.col === 'A' ? 1 : 0 };
            cell.border = borderTableHeader;
        });
        curRow++;

        if (!isSinglePage) {
            ws.pageSetup.printTitlesRow = `${tableHeaderRow}:${tableHeaderRow}`;
        }

        let currentPageRemainingHeight = 748 - headerAndRefHeight;

        // -------------------------------------------------------------
        // 5. COMPONENT MANUFACTURING SECTIONS
        // Each component has:
        // - Heading: 10.5pt bold
        // - Consolidated Specifications: 9.5pt regular
        // - Operations: 10pt regular with two-line dynamic wrapping
        // - DEDICATED COMPONENT SUBTOTAL ROW: 10.5pt bold, Subtle Gray Background (#F1F5F9)
        // -------------------------------------------------------------
        batch.materials.forEach((mat, idx) => {
            const itemNum = idx + 1;
            const compName = mat.componentName || `Component ${itemNum}`;
            const compMeta = compHeights[idx] || { height: 140 };

            // Section-aware page break for multi-page documents: keep components intact
            // Also avoid leaving only the summary and footer alone on the final page
            const isLastComp = (idx === batch.materials.length - 1);
            const wouldOrphanSummary = isLastComp && (currentPageRemainingHeight - compMeta.height < summaryAndFooterHeight);

            if (!isSinglePage && idx > 0 && (compMeta.height > currentPageRemainingHeight || wouldOrphanSummary)) {
                if (curRow > 1) {
                    ws.getRow(curRow - 1).addPageBreak();
                }
                currentPageRemainingHeight = 748 - compMeta.height;
            } else {
                currentPageRemainingHeight -= compMeta.height;
            }

            // 5.1 Component Title Row
            ws.getCell(`A${curRow}`).value = `${itemNum}. ${compName}`;
            ws.getCell(`A${curRow}`).font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
            ws.getCell(`A${curRow}`).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
            ws.getCell(`B${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };
            ws.getCell(`C${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };
            ws.getCell(`D${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };
            ws.getCell(`A${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };

            ['A', 'B', 'C', 'D'].forEach(c => {
                ws.getCell(`${c}${curRow}`).border = {
                    top: { style: 'thin', color: { argb: COLOR_BORDER } },
                    bottom: { style: 'thin', color: { argb: COLOR_BORDER } },
                    left: { style: 'thin', color: { argb: COLOR_BORDER } },
                    right: { style: 'thin', color: { argb: COLOR_BORDER } }
                };
            });
            ws.getRow(curRow).height = 18;
            curRow++;

            // 5.2 Technical Specifications Rows (Consolidated 3-Row Layout, 9.5pt regular)
            // Distinguishes Size, Material, Unit/Total Exact Weight, Chargeable Weight, and Rate
            const specs = [];
            specs.push(`Size: ${formatShapeDimensions(mat)}  |  Material: ${mat.materialName || 'Steel'}`);
            if (mat.quantity > 1) {
                specs.push(`Unit Wt: ${round3(mat.calc.unitWeightKg).toFixed(3)} kg/pc  |  Total: ${round3(mat.calc.totalExactWeightKg).toFixed(3)} kg (${mat.quantity} pcs)  |  Chargeable: ${round3(mat.calc.chargeableWeightKg).toFixed(3)} kg`);
            } else {
                specs.push(`Exact Weight: ${round3(mat.calc.totalExactWeightKg).toFixed(3)} kg  |  Chargeable Weight: ${round3(mat.calc.chargeableWeightKg).toFixed(3)} kg`);
            }
            specs.push(`Material Rate: Rs. ${round2(mat.pricePerKg || 0).toFixed(2)}/kg`);

            specs.forEach(spec => {
                const cell = ws.getCell(`A${curRow}`);
                cell.value = `    ${spec}`;
                cell.font = { name: 'Arial', size: 9.5, color: { argb: 'FF475569' } };
                cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };

                ['A', 'B', 'C', 'D'].forEach(c => {
                    ws.getCell(`${c}${curRow}`).border = {
                        left: { style: 'thin', color: { argb: COLOR_BORDER } },
                        right: { style: 'thin', color: { argb: COLOR_BORDER } }
                    };
                });
                ws.getRow(curRow).height = 15;
                curRow++;
            });

            // 5.3 Raw Material Cost Row (Unit Price * Quantity = Total Amount)
            const matQty = mat.quantity || 1;
            const totalMatCost = round2(mat.calc.materialCost);
            const unitMatPrice = round2(totalMatCost / matQty);

            const rawMatDesc = `    Raw Material (${round3(mat.calc.chargeableWeightKg).toFixed(3)} kg @ Rs. ${round2(mat.pricePerKg || 0).toFixed(2)}/kg)`;
            const rawCell = ws.getCell(`A${curRow}`);
            rawCell.value = rawMatDesc;
            rawCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
            rawCell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };

            const rawPriceCell = ws.getCell(`B${curRow}`);
            rawPriceCell.value = unitMatPrice;
            rawPriceCell.numFmt = '#,##0.00';
            rawPriceCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
            rawPriceCell.alignment = { vertical: 'middle', horizontal: 'right' };

            const rawQtyCell = ws.getCell(`C${curRow}`);
            rawQtyCell.value = matQty;
            rawQtyCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
            rawQtyCell.alignment = { vertical: 'middle', horizontal: 'center' };

            const rawTotCell = ws.getCell(`D${curRow}`);
            rawTotCell.value = totalMatCost;
            rawTotCell.numFmt = '#,##0.00';
            rawTotCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
            rawTotCell.alignment = { vertical: 'middle', horizontal: 'right' };

            ['A', 'B', 'C', 'D'].forEach(c => {
                ws.getCell(`${c}${curRow}`).border = {
                    left: { style: 'thin', color: { argb: COLOR_BORDER } },
                    right: { style: 'thin', color: { argb: COLOR_BORDER } }
                };
            });
            ws.getRow(curRow).height = 17;
            curRow++;

            // 5.4 Machining Operations for this component
            const compOps = batch.operations.filter(o =>
                (o.componentName || '').trim().toLowerCase() === compName.trim().toLowerCase()
            );

            compOps.forEach(op => {
                const isPerPiece = op.scope === 'PER_PIECE';
                const opQty = isPerPiece ? (mat.quantity || 1) : 1;
                const totalOpCost = round2(op.calc.cost);
                const unitOpPrice = isPerPiece ? round2(totalOpCost / opQty) : totalOpCost;

                let opDesc = '';
                let isTwoLines = false;
                if (isPerPiece) {
                    if (op.method === 'HOURLY') {
                        const detail = `${op.hours} hrs @ Rs. ${round2(op.rate)}/hr/pc`;
                        if ((op.operationName.length + detail.length) > 34) {
                            opDesc = `    ${op.operationName}\n        (${detail})`;
                            isTwoLines = true;
                        } else {
                            opDesc = `    ${op.operationName} (${detail})`;
                        }
                    } else {
                        opDesc = `    ${op.operationName} (Per piece)`;
                    }
                } else {
                    if (op.method === 'HOURLY') {
                        const detail = `Batch: ${op.hours} hrs x Rs. ${round2(op.rate)}/hr`;
                        if ((op.operationName.length + detail.length) > 34) {
                            opDesc = `    ${op.operationName}\n        ${detail}`;
                            isTwoLines = true;
                        } else {
                            opDesc = `    ${op.operationName} [${detail}]`;
                        }
                    } else {
                        opDesc = `    ${op.operationName} [Batch charge]`;
                    }
                }

                const opCell = ws.getCell(`A${curRow}`);
                opCell.value = opDesc;
                opCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                opCell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };

                const opPriceCell = ws.getCell(`B${curRow}`);
                opPriceCell.value = unitOpPrice;
                opPriceCell.numFmt = '#,##0.00';
                opPriceCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                opPriceCell.alignment = { vertical: 'middle', horizontal: 'right' };

                const opQtyCell = ws.getCell(`C${curRow}`);
                opQtyCell.value = opQty;
                opQtyCell.font = { name: 'Arial', size: 10, color: { argb: isPerPiece ? 'FF1E293B' : 'FF64748B' } };
                opQtyCell.alignment = { vertical: 'middle', horizontal: 'center' };

                const opTotCell = ws.getCell(`D${curRow}`);
                opTotCell.value = totalOpCost;
                opTotCell.numFmt = '#,##0.00';
                opTotCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                opTotCell.alignment = { vertical: 'middle', horizontal: 'right' };

                ['A', 'B', 'C', 'D'].forEach(c => {
                    ws.getCell(`${c}${curRow}`).border = {
                        left: { style: 'thin', color: { argb: COLOR_BORDER } },
                        right: { style: 'thin', color: { argb: COLOR_BORDER } }
                    };
                });
                ws.getRow(curRow).height = isTwoLines ? 28 : 17;
                curRow++;
            });

            // 5.5 DEDICATED COMPONENT SUBTOTAL ROW
            // Never placed on an operation row! Explicit subtotal row with subtle gray background.
            const compSubtotal = batch.componentBreakdowns[mat.componentName]
                ? batch.componentBreakdowns[mat.componentName].subtotal
                : (mat.calc.materialCost + compOps.reduce((sum, o) => sum + o.calc.cost, 0));

            ws.getCell(`A${curRow}`).value = `Subtotal — ${compName}`;
            ws.getCell(`A${curRow}`).font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
            ws.getCell(`A${curRow}`).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };

            const compSubtotalCell = ws.getCell(`D${curRow}`);
            compSubtotalCell.value = round2(compSubtotal);
            compSubtotalCell.numFmt = '#,##0.00';
            compSubtotalCell.font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
            compSubtotalCell.alignment = { vertical: 'middle', horizontal: 'right' };

            ['A', 'B', 'C', 'D'].forEach(c => {
                const cell = ws.getCell(`${c}${curRow}`);
                cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_SUBTOTAL_BG } };
                cell.border = borderSubtotal;
            });
            ws.getRow(curRow).height = 18;
            curRow++;

            // Small gap between components
            ws.getRow(curRow).height = 4;
            curRow++;
        });

        // -------------------------------------------------------------
        // 6. ACCESSORIES & BOUGHT-OUT ITEMS (Integrated 4-Column Table)
        // -------------------------------------------------------------
        if (batch.accessories && batch.accessories.length > 0) {
            // Section-aware page break for multi-page documents: keep accessories intact
            if (!isSinglePage && accHeight > currentPageRemainingHeight) {
                if (curRow > 1) {
                    ws.getRow(curRow - 1).addPageBreak();
                }
                currentPageRemainingHeight = 748 - accHeight;
            } else {
                currentPageRemainingHeight -= accHeight;
            }

            // Section divider
            ws.getCell(`A${curRow}`).value = 'ACCESSORIES & BOUGHT-OUT ITEMS';
            ws.getCell(`A${curRow}`).font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
            ws.getCell(`A${curRow}`).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
            ws.getCell(`A${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };
            ws.getCell(`B${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };
            ws.getCell(`C${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };
            ws.getCell(`D${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR_BOX_BG } };

            ['A', 'B', 'C', 'D'].forEach(c => {
                ws.getCell(`${c}${curRow}`).border = borderThin;
            });
            ws.getRow(curRow).height = 18;
            curRow++;

            batch.accessories.forEach(acc => {
                const isFixed = !!acc.isFixedAmount;
                const accQty = isFixed ? 1 : (acc.quantity || 1);
                const totalAccCost = round2(acc.calc.amount);
                const unitAccPrice = isFixed ? totalAccCost : round2(acc.unitPrice || 0);
                const accDesc = isFixed ? `    ${acc.description} [Lump sum]` : `    ${acc.description}`;
                const isLongAcc = accDesc.length > 46;

                const accCell = ws.getCell(`A${curRow}`);
                accCell.value = accDesc;
                accCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                accCell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };

                const accRate = ws.getCell(`B${curRow}`);
                accRate.value = unitAccPrice;
                accRate.numFmt = '#,##0.00';
                accRate.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                accRate.alignment = { vertical: 'middle', horizontal: 'right' };

                const accQtyCell = ws.getCell(`C${curRow}`);
                accQtyCell.value = accQty;
                accQtyCell.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                accQtyCell.alignment = { vertical: 'middle', horizontal: 'center' };

                const accTotal = ws.getCell(`D${curRow}`);
                accTotal.value = totalAccCost;
                accTotal.numFmt = '#,##0.00';
                accTotal.font = { name: 'Arial', size: 10, color: { argb: 'FF1E293B' } };
                accTotal.alignment = { vertical: 'middle', horizontal: 'right' };

                ['A', 'B', 'C', 'D'].forEach(c => {
                    ws.getCell(`${c}${curRow}`).border = {
                        left: { style: 'thin', color: { argb: COLOR_BORDER } },
                        right: { style: 'thin', color: { argb: COLOR_BORDER } }
                    };
                });
                ws.getRow(curRow).height = isLongAcc ? 28 : 17;
                curRow++;
            });

            // Accessories Subtotal Row
            ws.getCell(`A${curRow}`).value = 'Subtotal — Accessories & Bought-outs';
            ws.getCell(`A${curRow}`).font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
            ws.getCell(`A${curRow}`).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };

            const accSubtotalCell = ws.getCell(`D${curRow}`);
            accSubtotalCell.value = round2(batch.totalAccessoriesCost);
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

            // Small gap
            ws.getRow(curRow).height = 4;
            curRow++;
        }

        // -------------------------------------------------------------
        // 7. COMMERCIAL SUMMARY SECTION
        // Integrated directly into columns A to D.
        // Columns A through C merged for descriptive labels (right-aligned).
        // Column D holds all numeric monetary values (right-aligned, formatted #,##0.00).
        // Reconciles with the authoritative calculation engine.
        // -------------------------------------------------------------
        if (!isSinglePage && summaryAndFooterHeight > currentPageRemainingHeight) {
            if (curRow > 1) {
                ws.getRow(curRow - 1).addPageBreak();
            }
            currentPageRemainingHeight = 748 - summaryAndFooterHeight;
        }

        // 7.1 Total Manufacturing Cost Subtotal
        ws.mergeCells(`A${curRow}:C${curRow}`);
        const mfgLabel = ws.getCell(`A${curRow}`);
        mfgLabel.value = 'Total Manufacturing Cost:';
        mfgLabel.font = { name: 'Arial', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
        mfgLabel.alignment = { vertical: 'middle', horizontal: 'right' };

        const mfgVal = ws.getCell(`D${curRow}`);
        mfgVal.value = round2(batch.totalManufacturingCost);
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
        const isMargin = batch.commercial.pricingMethod === 'MARGIN';
        const pricingName = isMargin ? 'Profit Margin' : 'Cost Markup';
        ws.mergeCells(`A${curRow}:C${curRow}`);
        const marginLabel = ws.getCell(`A${curRow}`);
        marginLabel.value = `${pricingName} (${batch.commercial.percentage}%):`;
        marginLabel.font = { name: 'Arial', size: 9.5, color: { argb: 'FF334155' } };
        marginLabel.alignment = { vertical: 'middle', horizontal: 'right' };

        const marginVal = ws.getCell(`D${curRow}`);
        marginVal.value = round2(batch.commercial.profitAmount);
        marginVal.numFmt = '#,##0.00';
        marginVal.font = { name: 'Arial', size: 9.5, color: { argb: 'FF334155' } };
        marginVal.alignment = { vertical: 'middle', horizontal: 'right' };
        ws.getRow(curRow).height = 16;
        curRow++;

        // 7.3 Selling Price Before Discount
        ws.mergeCells(`A${curRow}:C${curRow}`);
        const preDiscLabel = ws.getCell(`A${curRow}`);
        preDiscLabel.value = 'Selling Price (Pre-Discount):';
        preDiscLabel.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
        preDiscLabel.alignment = { vertical: 'middle', horizontal: 'right' };

        const preDiscVal = ws.getCell(`D${curRow}`);
        preDiscVal.value = round2(batch.commercial.sellingPriceBeforeDiscount);
        preDiscVal.numFmt = '#,##0.00';
        preDiscVal.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
        preDiscVal.alignment = { vertical: 'middle', horizontal: 'right' };
        ws.getRow(curRow).height = 16;
        curRow++;

        // 7.4 Discount (if any)
        if (batch.commercial.discountAmount > 0) {
            ws.mergeCells(`A${curRow}:C${curRow}`);
            const discLabel = ws.getCell(`A${curRow}`);
            const discDesc = batch.commercial.discountType === 'PERCENT'
                ? `Discount (${batch.commercial.discountValue}%):`
                : 'Discount (Flat):';
            discLabel.value = discDesc;
            discLabel.font = { name: 'Arial', size: 9.5, color: { argb: 'FFB91C1C' } };
            discLabel.alignment = { vertical: 'middle', horizontal: 'right' };

            const discVal = ws.getCell(`D${curRow}`);
            discVal.value = -round2(batch.commercial.discountAmount);
            discVal.numFmt = '#,##0.00';
            discVal.font = { name: 'Arial', size: 9.5, color: { argb: 'FFB91C1C' } };
            discVal.alignment = { vertical: 'middle', horizontal: 'right' };
            ws.getRow(curRow).height = 16;
            curRow++;

            // Subtotal After Discount
            ws.mergeCells(`A${curRow}:C${curRow}`);
            const afterDiscLabel = ws.getCell(`A${curRow}`);
            afterDiscLabel.value = 'Subtotal After Discount:';
            afterDiscLabel.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
            afterDiscLabel.alignment = { vertical: 'middle', horizontal: 'right' };

            const afterDiscVal = ws.getCell(`D${curRow}`);
            afterDiscVal.value = round2(batch.commercial.sellingPriceAfterDiscount);
            afterDiscVal.numFmt = '#,##0.00';
            afterDiscVal.font = { name: 'Arial', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
            afterDiscVal.alignment = { vertical: 'middle', horizontal: 'right' };
            ws.getRow(curRow).height = 16;
            curRow++;
        }

        // 7.5 GST Tax Explicit Display
        if (batch.commercial.gstRate > 0) {
            ws.mergeCells(`A${curRow}:C${curRow}`);
            const gstLabel = ws.getCell(`A${curRow}`);
            gstLabel.value = `GST Tax (${batch.commercial.gstRate}%):`;
            gstLabel.font = { name: 'Arial', size: 9.5, color: { argb: 'FF334155' } };
            gstLabel.alignment = { vertical: 'middle', horizontal: 'right' };

            const gstVal = ws.getCell(`D${curRow}`);
            gstVal.value = round2(batch.commercial.gstAmount);
            gstVal.numFmt = '#,##0.00';
            gstVal.font = { name: 'Arial', size: 9.5, color: { argb: 'FF334155' } };
            gstVal.alignment = { vertical: 'middle', horizontal: 'right' };
            ws.getRow(curRow).height = 16;
            curRow++;
        }

        // 7.6 FINAL QUOTE TOTAL
        // Bold, Green background (#D9EAD3), Framed medium border
        ws.mergeCells(`A${curRow}:C${curRow}`);
        const totalLabel = ws.getCell(`A${curRow}`);
        totalLabel.value = 'FINAL QUOTE TOTAL (INR):';
        totalLabel.font = { name: 'Arial', size: 12, bold: true, color: { argb: 'FF142E60' } };
        totalLabel.alignment = { vertical: 'middle', horizontal: 'right' };

        const totalVal = ws.getCell(`D${curRow}`);
        totalVal.value = round2(batch.commercial.finalAmount);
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
