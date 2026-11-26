/**
 * NSP CostCalc - Application Controller & Spreadsheet UI Engine
 * NSP Engineering Products
 *
 * Handles DOM events, spreadsheet interactions, real-time recalculation,
 * keyboard navigation, Excel export (SheetJS), JSON save/load, and print layout.
 */

(function () {
    'use strict';

    // Ensure NSPCostCalcCore is loaded
    const Core = window.NSPCostCalcCore;
    if (!Core) {
        console.error('Core calculation engine not found!');
        return;
    }

    // Application State
    const state = {
        jobInfo: {
            productName: '',
            productCode: '',
            customerName: '',
            customerAddress: '',
            kindAttention: '',
            referenceNumber: '',
            date: new Date().toISOString().split('T')[0],
            hsnCode: '',
            description: ''
        },
        materials: [],
        operations: [],
        accessories: [],
        pricing: {
            pricingMethod: 'MARGIN', // 'MARGIN' or 'MARKUP'
            marginOrMarkupPercentage: 18,
            discountType: 'AMOUNT', // 'AMOUNT' or 'PERCENT'
            discountValue: 0,
            gstRate: 0
        },
        autoSaveEnabled: true
    };

    let rowIdCounter = 1;
    function nextId(prefix = 'id') {
        return `${prefix}_${Date.now()}_${rowIdCounter++}`;
    }

    // DOM Elements
    const elements = {
        // Job Info
        jobProductName: document.getElementById('jobProductName'),
        jobProductCode: document.getElementById('jobProductCode'),
        jobCustomerName: document.getElementById('jobCustomerName'),
        jobCustomerAddress: document.getElementById('jobCustomerAddress'),
        jobKindAttention: document.getElementById('jobKindAttention'),
        jobReferenceNumber: document.getElementById('jobReferenceNumber'),
        jobDate: document.getElementById('jobDate'),
        jobHsnCode: document.getElementById('jobHsnCode'),
        jobDescription: document.getElementById('jobDescription'),

        // Tables
        materialsTableBody: document.getElementById('materialsTableBody'),
        materialResultsBody: document.getElementById('materialResultsBody'),
        operationsTableBody: document.getElementById('operationsTableBody'),
        accessoriesTableBody: document.getElementById('accessoriesTableBody'),

        // Material Table Grand Totals
        matResultsTotalExactWeight: document.getElementById('matResultsTotalExactWeight'),
        matResultsTotalChargeableWeight: document.getElementById('matResultsTotalChargeableWeight'),
        matResultsTotalCost: document.getElementById('matResultsTotalCost'),

        // Operations Grand Subtotal & Breakdown
        operationsGrandSubtotal: document.getElementById('operationsGrandSubtotal'),
        componentSubtotalsContainer: document.getElementById('componentSubtotalsContainer'),

        // Accessories Subtotal
        accessoriesSubtotal: document.getElementById('accessoriesSubtotal'),

        // Final Summary Elements
        summaryMaterialWeight: document.getElementById('summaryMaterialWeight'),
        summaryChargeableWeight: document.getElementById('summaryChargeableWeight'),
        summaryMaterialCost: document.getElementById('summaryMaterialCost'),
        summaryMachiningCost: document.getElementById('summaryMachiningCost'),
        summaryAccessoriesCost: document.getElementById('summaryAccessoriesCost'),
        summaryTotalManufacturingCost: document.getElementById('summaryTotalManufacturingCost'),
        summaryProfitAmount: document.getElementById('summaryProfitAmount'),
        summarySellingPriceBeforeDiscount: document.getElementById('summarySellingPriceBeforeDiscount'),
        summaryDiscountAmount: document.getElementById('summaryDiscountAmount'),
        summarySellingPriceAfterDiscount: document.getElementById('summarySellingPriceAfterDiscount'),
        summaryGstAmount: document.getElementById('summaryGstAmount'),
        summaryFinalAmount: document.getElementById('summaryFinalAmount'),
        summaryWarningNotice: document.getElementById('summaryWarningNotice'),

        // Commercial Form Inputs
        pricingMethodMargin: document.getElementById('pricingMethodMargin'),
        pricingMethodMarkup: document.getElementById('pricingMethodMarkup'),
        pricingPercentage: document.getElementById('pricingPercentage'),
        pricingPercentageLabel: document.getElementById('pricingPercentageLabel'),
        pricingMethodTooltip: document.getElementById('pricingMethodTooltip'),
        discountType: document.getElementById('discountType'),
        discountValue: document.getElementById('discountValue'),
        gstRateInput: document.getElementById('gstRateInput'),

        // Sticky Footer
        stickyTotalWeight: document.getElementById('stickyTotalWeight'),
        stickyManufacturingCost: document.getElementById('stickyManufacturingCost'),
        stickyFinalAmount: document.getElementById('stickyFinalAmount'),

        // Banners & Notifications
        validationBanner: document.getElementById('validationBanner'),
        validationBannerText: document.getElementById('validationBannerText'),
        autoSaveStatus: document.getElementById('autoSaveStatus'),
        draftRecoveryBanner: document.getElementById('draftRecoveryBanner'),
        btnRestoreDraft: document.getElementById('btnRestoreDraft'),
        btnDismissDraft: document.getElementById('btnDismissDraft'),

        // Action Buttons
        btnLoadDemoSample: document.getElementById('btnLoadDemoSample'),
        btnTogglePrintPreview: document.getElementById('btnTogglePrintPreview'),
        btnClosePrintPreview: document.getElementById('btnClosePrintPreview'),
        printPreviewBar: document.getElementById('printPreviewBar'),
        btnExportExcel: document.getElementById('btnExportExcel'),
        btnPrintCalculation: document.getElementById('btnPrintCalculation'),
        btnExportJson: document.getElementById('btnExportJson'),
        btnImportJson: document.getElementById('btnImportJson'),
        jsonFileInput: document.getElementById('jsonFileInput'),
        btnClearAll: document.getElementById('btnClearAll'),
        btnAddMaterialRow: document.getElementById('btnAddMaterialRow'),
        btnDuplicateComponentPrompt: document.getElementById('btnDuplicateComponentPrompt'),
        btnCalculateAll: document.getElementById('btnCalculateAll'),
        btnAddOperationRow: document.getElementById('btnAddOperationRow'),
        btnAddAccessoryRow: document.getElementById('btnAddAccessoryRow')
    };

    /**
     * Format currency in Indian Rupees ₹
     */
    function formatCurrency(num) {
        if (num === null || num === undefined || isNaN(num)) return '₹0.00';
        return '₹' + Number(num).toLocaleString('en-IN', {
            minimumFractionDigits: 2,
            maximumFractionDigits: 2
        });
    }

    /**
     * Format weight in kg (3 decimals)
     */
    function formatWeight(num) {
        if (num === null || num === undefined || isNaN(num)) return '0.000 kg';
        return Number(num).toFixed(3) + ' kg';
    }

    /**
     * Build HTML inputs for a specific shape's dimensions
     */
    function renderDimensionInputs(shape, dims, rowId) {
        const shapeDef = Core.SHAPE_DEFINITIONS[shape] || Core.SHAPE_DEFINITIONS['Flat Plate'];
        dims = dims || {};
        return shapeDef.fields.map(f => {
            const val = dims[f.key] !== undefined && dims[f.key] !== null ? dims[f.key] : '';
            return `
                <div class="dim-item" title="${f.label}">
                    <label>${f.label.split(' ')[0]}:</label>
                    <input type="number" step="any" min="0.001" 
                           class="form-control form-control-mono dim-field" 
                           data-dim-key="${f.key}" 
                           data-row-id="${rowId}" 
                           value="${val}" 
                           placeholder="${f.unit}">
                    <span class="dim-unit">${f.unit}</span>
                </div>
            `;
        }).join('');
    }

    /**
     * Helper to get list of distinct component names currently defined in materials
     */
    function getComponentNames() {
        const names = [];
        state.materials.forEach(m => {
            const name = (m.componentName || '').trim();
            if (name && !names.includes(name)) {
                names.push(name);
            }
        });
        return names;
    }

    /**
     * Render the Material Input Table
     */
    function renderMaterialsTable() {
        elements.materialsTableBody.innerHTML = '';

        state.materials.forEach((row, idx) => {
            const tr = document.createElement('tr');
            tr.dataset.rowId = row.id;
            tr.id = `mat_tr_${row.id}`;

            const shape = row.shape || 'Flat Plate';
            const isCustomMat = row.materialName === 'Custom Material' || !Core.DEFAULT_MATERIALS.some(m => m.name === row.materialName);
            const currentDensity = row.densityKgM3 !== undefined && row.densityKgM3 !== null ? row.densityKgM3 : 7850;

            tr.innerHTML = `
                <!-- 1. S.No & Row Controls inside S.No cell -->
                <td class="sno-cell">
                    <div class="sno-wrapper">
                        <span>${idx + 1}</span>
                        <div class="btn-group-actions no-print">
                            <button type="button" class="btn btn-secondary btn-icon btn-sm btn-dup-mat" data-row-id="${row.id}" title="Duplicate this material row">
                                <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path></svg>
                            </button>
                            <button type="button" class="btn btn-danger btn-icon btn-sm btn-del-mat" data-row-id="${row.id}" title="Delete this row">
                                <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="3 6 5 6 21 6"></polyline><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path></svg>
                            </button>
                        </div>
                    </div>
                </td>

                <!-- 2. Material Type & Density (includes optional Component Name inside cell) -->
                <td>
                    <div class="mat-cell-stack">
                        <input type="text" class="form-control comp-name-input" 
                               data-row-id="${row.id}" 
                               placeholder="Component Name (e.g. Base Plate)" 
                               value="${escapeHtml(row.componentName || '')}">
                        
                        <div class="d-flex gap-1">
                            <select class="form-select mat-select" data-row-id="${row.id}">
                                ${Core.DEFAULT_MATERIALS.map(m => `
                                    <option value="${m.name}" data-density="${m.density}" ${m.name === row.materialName ? 'selected' : ''}>
                                        ${m.name} (${m.density} kg/m³)
                                    </option>
                                `).join('')}
                                <option value="Custom Material" ${isCustomMat ? 'selected' : ''}>+ Custom Material...</option>
                            </select>
                        </div>

                        <div class="custom-mat-name-wrap ${isCustomMat ? '' : 'd-none'}">
                            <input type="text" class="form-control form-control-sm custom-mat-name" 
                                   data-row-id="${row.id}" 
                                   placeholder="Custom Material Name" 
                                   value="${escapeHtml(isCustomMat ? (row.materialName === 'Custom Material' ? '' : row.materialName) : '')}">
                        </div>

                        <div class="density-badge-row">
                            <span>Density (ρ):</span>
                            <input type="number" step="any" min="1" 
                                   class="form-control density-input" 
                                   data-row-id="${row.id}" 
                                   value="${currentDensity}" 
                                   title="Editable density in kg/m³">
                            <span>kg/m³</span>
                        </div>

                        <!-- Chargeable Weight Policy Selection -->
                        <div class="weight-policy-stack">
                            <div class="weight-policy-row">
                                <span class="dim-unit">Weight Policy:</span>
                                <select class="form-select form-select-sm weight-policy-select" data-row-id="${row.id}" style="font-size: 10px; padding: 1px 4px;">
                                    <option value="exact" ${row.weightPolicy === 'exact' ? 'selected' : ''}>Exact Calculated</option>
                                    <option value="nearest_kg" ${row.weightPolicy === 'nearest_kg' ? 'selected' : ''}>Round to Nearest kg</option>
                                    <option value="round_up_kg" ${row.weightPolicy === 'round_up_kg' ? 'selected' : ''}>Round Up to Next kg</option>
                                    <option value="manual" ${row.weightPolicy === 'manual' ? 'selected' : ''}>Manual Chargeable Weight</option>
                                </select>
                            </div>
                            <div class="manual-weight-wrap ${row.weightPolicy === 'manual' ? '' : 'd-none'}">
                                <input type="number" step="any" min="0.001" 
                                       class="form-control form-control-sm form-control-mono manual-weight-input" 
                                       data-row-id="${row.id}" 
                                       placeholder="Manual kg" 
                                       value="${row.manualChargeableWeight !== undefined && row.manualChargeableWeight !== null ? row.manualChargeableWeight : ''}">
                            </div>
                        </div>
                    </div>
                </td>

                <!-- 3. Material Shape -->
                <td style="min-width: 160px;">
                    <select class="form-select shape-select" data-row-id="${row.id}">
                        ${Object.keys(Core.SHAPE_DEFINITIONS).map(s => `
                            <option value="${s}" ${s === shape ? 'selected' : ''}>${s}</option>
                        `).join('')}
                    </select>
                </td>

                <!-- 4. Profile Dimensions (Dynamically rendered based on shape) -->
                <td>
                    <div class="dim-inputs-grid" id="dim_container_${row.id}">
                        ${renderDimensionInputs(shape, row.dimensions, row.id)}
                    </div>
                </td>

                <!-- 5. Quantity -->
                <td class="col-qty">
                    <input type="number" min="1" step="1" 
                           class="form-control form-control-mono text-center qty-input" 
                           data-row-id="${row.id}" 
                           value="${row.quantity !== undefined && row.quantity !== null ? row.quantity : 1}">
                </td>

                <!-- 6. Price per kg (Manual input, no assumed prices) -->
                <td class="col-price">
                    <input type="number" step="any" min="0" 
                           class="form-control form-control-mono text-end price-input" 
                           data-row-id="${row.id}" 
                           placeholder="₹ / kg" 
                           value="${row.pricePerKg !== undefined && row.pricePerKg !== null ? row.pricePerKg : ''}">
                </td>
            `;

            elements.materialsTableBody.appendChild(tr);
        });

        bindMaterialEvents();
    }

    /**
     * Render the Manufacturing Operations Table
     */
    function renderOperationsTable() {
        elements.operationsTableBody.innerHTML = '';
        const compNames = getComponentNames();

        state.operations.forEach((op, idx) => {
            const tr = document.createElement('tr');
            tr.dataset.opId = op.id;
            tr.id = `op_tr_${op.id}`;

            const isHourly = op.method === 'HOURLY';
            const isCustomOp = !Core.COMMON_OPERATIONS.includes(op.operationName) && op.operationName !== 'Custom Operation';

            tr.innerHTML = `
                <!-- 1. S.No -->
                <td class="sno-cell">
                    <div class="sno-wrapper">
                        <span>${idx + 1}</span>
                        <div class="btn-group-actions no-print">
                            <button type="button" class="btn btn-secondary btn-icon btn-sm btn-dup-op" data-op-id="${op.id}" title="Duplicate operation">
                                <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path></svg>
                            </button>
                            <button type="button" class="btn btn-danger btn-icon btn-sm btn-del-op" data-op-id="${op.id}" title="Delete operation">
                                <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="3 6 5 6 21 6"></polyline><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path></svg>
                            </button>
                        </div>
                    </div>
                </td>

                <!-- 2. Component Selection -->
                <td style="min-width: 140px;">
                    <select class="form-select op-comp-select" data-op-id="${op.id}">
                        <option value="">-- General / Batch --</option>
                        ${compNames.map(name => `
                            <option value="${name}" ${name === op.componentName ? 'selected' : ''}>${name}</option>
                        `).join('')}
                    </select>
                </td>

                <!-- 3. Operation -->
                <td style="min-width: 160px;">
                    <select class="form-select op-name-select" data-op-id="${op.id}">
                        ${Core.COMMON_OPERATIONS.map(o => `
                            <option value="${o}" ${o === op.operationName ? 'selected' : ''}>${o}</option>
                        `).join('')}
                        <option value="Custom Operation" ${isCustomOp ? 'selected' : ''}>+ Custom Operation...</option>
                    </select>
                    <div class="custom-op-name-wrap ${isCustomOp ? '' : 'd-none'} mt-1">
                        <input type="text" class="form-control form-control-sm custom-op-name-input" 
                               data-op-id="${op.id}" 
                               placeholder="Operation Name" 
                               value="${escapeHtml(isCustomOp ? op.operationName : '')}">
                    </div>
                </td>

                <!-- 4. Method & Scope -->
                <td style="width: 160px;">
                    <div class="d-flex flex-column gap-1">
                        <select class="form-select op-method-select" data-op-id="${op.id}">
                            <option value="FIXED" ${op.method === 'FIXED' ? 'selected' : ''}>FIXED (Flat Charge)</option>
                            <option value="HOURLY" ${op.method === 'HOURLY' ? 'selected' : ''}>HOURLY (Hours × Rate)</option>
                        </select>
                        <select class="form-select form-select-sm op-scope-select" data-op-id="${op.id}" style="font-size: 10px;">
                            <option value="BATCH" ${op.scope === 'BATCH' ? 'selected' : ''}>Complete Batch (1x)</option>
                            <option value="PER_PIECE" ${op.scope === 'PER_PIECE' ? 'selected' : ''}>Per Piece (Linked Qty)</option>
                        </select>
                    </div>
                </td>

                <!-- 5. Hours -->
                <td style="width: 85px;">
                    <input type="number" step="any" min="0.01" 
                           class="form-control form-control-mono text-center op-hours-input ${isHourly ? '' : 'd-none'}" 
                           data-op-id="${op.id}" 
                           placeholder="Hrs" 
                           value="${op.hours !== undefined && op.hours !== null ? op.hours : ''}">
                    <span class="dim-unit text-center d-block ${isHourly ? 'd-none' : ''}">N/A</span>
                </td>

                <!-- 6. Rate -->
                <td style="width: 110px;">
                    <input type="number" step="any" min="0" 
                           class="form-control form-control-mono text-end op-rate-input" 
                           data-op-id="${op.id}" 
                           placeholder="${isHourly ? '₹ / hr' : '₹ fixed'}" 
                           value="${op.rate !== undefined && op.rate !== null ? op.rate : ''}">
                </td>

                <!-- 7. Total Cost -->
                <td class="num-cell op-cost-cell fw-bold" id="op_cost_${op.id}">
                    ₹0.00
                </td>
            `;

            elements.operationsTableBody.appendChild(tr);
        });

        bindOperationEvents();
    }

    /**
     * Render the Accessories and Additional Expenses Table
     */
    function renderAccessoriesTable() {
        elements.accessoriesTableBody.innerHTML = '';

        state.accessories.forEach((acc, idx) => {
            const tr = document.createElement('tr');
            tr.dataset.accId = acc.id;
            tr.id = `acc_tr_${acc.id}`;

            const isFixed = !!acc.isFixedAmount;

            tr.innerHTML = `
                <!-- Description -->
                <td>
                    <div class="d-flex align-items-center gap-2">
                        <button type="button" class="btn btn-danger btn-icon btn-sm btn-del-acc no-print" data-acc-id="${acc.id}" title="Delete expense">
                            <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="3 6 5 6 21 6"></polyline><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path></svg>
                        </button>
                        <input type="text" class="form-control acc-desc-input" 
                               data-acc-id="${acc.id}" 
                               placeholder="Description (e.g. Fasteners, Surface Coating)" 
                               value="${escapeHtml(acc.description || '')}">
                    </div>
                </td>

                <!-- Quantity & Fixed Mode Toggle -->
                <td style="width: 140px;">
                    <div class="d-flex align-items-center gap-1">
                        <input type="number" min="1" step="1" 
                               class="form-control form-control-mono text-center acc-qty-input ${isFixed ? 'd-none' : ''}" 
                               data-acc-id="${acc.id}" 
                               value="${acc.quantity !== undefined && acc.quantity !== null ? acc.quantity : 1}">
                        <label class="radio-inline text-muted" style="font-size: 10px; margin: 0; white-space: nowrap;">
                            <input type="checkbox" class="acc-fixed-check" data-acc-id="${acc.id}" ${isFixed ? 'checked' : ''}> Fixed
                        </label>
                    </div>
                </td>

                <!-- Unit Price / Fixed Amount -->
                <td style="width: 130px;">
                    <input type="number" step="any" min="0" 
                           class="form-control form-control-mono text-end acc-price-input" 
                           data-acc-id="${acc.id}" 
                           placeholder="${isFixed ? '₹ total' : '₹ / unit'}" 
                           value="${isFixed ? (acc.totalAmount !== undefined && acc.totalAmount !== null ? acc.totalAmount : (acc.unitPrice || '')) : (acc.unitPrice !== undefined && acc.unitPrice !== null ? acc.unitPrice : '')}">
                </td>

                <!-- Total Amount -->
                <td class="num-cell acc-total-cell fw-bold" id="acc_total_${acc.id}">
                    ₹0.00
                </td>
            `;

            elements.accessoriesTableBody.appendChild(tr);
        });

        bindAccessoryEvents();
    }

    /**
     * Escape HTML string helper
     */
    function escapeHtml(str) {
        if (!str) return '';
        return String(str)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#39;');
    }

    /**
     * Read UI inputs back into state objects
     */
    function syncStateFromInputs() {
        state.jobInfo.productName = elements.jobProductName.value;
        state.jobInfo.productCode = elements.jobProductCode.value;
        state.jobInfo.customerName = elements.jobCustomerName.value;
        state.jobInfo.customerAddress = elements.jobCustomerAddress ? elements.jobCustomerAddress.value : '';
        state.jobInfo.kindAttention = elements.jobKindAttention ? elements.jobKindAttention.value : '';
        state.jobInfo.referenceNumber = elements.jobReferenceNumber.value;
        state.jobInfo.date = elements.jobDate.value;
        state.jobInfo.hsnCode = elements.jobHsnCode ? elements.jobHsnCode.value : '';
        state.jobInfo.description = elements.jobDescription.value;

        state.pricing.pricingMethod = elements.pricingMethodMargin.checked ? 'MARGIN' : 'MARKUP';
        state.pricing.marginOrMarkupPercentage = parseFloat(elements.pricingPercentage.value) || 0;
        state.pricing.discountType = elements.discountType.value;
        state.pricing.discountValue = parseFloat(elements.discountValue.value) || 0;
        state.pricing.gstRate = parseFloat(elements.gstRateInput.value) || 0;
    }

    /**
     * Recalculate everything and update all results, subtotals, and totals
     */
    function recalculate() {
        syncStateFromInputs();

        // Run calculation engine
        const calcData = {
            materials: state.materials,
            operations: state.operations,
            accessories: state.accessories,
            pricing: state.pricing
        };

        const batchResult = Core.calculateEntireBatch(calcData);

        // Update validation banner
        if (batchResult.hasInvalidRows) {
            elements.validationBanner.className = 'notification-banner danger';
            elements.validationBanner.style.display = 'flex';
            elements.validationBannerText.innerHTML = `<strong>Attention Required:</strong> ${batchResult.invalidReasons.length} issue(s) detected: ${escapeHtml(batchResult.invalidReasons.join(' | '))}`;
        } else {
            elements.validationBanner.className = 'notification-banner success';
            elements.validationBanner.style.display = 'none';
        }

        // Summary warning if incomplete rows exist
        const hasValidMaterials = batchResult.materials.some(m => m.calc && m.calc.isValid);
        const hasCalculationErrors = batchResult.hasInvalidRows || batchResult.hasIncompleteRows || !hasValidMaterials;

        if (elements.summaryWarningNotice) {
            if (hasCalculationErrors && (batchResult.hasInvalidRows || batchResult.materials.some(m => !m.calc.isBlank))) {
                elements.summaryWarningNotice.classList.remove('d-none');
            } else {
                elements.summaryWarningNotice.classList.add('d-none');
            }
        }

        // Export & Print Guards: Disable final Excel, Print, and Print Preview when rows are incomplete or invalid
        // JSON Export ALWAYS remains enabled so employees can save unfinished drafts
        if (elements.btnExportExcel) {
            elements.btnExportExcel.disabled = hasCalculationErrors;
            elements.btnExportExcel.title = hasCalculationErrors
                ? "Complete all required calculation rows to enable Excel export"
                : "Export calculation to Excel (.xlsx)";
        }

        if (elements.btnPrintCalculation) {
            elements.btnPrintCalculation.disabled = hasCalculationErrors;
            elements.btnPrintCalculation.title = hasCalculationErrors
                ? "Complete all required calculation rows to enable printing or PDF saving"
                : "Print quotation or save as PDF";
        }

        if (elements.btnTogglePrintPreview) {
            elements.btnTogglePrintPreview.disabled = hasCalculationErrors;
            elements.btnTogglePrintPreview.title = hasCalculationErrors
                ? "Complete all required calculation rows to enable on-screen print preview"
                : "Toggle on-screen A4 print preview";

            if (hasCalculationErrors && document.body.classList.contains('emulate-print')) {
                document.body.classList.remove('emulate-print');
                if (elements.printPreviewBar) elements.printPreviewBar.classList.add('d-none');
            }
        }

        if (elements.btnExportJson) {
            elements.btnExportJson.disabled = false;
            elements.btnExportJson.title = "Download calculation draft as JSON (allowed anytime for unfinished work)";
        }

        // 1. Update Material Results Table
        renderMaterialResultsTable(batchResult.materials);

        elements.matResultsTotalExactWeight.textContent = formatWeight(batchResult.totalExactWeightKg);
        elements.matResultsTotalChargeableWeight.textContent = formatWeight(batchResult.totalChargeableWeightKg);
        elements.matResultsTotalCost.textContent = formatCurrency(batchResult.totalMaterialCost);

        // 2. Update Operation row costs and subtotals
        batchResult.operations.forEach(op => {
            const costCell = document.getElementById(`op_cost_${op.id}`);
            if (costCell) {
                costCell.textContent = formatCurrency(op.calc.cost);
                if (!op.calc.isValid && !op.calc.isBlank) {
                    costCell.classList.add('text-danger');
                } else {
                    costCell.classList.remove('text-danger');
                }
            }
        });

        elements.operationsGrandSubtotal.textContent = formatCurrency(batchResult.totalMachiningCost);

        // Update Component Subtotals Breakdown Pills
        elements.componentSubtotalsContainer.innerHTML = '';
        const compKeys = Object.keys(batchResult.componentBreakdowns);
        if (compKeys.length > 0) {
            compKeys.forEach(compName => {
                const c = batchResult.componentBreakdowns[compName];
                const pill = document.createElement('div');
                pill.className = 'comp-pill';
                pill.innerHTML = `
                    <span>${escapeHtml(c.componentName)}:</span>
                    <span>Mat: ${formatCurrency(c.materialCost)}</span> | 
                    <span>Ops: ${formatCurrency(c.machiningCost)}</span> | 
                    <strong>Total: ${formatCurrency(c.subtotal)}</strong>
                `;
                elements.componentSubtotalsContainer.appendChild(pill);
            });
        }

        // 3. Update Accessories row totals and subtotal
        batchResult.accessories.forEach(acc => {
            const totalCell = document.getElementById(`acc_total_${acc.id}`);
            if (totalCell) {
                totalCell.textContent = formatCurrency(acc.calc.amount);
            }
        });
        elements.accessoriesSubtotal.textContent = formatCurrency(batchResult.totalAccessoriesCost);

        // 4. Update Final Commercial Summary
        const com = batchResult.commercial;
        elements.summaryMaterialWeight.textContent = formatWeight(batchResult.totalExactWeightKg);
        elements.summaryChargeableWeight.textContent = formatWeight(batchResult.totalChargeableWeightKg);
        elements.summaryMaterialCost.textContent = formatCurrency(batchResult.totalMaterialCost);
        elements.summaryMachiningCost.textContent = formatCurrency(batchResult.totalMachiningCost);
        elements.summaryAccessoriesCost.textContent = formatCurrency(batchResult.totalAccessoriesCost);
        elements.summaryTotalManufacturingCost.textContent = formatCurrency(batchResult.totalManufacturingCost);

        elements.summaryProfitAmount.textContent = formatCurrency(com.profitAmount);
        elements.summarySellingPriceBeforeDiscount.textContent = formatCurrency(com.sellingPriceBeforeDiscount);
        elements.summaryDiscountAmount.textContent = formatCurrency(com.discountAmount);
        elements.summarySellingPriceAfterDiscount.textContent = formatCurrency(com.sellingPriceAfterDiscount);
        elements.summaryGstAmount.textContent = formatCurrency(com.gstAmount);
        elements.summaryFinalAmount.textContent = formatCurrency(com.finalAmount);

        // 5. Update Sticky Footer
        elements.stickyTotalWeight.textContent = formatWeight(batchResult.totalChargeableWeightKg);
        elements.stickyManufacturingCost.textContent = formatCurrency(batchResult.totalManufacturingCost);
        elements.stickyFinalAmount.textContent = formatCurrency(com.finalAmount);

        // 6. Render Dedicated 4-Column Print Quotation Document
        renderDedicatedPrintQuotation(batchResult);

        // Trigger autosave if not completely blank
        if (state.autoSaveEnabled) {
            saveDraftToLocalStorage();
        }
    }

    /**
     * Render the dedicated executive 4-column quotation layout for Print and Print Preview
     */
    function renderDedicatedPrintQuotation(batch) {
        const container = document.getElementById('dedicatedPrintQuotation');
        if (!container) return;

        const custName = state.jobInfo.customerName || 'Customer';
        const custAddr = state.jobInfo.customerAddress || '';
        const kindAttn = state.jobInfo.kindAttention ? `Kind Attn: ${state.jobInfo.kindAttention}` : '';
        const quoteNo = state.jobInfo.referenceNumber || 'NSP-QUO-001';
        const quoteDate = (typeof NspExcelQuotation !== 'undefined' && NspExcelQuotation.formatDisplayDate)
            ? (NspExcelQuotation.formatDisplayDate(state.jobInfo.date) || NspExcelQuotation.formatDisplayDate(new Date().toISOString().split('T')[0]))
            : (state.jobInfo.date || '');
        const hsn = state.jobInfo.hsnCode || '';
        const prodName = state.jobInfo.productName || '';

        let html = `
        <div class="print-doc">
          <div class="print-header-banner">
            <img src="./assets/nsp-letterhead.png" alt="NSP Engineering Products" class="print-letterhead-img">
          </div>
          <div class="print-title">QUOTATION</div>
          <div class="print-meta-grid">
            <div class="print-meta-left">
              <div class="print-meta-to">To: <strong>${escapeHtml(custName)}</strong></div>
              <div class="print-meta-address">${escapeHtml(custAddr)}</div>
              ${kindAttn ? `<div class="print-meta-attn"><strong>${escapeHtml(kindAttn)}</strong></div>` : ''}
            </div>
            <div class="print-meta-right">
              <div><span class="meta-lbl">Quotation No.:</span> <strong>${escapeHtml(quoteNo)}</strong></div>
              <div><span class="meta-lbl">Date:</span> ${escapeHtml(quoteDate)}</div>
              ${hsn ? `<div><span class="meta-lbl">HSN Code:</span> ${escapeHtml(hsn)}</div>` : ''}
            </div>
          </div>
          ${prodName ? `<div class="print-subject"><strong>Subject:</strong> Quotation for ${escapeHtml(prodName)}${state.jobInfo.description ? ' — ' + escapeHtml(state.jobInfo.description) : ''}</div>` : ''}

          <table class="print-table">
            <thead>
              <tr>
                <th style="width: 50%; text-align: left;">DESCRIPTION</th>
                <th style="width: 17%; text-align: right;">UNIT PRICE (Rs.)</th>
                <th style="width: 13%; text-align: center;">QTY</th>
                <th style="width: 20%; text-align: right;">TOTAL (Rs.)</th>
              </tr>
            </thead>
            <tbody>
        `;

        // Components
        batch.materials.forEach((mat, idx) => {
            const itemNum = idx + 1;
            const compName = mat.componentName || `Component ${itemNum}`;
            const dimsStr = (typeof NspExcelQuotation !== 'undefined' && NspExcelQuotation.formatShapeDimensions)
                ? NspExcelQuotation.formatShapeDimensions(mat)
                : Object.entries(mat.dimensions || {}).map(([k, v]) => `${k}:${v}`).join('x');
            const compSubtotal = batch.componentBreakdowns[mat.componentName]
                ? batch.componentBreakdowns[mat.componentName].subtotal
                : (mat.calc.materialCost + (batch.operations.filter(o => (o.componentName || '').trim().toLowerCase() === compName.trim().toLowerCase()).reduce((s, o) => s + o.calc.cost, 0)));

            const matQty = mat.quantity || 1;
            const totalMatCost = mat.calc.materialCost;
            const unitMatPrice = totalMatCost / matQty;

            let specHtml = `Size: ${escapeHtml(dimsStr)} &nbsp;|&nbsp; Material: ${escapeHtml(mat.materialName || 'Steel')}`;
            if (matQty > 1) {
                specHtml += ` &nbsp;|&nbsp; Unit Wt: ${mat.calc.unitWeightKg.toFixed(3)} kg/pc &nbsp;|&nbsp; Total Wt: ${mat.calc.totalExactWeightKg.toFixed(3)} kg (${matQty} pcs)`;
            } else {
                specHtml += ` &nbsp;|&nbsp; Exact Wt: ${mat.calc.totalExactWeightKg.toFixed(3)} kg`;
            }
            specHtml += ` &nbsp;|&nbsp; Chargeable Wt: ${mat.calc.chargeableWeightKg.toFixed(3)} kg &nbsp;|&nbsp; Rate: Rs. ${(mat.pricePerKg || 0).toFixed(2)}/kg`;

            html += `
              <tr class="row-comp-header">
                <td colspan="4"><strong>${itemNum}. ${escapeHtml(compName)}</strong></td>
              </tr>
              <tr class="row-spec">
                <td colspan="4" class="spec-text">
                  ${specHtml}
                </td>
              </tr>
              <tr class="row-item">
                <td class="item-name">Raw Material (${mat.calc.chargeableWeightKg.toFixed(3)} kg @ Rs. ${(mat.pricePerKg || 0).toFixed(2)}/kg)</td>
                <td class="text-end">${formatCurrency(unitMatPrice)}</td>
                <td class="text-center">${matQty}</td>
                <td class="text-end">${formatCurrency(totalMatCost)}</td>
              </tr>
            `;

            const compOps = batch.operations.filter(o => (o.componentName || '').trim().toLowerCase() === compName.trim().toLowerCase());
            compOps.forEach(op => {
                const isPerPiece = op.scope === 'PER_PIECE';
                const opQty = isPerPiece ? matQty : 1;
                const totalOpCost = op.calc.cost;
                const unitOpPrice = isPerPiece ? (totalOpCost / opQty) : totalOpCost;

                let opDescHtml = '';
                if (isPerPiece) {
                    if (op.method === 'HOURLY') {
                        const detail = `${op.hours} hrs @ Rs. ${op.rate}/hr/pc`;
                        opDescHtml = (op.operationName.length + detail.length > 34)
                            ? `${escapeHtml(op.operationName)}<br><span style="padding-left:12px;font-size:0.9em;color:#475569;">(${escapeHtml(detail)})</span>`
                            : `${escapeHtml(op.operationName)} (${escapeHtml(detail)})`;
                    } else {
                        opDescHtml = `${escapeHtml(op.operationName)} <span style="font-size:0.9em;color:#475569;">(Per piece)</span>`;
                    }
                } else {
                    if (op.method === 'HOURLY') {
                        const detail = `Batch: ${op.hours} hrs x Rs. ${op.rate}/hr`;
                        opDescHtml = (op.operationName.length + detail.length > 34)
                            ? `${escapeHtml(op.operationName)}<br><span style="padding-left:12px;font-size:0.9em;color:#475569;">${escapeHtml(detail)}</span>`
                            : `${escapeHtml(op.operationName)} [${escapeHtml(detail)}]`;
                    } else {
                        opDescHtml = `${escapeHtml(op.operationName)} <span style="font-size:0.9em;color:#475569;">[Batch charge]</span>`;
                    }
                }

                html += `
                  <tr class="row-item">
                    <td class="item-name">${opDescHtml}</td>
                    <td class="text-end">${formatCurrency(unitOpPrice)}</td>
                    <td class="text-center">${opQty}</td>
                    <td class="text-end">${formatCurrency(totalOpCost)}</td>
                  </tr>
                `;
            });

            html += `
              <tr class="row-subtotal">
                <td colspan="3"><strong>Subtotal — ${escapeHtml(compName)}</strong></td>
                <td class="text-end"><strong>${formatCurrency(compSubtotal)}</strong></td>
              </tr>
            `;
        });

        // Accessories
        if (batch.accessories && batch.accessories.length > 0) {
            html += `
              <tr class="row-section-header">
                <td colspan="4"><strong>ACCESSORIES &amp; BOUGHT-OUT ITEMS</strong></td>
              </tr>
            `;
            batch.accessories.forEach(acc => {
                const isFixed = !!acc.isFixedAmount;
                const accQty = isFixed ? 1 : (acc.quantity || 1);
                const totalAccCost = acc.calc.amount;
                const unitAccPrice = isFixed ? totalAccCost : (acc.unitPrice || 0);
                const accDesc = isFixed ? `${acc.description} [Lump sum]` : acc.description;

                html += `
                  <tr class="row-item">
                    <td class="item-name">${escapeHtml(accDesc)}</td>
                    <td class="text-end">${formatCurrency(unitAccPrice)}</td>
                    <td class="text-center">${accQty}</td>
                    <td class="text-end">${formatCurrency(totalAccCost)}</td>
                  </tr>
                `;
            });
            html += `
              <tr class="row-subtotal">
                <td colspan="3"><strong>Subtotal — Accessories &amp; Bought-outs</strong></td>
                <td class="text-end"><strong>${formatCurrency(batch.totalAccessoriesCost)}</strong></td>
              </tr>
            `;
        }

        // Commercial Summary
        const pricingName = batch.commercial.pricingMethod === 'MARGIN' ? 'Profit Margin' : 'Cost Markup';
        html += `
              <tr class="row-summary-divider">
                <td colspan="3" class="text-end"><strong>Total Manufacturing Cost:</strong></td>
                <td class="text-end"><strong>${formatCurrency(batch.totalManufacturingCost)}</strong></td>
              </tr>
              <tr>
                <td colspan="3" class="text-end">${pricingName} (${batch.commercial.percentage}%):</td>
                <td class="text-end">${formatCurrency(batch.commercial.profitAmount)}</td>
              </tr>
              <tr>
                <td colspan="3" class="text-end"><strong>Selling Price (Pre-Discount):</strong></td>
                <td class="text-end"><strong>${formatCurrency(batch.commercial.sellingPriceBeforeDiscount)}</strong></td>
              </tr>
        `;

        if (batch.commercial.discountAmount > 0) {
            html += `
              <tr>
                <td colspan="3" class="text-end text-danger">Discount (${batch.commercial.discountType === 'PERCENT' ? batch.commercial.discountValue + '%' : 'Flat'}):</td>
                <td class="text-end text-danger">-${formatCurrency(batch.commercial.discountAmount)}</td>
              </tr>
              <tr>
                <td colspan="3" class="text-end"><strong>Subtotal After Discount:</strong></td>
                <td class="text-end"><strong>${formatCurrency(batch.commercial.sellingPriceAfterDiscount)}</strong></td>
              </tr>
            `;
        }

        if (batch.commercial.gstRate > 0) {
            html += `
              <tr>
                <td colspan="3" class="text-end">GST Tax (${batch.commercial.gstRate}%):</td>
                <td class="text-end">${formatCurrency(batch.commercial.gstAmount)}</td>
              </tr>
            `;
        }

        html += `
              <tr class="row-final-total">
                <td colspan="3" class="text-end"><strong>FINAL QUOTE TOTAL (INR):</strong></td>
                <td class="text-end"><strong>${formatCurrency(batch.commercial.finalAmount)}</strong></td>
              </tr>
            </tbody>
          </table>

          <div class="print-footer-banner">
            <img src="./assets/nsp-footer.png" alt="NSP Engineering Products" class="print-footer-img">
          </div>
        </div>
        `;

        container.innerHTML = html;
    }

    /**
     * Render the compact results table for materials
     */
    function renderMaterialResultsTable(materials) {
        elements.materialResultsBody.innerHTML = '';

        materials.forEach(m => {
            const calc = m.calc;
            const tr = document.createElement('tr');
            if (!calc.isValid && !calc.isBlank) {
                tr.className = 'row-invalid';
            }

            const dimsStr = Object.entries(m.dimensions || {})
                .filter(([k, v]) => v !== undefined && v !== null && v !== '')
                .map(([k, v]) => `${k.charAt(0).toUpperCase()}: ${v}mm`)
                .join(', ');

            tr.innerHTML = `
                <td class="sno-cell">${m.sNo}</td>
                <td>
                    <strong>${escapeHtml(m.componentName)}</strong>
                    <div class="dim-unit">${escapeHtml(m.materialName)} (ρ: ${m.densityKgM3} kg/m³)</div>
                </td>
                <td>${escapeHtml(m.shape)}</td>
                <td class="num-cell">${calc.isValid ? formatWeight(calc.unitWeightKg) : (calc.isBlank ? '-' : 'Incomplete')}</td>
                <td class="num-cell" style="text-align: center;">${m.quantity || 1}</td>
                <td class="num-cell">
                    <strong>${calc.isValid ? formatWeight(calc.chargeableWeightKg) : '-'}</strong>
                    ${calc.isValid && Math.abs(calc.chargeableWeightKg - calc.totalExactWeightKg) > 0.0001 ? 
                        `<div class="dim-unit text-muted">Exact: ${formatWeight(calc.totalExactWeightKg)}</div>` : ''}
                </td>
                <td class="num-cell">${calc.isValid ? formatCurrency(m.pricePerKg) : (calc.isBlank ? '-' : 'Required')}</td>
                <td class="num-cell fw-bold ${calc.isValid ? '' : (calc.isBlank ? '' : 'text-danger')}">
                    ${calc.isValid ? formatCurrency(calc.materialCost) : (calc.isBlank ? '₹0.00' : 'Incomplete / Error')}
                </td>
            `;

            elements.materialResultsBody.appendChild(tr);

            if (calc.isValid) {
                const detailTr = document.createElement('tr');
                detailTr.className = 'no-print';
                detailTr.innerHTML = `
                    <td colspan="8" style="background-color: #fafbfc; padding: 2px 10px 6px 10px; border-top: none;">
                        <details>
                            <summary class="details-summary">Show geometric details (${dimsStr})</summary>
                            <div class="expandable-details-content">
                                <div><strong>Volume (mm³):</strong> ${Number(calc.volumeMm3.toFixed(2)).toLocaleString()}</div>
                                <div><strong>Volume (m³):</strong> ${calc.volumeM3.toFixed(8)}</div>
                                <div><strong>Exact Total Weight:</strong> ${formatWeight(calc.totalExactWeightKg)}</div>
                                <div><strong>Chargeable Policy:</strong> ${m.weightPolicy}</div>
                            </div>
                        </details>
                    </td>
                `;
                elements.materialResultsBody.appendChild(detailTr);
            }
        });
    }

    /**
     * LocalStorage AutoSave & Recovery
     */
    function saveDraftToLocalStorage() {
        try {
            const dataToSave = {
                timestamp: Date.now(),
                state: state
            };
            localStorage.setItem('nsp_costcalc_draft', JSON.stringify(dataToSave));
            if (elements.autoSaveStatus) {
                elements.autoSaveStatus.textContent = '• Draft saved';
            }
        } catch (e) {
            console.warn('LocalStorage save failed:', e);
        }
    }

    function checkExistingDraft() {
        try {
            const saved = localStorage.getItem('nsp_costcalc_draft');
            if (saved) {
                const parsed = JSON.parse(saved);
                if (parsed && parsed.state && Array.isArray(parsed.state.materials) && parsed.state.materials.length > 0) {
                    // Check if it has any non-blank content
                    const hasData = parsed.state.materials.some(m => !Core.isBlankRow ? true : (m.pricePerKg || m.componentName));
                    if (hasData && elements.draftRecoveryBanner) {
                        elements.draftRecoveryBanner.style.display = 'flex';
                    }
                }
            }
        } catch (e) {
            console.warn('Draft check error:', e);
        }
    }

    function restoreExistingDraft() {
        try {
            const saved = localStorage.getItem('nsp_costcalc_draft');
            if (saved) {
                const parsed = JSON.parse(saved);
                if (parsed && parsed.state) {
                    loadStateData(parsed.state);
                    if (elements.draftRecoveryBanner) {
                        elements.draftRecoveryBanner.style.display = 'none';
                    }
                }
            }
        } catch (e) {
            console.warn('Draft restore error:', e);
        }
    }

    function dismissDraftBanner() {
        if (elements.draftRecoveryBanner) {
            elements.draftRecoveryBanner.style.display = 'none';
        }
    }

    /**
     * Load full state data into application
     */
    function loadStateData(data) {
        if (!data) return;

        if (data.jobInfo) {
            state.jobInfo = Object.assign({}, state.jobInfo, data.jobInfo);
            elements.jobProductName.value = state.jobInfo.productName || '';
            elements.jobProductCode.value = state.jobInfo.productCode || '';
            elements.jobCustomerName.value = state.jobInfo.customerName || '';
            if (elements.jobCustomerAddress) elements.jobCustomerAddress.value = state.jobInfo.customerAddress || '';
            if (elements.jobKindAttention) elements.jobKindAttention.value = state.jobInfo.kindAttention || '';
            elements.jobReferenceNumber.value = state.jobInfo.referenceNumber || '';
            elements.jobDate.value = state.jobInfo.date || new Date().toISOString().split('T')[0];
            if (elements.jobHsnCode) elements.jobHsnCode.value = state.jobInfo.hsnCode || '';
            elements.jobDescription.value = state.jobInfo.description || '';
        }

        if (Array.isArray(data.materials)) {
            state.materials = data.materials.map(m => Object.assign({ id: m.id || nextId('mat') }, m));
        }

        if (Array.isArray(data.operations)) {
            state.operations = data.operations.map(o => Object.assign({ id: o.id || nextId('op') }, o));
        }

        if (Array.isArray(data.accessories)) {
            state.accessories = data.accessories.map(a => Object.assign({ id: a.id || nextId('acc') }, a));
        }

        if (data.pricing) {
            state.pricing = Object.assign({}, state.pricing, data.pricing);
            if (state.pricing.pricingMethod === 'MARKUP') {
                elements.pricingMethodMarkup.checked = true;
                elements.pricingPercentageLabel.textContent = 'Markup Percentage (%):';
            } else {
                elements.pricingMethodMargin.checked = true;
                elements.pricingPercentageLabel.textContent = 'Profit Margin Percentage (%):';
            }
            elements.pricingPercentage.value = state.pricing.marginOrMarkupPercentage !== undefined ? state.pricing.marginOrMarkupPercentage : 18;
            elements.discountType.value = state.pricing.discountType || 'AMOUNT';
            elements.discountValue.value = state.pricing.discountValue || 0;
            elements.gstRateInput.value = state.pricing.gstRate || 0;
        }

        renderMaterialsTable();
        renderOperationsTable();
        renderAccessoriesTable();
        recalculate();
    }

    /**
     * Bind dynamic events for Material Input Table
     */
    function bindMaterialEvents() {
        elements.materialsTableBody.querySelectorAll('.comp-name-input').forEach(input => {
            input.oninput = function () {
                const rowId = this.dataset.rowId;
                const mat = state.materials.find(m => m.id === rowId);
                if (mat) {
                    mat.componentName = this.value;
                    recalculate();
                    updateOperationsComponentDropdowns();
                }
            };
        });

        elements.materialsTableBody.querySelectorAll('.mat-select').forEach(select => {
            select.onchange = function () {
                const rowId = this.dataset.rowId;
                const mat = state.materials.find(m => m.id === rowId);
                if (mat) {
                    const selVal = this.value;
                    const rowTr = document.getElementById(`mat_tr_${rowId}`);
                    const customWrap = rowTr.querySelector('.custom-mat-name-wrap');
                    const densityInput = rowTr.querySelector('.density-input');

                    if (selVal === 'Custom Material') {
                        mat.materialName = 'Custom Material';
                        customWrap.classList.remove('d-none');
                    } else {
                        mat.materialName = selVal;
                        customWrap.classList.add('d-none');
                        const opt = this.options[this.selectedIndex];
                        const defaultDensity = parseFloat(opt.dataset.density);
                        if (defaultDensity) {
                            mat.densityKgM3 = defaultDensity;
                            densityInput.value = defaultDensity;
                        }
                    }
                    recalculate();
                }
            };
        });

        elements.materialsTableBody.querySelectorAll('.custom-mat-name').forEach(input => {
            input.oninput = function () {
                const rowId = this.dataset.rowId;
                const mat = state.materials.find(m => m.id === rowId);
                if (mat) {
                    mat.materialName = this.value.trim() || 'Custom Material';
                    recalculate();
                }
            };
        });

        elements.materialsTableBody.querySelectorAll('.density-input').forEach(input => {
            input.oninput = function () {
                const rowId = this.dataset.rowId;
                const mat = state.materials.find(m => m.id === rowId);
                if (mat) {
                    mat.densityKgM3 = parseFloat(this.value) || 0;
                    recalculate();
                }
            };
        });

        elements.materialsTableBody.querySelectorAll('.shape-select').forEach(select => {
            select.onchange = function () {
                const rowId = this.dataset.rowId;
                const mat = state.materials.find(m => m.id === rowId);
                if (mat) {
                    mat.shape = this.value;
                    mat.dimensions = {};
                    const dimContainer = document.getElementById(`dim_container_${rowId}`);
                    dimContainer.innerHTML = renderDimensionInputs(mat.shape, mat.dimensions, rowId);
                    bindDimensionInputEvents(dimContainer, mat);
                    recalculate();
                }
            };
        });

        elements.materialsTableBody.querySelectorAll('.dim-inputs-grid').forEach(container => {
            const rowId = container.id.replace('dim_container_', '');
            const mat = state.materials.find(m => m.id === rowId);
            if (mat) {
                bindDimensionInputEvents(container, mat);
            }
        });

        elements.materialsTableBody.querySelectorAll('.qty-input').forEach(input => {
            input.oninput = function () {
                const rowId = this.dataset.rowId;
                const mat = state.materials.find(m => m.id === rowId);
                if (mat) {
                    mat.quantity = parseInt(this.value, 10) || 1;
                    recalculate();
                }
            };
        });

        elements.materialsTableBody.querySelectorAll('.price-input').forEach(input => {
            input.oninput = function () {
                const rowId = this.dataset.rowId;
                const mat = state.materials.find(m => m.id === rowId);
                if (mat) {
                    mat.pricePerKg = this.value === '' ? null : parseFloat(this.value);
                    recalculate();
                }
            };
        });

        elements.materialsTableBody.querySelectorAll('.weight-policy-select').forEach(select => {
            select.onchange = function () {
                const rowId = this.dataset.rowId;
                const mat = state.materials.find(m => m.id === rowId);
                if (mat) {
                    mat.weightPolicy = this.value;
                    const rowTr = document.getElementById(`mat_tr_${rowId}`);
                    const manualWrap = rowTr.querySelector('.manual-weight-wrap');
                    if (this.value === 'manual') {
                        manualWrap.classList.remove('d-none');
                    } else {
                        manualWrap.classList.add('d-none');
                    }
                    recalculate();
                }
            };
        });

        elements.materialsTableBody.querySelectorAll('.manual-weight-input').forEach(input => {
            input.oninput = function () {
                const rowId = this.dataset.rowId;
                const mat = state.materials.find(m => m.id === rowId);
                if (mat) {
                    mat.manualChargeableWeight = this.value === '' ? null : parseFloat(this.value);
                    recalculate();
                }
            };
        });

        elements.materialsTableBody.querySelectorAll('.btn-dup-mat').forEach(btn => {
            btn.onclick = function () {
                const rowId = this.dataset.rowId;
                duplicateMaterialRow(rowId);
            };
        });

        elements.materialsTableBody.querySelectorAll('.btn-del-mat').forEach(btn => {
            btn.onclick = function () {
                const rowId = this.dataset.rowId;
                deleteMaterialRow(rowId);
            };
        });
    }

    function bindDimensionInputEvents(container, mat) {
        container.querySelectorAll('.dim-field').forEach(input => {
            input.oninput = function () {
                const key = this.dataset.dimKey;
                mat.dimensions = mat.dimensions || {};
                mat.dimensions[key] = this.value === '' ? null : parseFloat(this.value);
                recalculate();
            };
        });
    }

    function duplicateMaterialRow(rowId) {
        const idx = state.materials.findIndex(m => m.id === rowId);
        if (idx === -1) return;
        const source = state.materials[idx];
        const copy = JSON.parse(JSON.stringify(source));
        copy.id = nextId('mat');
        if (copy.componentName) {
            copy.componentName += ' (Copy)';
        }
        state.materials.splice(idx + 1, 0, copy);
        renderMaterialsTable();
        recalculate();
    }

    function deleteMaterialRow(rowId) {
        if (state.materials.length <= 1) {
            alert('At least one material row must be present in the calculation.');
            return;
        }
        state.materials = state.materials.filter(m => m.id !== rowId);
        renderMaterialsTable();
        recalculate();
    }

    function duplicateComponentAndOperations(targetCompName) {
        if (!targetCompName) return;

        const newCompName = `${targetCompName} (Copy)`;
        const matchingMats = state.materials.filter(m => (m.componentName || '').trim() === targetCompName);
        if (matchingMats.length === 0) {
            alert(`No material row found with component name "${targetCompName}".`);
            return;
        }

        matchingMats.forEach(m => {
            const matCopy = JSON.parse(JSON.stringify(m));
            matCopy.id = nextId('mat');
            matCopy.componentName = newCompName;
            state.materials.push(matCopy);
        });

        const matchingOps = state.operations.filter(o => (o.componentName || '').trim() === targetCompName);
        matchingOps.forEach(op => {
            const opCopy = JSON.parse(JSON.stringify(op));
            opCopy.id = nextId('op');
            opCopy.componentName = newCompName;
            state.operations.push(opCopy);
        });

        renderMaterialsTable();
        renderOperationsTable();
        recalculate();
        alert(`Successfully duplicated "${targetCompName}" and its ${matchingOps.length} manufacturing operations as "${newCompName}".`);
    }

    function updateOperationsComponentDropdowns() {
        const compNames = getComponentNames();
        elements.operationsTableBody.querySelectorAll('.op-comp-select').forEach(select => {
            const currentVal = select.value;
            select.innerHTML = `
                <option value="">-- General / Batch --</option>
                ${compNames.map(name => `
                    <option value="${name}" ${name === currentVal ? 'selected' : ''}>${name}</option>
                `).join('')}
            `;
            if (compNames.includes(currentVal)) {
                select.value = currentVal;
            }
        });
    }

    function bindOperationEvents() {
        elements.operationsTableBody.querySelectorAll('.op-comp-select').forEach(select => {
            select.onchange = function () {
                const opId = this.dataset.opId;
                const op = state.operations.find(o => o.id === opId);
                if (op) {
                    op.componentName = this.value;
                    recalculate();
                }
            };
        });

        elements.operationsTableBody.querySelectorAll('.op-name-select').forEach(select => {
            select.onchange = function () {
                const opId = this.dataset.opId;
                const op = state.operations.find(o => o.id === opId);
                if (op) {
                    const selVal = this.value;
                    const opTr = document.getElementById(`op_tr_${opId}`);
                    const customWrap = opTr.querySelector('.custom-op-name-wrap');
                    if (selVal === 'Custom Operation') {
                        op.operationName = 'Custom Operation';
                        customWrap.classList.remove('d-none');
                    } else {
                        op.operationName = selVal;
                        customWrap.classList.add('d-none');
                    }
                    recalculate();
                }
            };
        });

        elements.operationsTableBody.querySelectorAll('.custom-op-name-input').forEach(input => {
            input.oninput = function () {
                const opId = this.dataset.opId;
                const op = state.operations.find(o => o.id === opId);
                if (op) {
                    op.operationName = this.value.trim() || 'Custom Operation';
                    recalculate();
                }
            };
        });

        elements.operationsTableBody.querySelectorAll('.op-method-select').forEach(select => {
            select.onchange = function () {
                const opId = this.dataset.opId;
                const op = state.operations.find(o => o.id === opId);
                if (op) {
                    op.method = this.value;
                    const opTr = document.getElementById(`op_tr_${opId}`);
                    const hoursInput = opTr.querySelector('.op-hours-input');
                    const hoursNa = opTr.querySelector('.dim-unit');
                    const rateInput = opTr.querySelector('.op-rate-input');

                    if (this.value === 'HOURLY') {
                        hoursInput.classList.remove('d-none');
                        if (hoursNa) hoursNa.classList.add('d-none');
                        rateInput.placeholder = '₹ / hr';
                    } else {
                        hoursInput.classList.add('d-none');
                        if (hoursNa) hoursNa.classList.remove('d-none');
                        rateInput.placeholder = '₹ fixed';
                    }
                    recalculate();
                }
            };
        });

        elements.operationsTableBody.querySelectorAll('.op-scope-select').forEach(select => {
            select.onchange = function () {
                const opId = this.dataset.opId;
                const op = state.operations.find(o => o.id === opId);
                if (op) {
                    op.scope = this.value;
                    recalculate();
                }
            };
        });

        elements.operationsTableBody.querySelectorAll('.op-hours-input').forEach(input => {
            input.oninput = function () {
                const opId = this.dataset.opId;
                const op = state.operations.find(o => o.id === opId);
                if (op) {
                    op.hours = this.value === '' ? null : parseFloat(this.value);
                    recalculate();
                }
            };
        });

        elements.operationsTableBody.querySelectorAll('.op-rate-input').forEach(input => {
            input.oninput = function () {
                const opId = this.dataset.opId;
                const op = state.operations.find(o => o.id === opId);
                if (op) {
                    op.rate = this.value === '' ? null : parseFloat(this.value);
                    recalculate();
                }
            };
        });

        elements.operationsTableBody.querySelectorAll('.btn-dup-op').forEach(btn => {
            btn.onclick = function () {
                const opId = this.dataset.opId;
                const idx = state.operations.findIndex(o => o.id === opId);
                if (idx !== -1) {
                    const copy = JSON.parse(JSON.stringify(state.operations[idx]));
                    copy.id = nextId('op');
                    state.operations.splice(idx + 1, 0, copy);
                    renderOperationsTable();
                    recalculate();
                }
            };
        });

        elements.operationsTableBody.querySelectorAll('.btn-del-op').forEach(btn => {
            btn.onclick = function () {
                const opId = this.dataset.opId;
                state.operations = state.operations.filter(o => o.id !== opId);
                renderOperationsTable();
                recalculate();
            };
        });
    }

    function bindAccessoryEvents() {
        elements.accessoriesTableBody.querySelectorAll('.acc-desc-input').forEach(input => {
            input.oninput = function () {
                const accId = this.dataset.accId;
                const acc = state.accessories.find(a => a.id === accId);
                if (acc) {
                    acc.description = this.value;
                    recalculate();
                }
            };
        });

        elements.accessoriesTableBody.querySelectorAll('.acc-qty-input').forEach(input => {
            input.oninput = function () {
                const accId = this.dataset.accId;
                const acc = state.accessories.find(a => a.id === accId);
                if (acc) {
                    acc.quantity = parseInt(this.value, 10) || 1;
                    recalculate();
                }
            };
        });

        elements.accessoriesTableBody.querySelectorAll('.acc-fixed-check').forEach(check => {
            check.onchange = function () {
                const accId = this.dataset.accId;
                const acc = state.accessories.find(a => a.id === accId);
                if (acc) {
                    acc.isFixedAmount = this.checked;
                    const tr = document.getElementById(`acc_tr_${accId}`);
                    const qtyInput = tr.querySelector('.acc-qty-input');
                    const priceInput = tr.querySelector('.acc-price-input');
                    if (this.checked) {
                        qtyInput.classList.add('d-none');
                        priceInput.placeholder = '₹ total';
                    } else {
                        qtyInput.classList.remove('d-none');
                        priceInput.placeholder = '₹ / unit';
                    }
                    recalculate();
                }
            };
        });

        elements.accessoriesTableBody.querySelectorAll('.acc-price-input').forEach(input => {
            input.oninput = function () {
                const accId = this.dataset.accId;
                const acc = state.accessories.find(a => a.id === accId);
                if (acc) {
                    const val = this.value === '' ? null : parseFloat(this.value);
                    if (acc.isFixedAmount) {
                        acc.totalAmount = val;
                        acc.unitPrice = val;
                    } else {
                        acc.unitPrice = val;
                    }
                    recalculate();
                }
            };
        });

        elements.accessoriesTableBody.querySelectorAll('.btn-del-acc').forEach(btn => {
            btn.onclick = function () {
                const accId = this.dataset.accId;
                state.accessories = state.accessories.filter(a => a.id !== accId);
                renderAccessoriesTable();
                recalculate();
            };
        });
    }

    /**
     * Excel (.xlsx) Export
     * Generates official company quotation matching Quotation(1).xlsx using ExcelJS.
     * Falls back to SheetJS if ExcelJS is unavailable.
     */
    async function exportToExcel() {
        syncStateFromInputs();
        const batch = Core.calculateEntireBatch({
            materials: state.materials,
            operations: state.operations,
            accessories: state.accessories,
            pricing: state.pricing
        });

        if (batch.hasInvalidRows) {
            alert('Cannot export calculation with incomplete or invalid rows. Please resolve all validation errors.');
            return;
        }

        // 1. Primary: Official Company Quotation using ExcelJS
        if (typeof NspExcelQuotation !== 'undefined' && typeof ExcelJS !== 'undefined') {
            try {
                await NspExcelQuotation.downloadQuotationExcel(state, batch);
                return;
            } catch (err) {
                console.error('Error generating official quotation via ExcelJS, falling back to basic workbook:', err);
            }
        }

        // 2. Fallback: SheetJS multi-sheet raw calculation export
        if (typeof XLSX === 'undefined') {
            alert('Excel export library is loading or unavailable.');
            return;
        }

        const wb = XLSX.utils.book_new();

        // Sheet 1: Quotation Summary
        const summaryRows = [
            ['NSP ENGINEERING PRODUCTS - MANUFACTURING COST CALCULATION'],
            ['Generated via NSP CostCalc', '', '', 'Date:', state.jobInfo.date || ''],
            [],
            ['JOB INFORMATION'],
            ['Product Name:', state.jobInfo.productName || 'N/A', '', 'Customer Name:', state.jobInfo.customerName || 'N/A'],
            ['Product Code:', state.jobInfo.productCode || 'N/A', '', 'Reference No:', state.jobInfo.referenceNumber || 'N/A'],
            ['Description:', state.jobInfo.description || 'N/A'],
            [],
            ['COMPONENT COST SUMMARY'],
            ['Component Name', 'Material Cost (Rs.)', 'Machining Cost (Rs.)', 'Total Weight (kg)', 'Subtotal (Rs.)']
        ];

        for (const k in batch.componentBreakdowns) {
            const c = batch.componentBreakdowns[k];
            summaryRows.push([
                c.componentName,
                c.materialCost,
                c.machiningCost,
                parseFloat(c.chargeableWeightKg.toFixed(3)),
                c.subtotal
            ]);
        }

        summaryRows.push(
            [],
            ['COMMERCIAL SUMMARY'],
            ['Item', 'Amount (Rs.) / Value'],
            ['Total Material Weight (Exact)', parseFloat(batch.totalExactWeightKg.toFixed(3)) + ' kg'],
            ['Total Material Weight (Chargeable)', parseFloat(batch.totalChargeableWeightKg.toFixed(3)) + ' kg'],
            ['Total Material Cost', batch.totalMaterialCost],
            ['Total Machining / Operations Cost', batch.totalMachiningCost],
            ['Total Accessories / Additional Expenses', batch.totalAccessoriesCost],
            ['TOTAL MANUFACTURING COST', batch.totalManufacturingCost],
            ['Pricing Method', batch.commercial.pricingMethod === 'MARGIN' ? 'Profit Margin' : 'Cost Markup'],
            ['Margin / Markup Rate', batch.commercial.percentage + '%'],
            ['Profit Amount', batch.commercial.profitAmount],
            ['Selling Price before Discount', batch.commercial.sellingPriceBeforeDiscount],
            ['Discount (' + (batch.commercial.discountType === 'PERCENT' ? batch.commercial.discountValue + '%' : 'Flat Rs.') + ')', batch.commercial.discountAmount],
            ['Selling Price after Discount', batch.commercial.sellingPriceAfterDiscount],
            ['GST Rate', batch.commercial.gstRate + '% (added after discount)'],
            ['GST Amount', batch.commercial.gstAmount],
            ['FINAL NET AMOUNT', batch.commercial.finalAmount]
        );

        const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
        XLSX.utils.book_append_sheet(wb, wsSummary, 'Cost Summary');

        // Sheet 2: Material Details
        const matRows = [
            ['S.No', 'Component', 'Material', 'Density (kg/m3)', 'Shape', 'Dimensions', 'Qty', 'Unit Wt (kg)', 'Total Wt (kg)', 'Charge Wt (kg)', 'Price/kg (Rs)', 'Cost (Rs)']
        ];

        batch.materials.forEach(m => {
            const dimsStr = Object.entries(m.dimensions || {}).map(([k, v]) => `${k}:${v}`).join('; ');
            matRows.push([
                m.sNo,
                m.componentName,
                m.materialName,
                m.densityKgM3,
                m.shape,
                dimsStr,
                m.quantity,
                parseFloat(m.calc.unitWeightKg.toFixed(3)),
                parseFloat(m.calc.totalExactWeightKg.toFixed(3)),
                parseFloat(m.calc.chargeableWeightKg.toFixed(3)),
                m.pricePerKg || 0,
                m.calc.materialCost
            ]);
        });
        const wsMat = XLSX.utils.aoa_to_sheet(matRows);
        XLSX.utils.book_append_sheet(wb, wsMat, 'Raw Materials');

        // Sheet 3: Machining Operations
        const opRows = [
            ['S.No', 'Component', 'Operation', 'Method', 'Scope', 'Hours', 'Rate (Rs)', 'Cost (Rs)']
        ];
        batch.operations.forEach(o => {
            opRows.push([
                o.sNo,
                o.componentName,
                o.operationName,
                o.method,
                o.scope,
                o.hours || 0,
                o.rate || 0,
                o.calc.cost
            ]);
        });
        const wsOps = XLSX.utils.aoa_to_sheet(opRows);
        XLSX.utils.book_append_sheet(wb, wsOps, 'Operations');

        // Sheet 4: Accessories
        const accRows = [
            ['S.No', 'Description', 'Quantity', 'Unit Price (Rs)', 'Total (Rs)']
        ];
        batch.accessories.forEach(a => {
            accRows.push([
                a.sNo,
                a.description,
                a.quantity,
                a.unitPrice || 0,
                a.calc.amount
            ]);
        });
        const wsAcc = XLSX.utils.aoa_to_sheet(accRows);
        XLSX.utils.book_append_sheet(wb, wsAcc, 'Accessories');

        const fileName = `NSP_CostCalc_${(state.jobInfo.productCode || 'Quotation').replace(/[^a-zA-Z0-9_-]/g, '_')}_${state.jobInfo.date || 'today'}.xlsx`;
        XLSX.writeFile(wb, fileName);
    }

    /**
     * JSON Export
     */
    function exportToJson() {
        syncStateFromInputs();
        const exportData = {
            appName: 'NSP CostCalc',
            version: '1.0.0',
            exportedAt: new Date().toISOString(),
            data: state
        };
        const blob = new Blob([JSON.stringify(exportData, null, 2)], { type: 'application/json' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `NSP_CostCalc_${(state.jobInfo.productCode || 'Export').replace(/[^a-zA-Z0-9_-]/g, '_')}_${new Date().toISOString().split('T')[0]}.json`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
    }

    /**
     * Sanitize string to prevent XSS and HTML injection
     */
    function sanitizeString(str, maxLen = 200) {
        if (str === null || str === undefined) return '';
        // Convert to string and remove HTML tags
        let clean = String(str).replace(/[<>]/g, '').trim();
        return clean.length > maxLen ? clean.substring(0, maxLen) : clean;
    }

    /**
     * Validate and sanitize imported JSON calculation data
     */
    function sanitizeImportedState(raw) {
        if (!raw || typeof raw !== 'object') {
            throw new Error('Imported data is not a valid JSON object.');
        }

        const clean = {
            jobInfo: {},
            materials: [],
            operations: [],
            accessories: [],
            pricing: {}
        };

        // 1. Sanitize Job Info
        const rawJob = raw.jobInfo || {};
        clean.jobInfo = {
            productName: sanitizeString(rawJob.productName),
            productCode: sanitizeString(rawJob.productCode, 50),
            customerName: sanitizeString(rawJob.customerName),
            customerAddress: sanitizeString(rawJob.customerAddress, 200),
            kindAttention: sanitizeString(rawJob.kindAttention, 100),
            referenceNumber: sanitizeString(rawJob.referenceNumber, 50),
            date: sanitizeString(rawJob.date, 20) || new Date().toISOString().split('T')[0],
            hsnCode: sanitizeString(rawJob.hsnCode, 20),
            description: sanitizeString(rawJob.description, 500)
        };

        // 2. Sanitize Materials
        if (!Array.isArray(raw.materials) || raw.materials.length === 0) {
            throw new Error('Calculation must contain at least one material item.');
        }

        clean.materials = raw.materials.map(m => {
            if (!m || typeof m !== 'object') return null;
            const shapeName = Core.SHAPE_DEFINITIONS[m.shape] ? m.shape : 'Flat Plate';
            const cleanDims = {};
            if (m.dimensions && typeof m.dimensions === 'object') {
                for (const k in m.dimensions) {
                    const num = parseFloat(m.dimensions[k]);
                    if (!isNaN(num) && isFinite(num) && num > 0) {
                        cleanDims[sanitizeString(k, 30)] = num;
                    }
                }
            }

            const cleanPolicy = ['exact', 'nearest_kg', 'round_up_kg', 'manual'].includes(m.weightPolicy)
                ? m.weightPolicy : 'exact';

            const qty = parseInt(m.quantity, 10);
            const price = m.pricePerKg !== null && m.pricePerKg !== undefined && m.pricePerKg !== '' ? parseFloat(m.pricePerKg) : null;
            const manualWt = m.manualChargeableWeight !== null && m.manualChargeableWeight !== undefined ? parseFloat(m.manualChargeableWeight) : null;
            const density = parseFloat(m.densityKgM3);

            return {
                id: nextId('mat'),
                componentName: sanitizeString(m.componentName, 100),
                materialName: sanitizeString(m.materialName, 50) || 'Mild Steel',
                densityKgM3: (!isNaN(density) && density > 0) ? density : 7850,
                shape: shapeName,
                dimensions: cleanDims,
                quantity: (!isNaN(qty) && qty >= 1) ? qty : 1,
                pricePerKg: (!isNaN(price) && price >= 0) ? price : null,
                weightPolicy: cleanPolicy,
                manualChargeableWeight: (!isNaN(manualWt) && manualWt > 0) ? manualWt : null
            };
        }).filter(Boolean);

        if (clean.materials.length === 0) {
            throw new Error('No valid material rows found in imported data.');
        }

        // 3. Sanitize Operations
        if (Array.isArray(raw.operations)) {
            clean.operations = raw.operations.map(o => {
                if (!o || typeof o !== 'object') return null;
                const hours = o.hours !== null && o.hours !== undefined && o.hours !== '' ? parseFloat(o.hours) : null;
                const rate = o.rate !== null && o.rate !== undefined && o.rate !== '' ? parseFloat(o.rate) : null;

                return {
                    id: nextId('op'),
                    componentName: sanitizeString(o.componentName, 100),
                    operationName: sanitizeString(o.operationName, 100) || 'Custom Operation',
                    method: o.method === 'HOURLY' ? 'HOURLY' : 'FIXED',
                    scope: o.scope === 'PER_PIECE' ? 'PER_PIECE' : 'BATCH',
                    hours: (!isNaN(hours) && hours > 0) ? hours : null,
                    rate: (!isNaN(rate) && rate >= 0) ? rate : null
                };
            }).filter(Boolean);
        }

        // 4. Sanitize Accessories
        if (Array.isArray(raw.accessories)) {
            clean.accessories = raw.accessories.map(a => {
                if (!a || typeof a !== 'object') return null;
                const qty = parseInt(a.quantity, 10);
                const unitPrice = a.unitPrice !== null && a.unitPrice !== undefined && a.unitPrice !== '' ? parseFloat(a.unitPrice) : null;
                const totalAmt = a.totalAmount !== null && a.totalAmount !== undefined && a.totalAmount !== '' ? parseFloat(a.totalAmount) : null;

                return {
                    id: nextId('acc'),
                    description: sanitizeString(a.description, 200),
                    quantity: (!isNaN(qty) && qty >= 1) ? qty : 1,
                    unitPrice: (!isNaN(unitPrice) && unitPrice >= 0) ? unitPrice : null,
                    isFixedAmount: !!a.isFixedAmount,
                    totalAmount: (!isNaN(totalAmt) && totalAmt >= 0) ? totalAmt : null
                };
            }).filter(Boolean);
        }

        // 5. Sanitize Pricing
        const rawPricing = raw.pricing || {};
        const percentage = parseFloat(rawPricing.marginOrMarkupPercentage);
        const discountVal = parseFloat(rawPricing.discountValue);
        const gst = parseFloat(rawPricing.gstRate);

        clean.pricing = {
            pricingMethod: rawPricing.pricingMethod === 'MARKUP' ? 'MARKUP' : 'MARGIN',
            marginOrMarkupPercentage: (!isNaN(percentage) && percentage >= 0 && percentage < 100) ? percentage : 18,
            discountType: rawPricing.discountType === 'PERCENT' ? 'PERCENT' : 'AMOUNT',
            discountValue: (!isNaN(discountVal) && discountVal >= 0) ? discountVal : 0,
            gstRate: (!isNaN(gst) && gst >= 0) ? gst : 0
        };

        return clean;
    }

    /**
     * JSON Import
     */
    function importFromJson(file) {
        if (!file) return;
        const reader = new FileReader();
        reader.onload = function (e) {
            try {
                const parsed = JSON.parse(e.target.result);
                const rawData = parsed.data || parsed;
                const sanitized = sanitizeImportedState(rawData);
                loadStateData(sanitized);
                alert('Calculation data validated and imported successfully!');
            } catch (err) {
                alert('Import Validation Error: ' + err.message);
            }
        };
        reader.readAsText(file);
    }

    /**
     * Clear All
     */
    function clearAll() {
        if (!confirm('Are you sure you want to clear all calculations? This action cannot be undone.')) {
            return;
        }

        state.jobInfo = {
            productName: '',
            productCode: '',
            customerName: '',
            customerAddress: '',
            kindAttention: '',
            referenceNumber: '',
            date: new Date().toISOString().split('T')[0],
            hsnCode: '',
            description: ''
        };

        state.materials = [
            {
                id: nextId('mat'),
                componentName: '',
                materialName: 'Mild Steel',
                densityKgM3: 7850,
                shape: 'Flat Plate',
                dimensions: {},
                quantity: 1,
                pricePerKg: null,
                weightPolicy: 'exact'
            }
        ];

        state.operations = [];
        state.accessories = [];

        state.pricing = {
            pricingMethod: 'MARGIN',
            marginOrMarkupPercentage: 18,
            discountType: 'AMOUNT',
            discountValue: 0,
            gstRate: 0
        };

        localStorage.removeItem('nsp_costcalc_draft');
        if (elements.draftRecoveryBanner) {
            elements.draftRecoveryBanner.style.display = 'none';
        }

        loadStateData(state);
    }

    /**
     * Setup Keyboard Navigation
     */
    function setupKeyboardNavigation() {
        document.addEventListener('keydown', function (e) {
            if (e.key === 'Enter') {
                const active = document.activeElement;
                if (active && (active.tagName === 'INPUT' || active.tagName === 'SELECT')) {
                    e.preventDefault();
                    const focusables = Array.from(document.querySelectorAll('input:not([type="hidden"]):not([disabled]):not(.d-none), select:not([disabled]):not(.d-none)'));
                    const currentIdx = focusables.indexOf(active);
                    if (currentIdx > -1 && currentIdx < focusables.length - 1) {
                        focusables[currentIdx + 1].focus();
                        if (focusables[currentIdx + 1].select) {
                            focusables[currentIdx + 1].select();
                        }
                    }
                }
            }
        });
    }

    /**
     * Initialize Application & Wire UI
     */
    function init() {
        elements.pricingMethodMargin.addEventListener('change', function () {
            state.pricing.pricingMethod = 'MARGIN';
            elements.pricingPercentageLabel.textContent = 'Profit Margin Percentage (%):';
            elements.pricingMethodTooltip.textContent = 'Profit is calculated as a percentage of the selling price: Cost / (1 - Margin%/100)';
            recalculate();
        });

        elements.pricingMethodMarkup.addEventListener('change', function () {
            state.pricing.pricingMethod = 'MARKUP';
            elements.pricingPercentageLabel.textContent = 'Markup Percentage (%):';
            elements.pricingMethodTooltip.textContent = 'Profit is calculated on top of cost: Cost × (1 + Markup%/100)';
            recalculate();
        });

        elements.pricingPercentage.addEventListener('input', recalculate);
        elements.discountType.addEventListener('change', recalculate);
        elements.discountValue.addEventListener('input', recalculate);
        elements.gstRateInput.addEventListener('input', recalculate);

        [elements.jobProductName, elements.jobProductCode, elements.jobCustomerName,
         elements.jobCustomerAddress, elements.jobKindAttention,
         elements.jobReferenceNumber, elements.jobDate, elements.jobHsnCode, elements.jobDescription].filter(Boolean).forEach(el => {
            el.addEventListener('input', recalculate);
        });

        elements.btnAddMaterialRow.addEventListener('click', function () {
            state.materials.push({
                id: nextId('mat'),
                componentName: '',
                materialName: 'Mild Steel',
                densityKgM3: 7850,
                shape: 'Flat Plate',
                dimensions: {},
                quantity: 1,
                pricePerKg: null,
                weightPolicy: 'exact'
            });
            renderMaterialsTable();
            recalculate();
        });

        elements.btnAddOperationRow.addEventListener('click', function () {
            state.operations.push({
                id: nextId('op'),
                componentName: '',
                operationName: 'Rough Machining',
                method: 'FIXED',
                scope: 'BATCH',
                hours: null,
                rate: null
            });
            renderOperationsTable();
            recalculate();
        });

        elements.btnAddAccessoryRow.addEventListener('click', function () {
            state.accessories.push({
                id: nextId('acc'),
                description: '',
                quantity: 1,
                unitPrice: null,
                isFixedAmount: false,
                totalAmount: null
            });
            renderAccessoriesTable();
            recalculate();
        });

        elements.btnDuplicateComponentPrompt.addEventListener('click', function () {
            const compNames = getComponentNames();
            if (compNames.length === 0) {
                alert('No named components found to duplicate. Enter a component name in the Material table first.');
                return;
            }
            const chosen = prompt(`Select component to duplicate with all its machining operations:\nAvailable: ${compNames.join(', ')}`, compNames[0]);
            if (chosen && chosen.trim()) {
                duplicateComponentAndOperations(chosen.trim());
            }
        });

        elements.btnCalculateAll.addEventListener('click', function () {
            recalculate();
            const summaryCard = document.getElementById('finalSummarySection');
            if (summaryCard) {
                summaryCard.scrollIntoView({ behavior: 'smooth' });
            }
        });

        // Load Fictional Demonstration Sample
        elements.btnLoadDemoSample.addEventListener('click', function () {
            const demoData = Core.getDemonstrationTestData();
            loadStateData(demoData);
            if (elements.draftRecoveryBanner) {
                elements.draftRecoveryBanner.style.display = 'none';
            }
        });

        // Draft banner controls
        if (elements.btnRestoreDraft) {
            elements.btnRestoreDraft.addEventListener('click', restoreExistingDraft);
        }
        if (elements.btnDismissDraft) {
            elements.btnDismissDraft.addEventListener('click', dismissDraftBanner);
        }

        if (elements.btnTogglePrintPreview) {
            elements.btnTogglePrintPreview.addEventListener('click', function () {
                document.body.classList.toggle('emulate-print');
                if (elements.printPreviewBar) {
                    if (document.body.classList.contains('emulate-print')) {
                        elements.printPreviewBar.classList.remove('d-none');
                        window.scrollTo({ top: 0, behavior: 'smooth' });
                    } else {
                        elements.printPreviewBar.classList.add('d-none');
                    }
                }
            });
        }

        if (elements.btnClosePrintPreview) {
            elements.btnClosePrintPreview.addEventListener('click', function () {
                document.body.classList.remove('emulate-print');
                if (elements.printPreviewBar) {
                    elements.printPreviewBar.classList.add('d-none');
                }
            });
        }

        elements.btnExportExcel.addEventListener('click', exportToExcel);
        elements.btnPrintCalculation.addEventListener('click', function () {
            window.print();
        });
        elements.btnExportJson.addEventListener('click', exportToJson);
        elements.btnImportJson.addEventListener('click', function () {
            elements.jsonFileInput.click();
        });

        elements.jsonFileInput.addEventListener('change', function (e) {
            if (e.target.files && e.target.files[0]) {
                importFromJson(e.target.files[0]);
                e.target.value = '';
            }
        });

        elements.btnClearAll.addEventListener('click', clearAll);

        setupKeyboardNavigation();

        // ALWAYS open with a clean empty calculation workspace
        state.materials = [
            {
                id: nextId('mat'),
                componentName: '',
                materialName: 'Mild Steel',
                densityKgM3: 7850,
                shape: 'Flat Plate',
                dimensions: {},
                quantity: 1,
                pricePerKg: null,
                weightPolicy: 'exact'
            }
        ];
        state.operations = [];
        state.accessories = [];

        renderMaterialsTable();
        renderOperationsTable();
        renderAccessoriesTable();
        recalculate();

        // Check if an existing draft exists from a previous session and offer optional restore
        checkExistingDraft();
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    } else {
        init();
    }

})();
