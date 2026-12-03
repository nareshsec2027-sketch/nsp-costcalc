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
            gstRate: null
        },
        autoSaveEnabled: true
    };

    let rowIdCounter = 1;
    let isExportingExcel = false;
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
        btnAddMaterialRowBottom: document.getElementById('btnAddMaterialRowBottom'),
        btnDuplicateLastMaterialRow: document.getElementById('btnDuplicateLastMaterialRow'),
        btnDuplicateComponentPrompt: document.getElementById('btnDuplicateComponentPrompt'),
        btnCalculateAll: document.getElementById('btnCalculateAll'),
        btnCalculateAllBottom: document.getElementById('btnCalculateAllBottom'),
        btnAddOperationRow: document.getElementById('btnAddOperationRow'),
        btnAddOperationRowBottom: document.getElementById('btnAddOperationRowBottom'),
        btnDuplicateLastOperationRow: document.getElementById('btnDuplicateLastOperationRow'),
        btnAddAccessoryRow: document.getElementById('btnAddAccessoryRow'),
        btnAddAccessoryRowBottom: document.getElementById('btnAddAccessoryRowBottom'),
        btnStickyPrint: document.getElementById('btnStickyPrint'),
        btnPrintFromPreview: document.getElementById('btnPrintFromPreview')
    };

    /**
     * Format currency in Indian Rupees ₹ (for interactive UI)
     */
    function formatCurrency(num) {
        if (num === null || num === undefined || isNaN(num)) return '₹0.00';
        return '₹' + Number(num).toLocaleString('en-IN', {
            minimumFractionDigits: 2,
            maximumFractionDigits: 2
        });
    }

    /**
     * Format numeric monetary value without currency symbol (for 4-column quotation grid)
     */
    function formatNumber(num) {
        if (num === null || num === undefined || isNaN(num)) return '0.00';
        return Number(num).toLocaleString('en-IN', {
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
        const rawGstStr = elements.gstRateInput.value.trim();
        if (rawGstStr === '') {
            state.pricing.gstRate = null;
        } else {
            const parsedGst = parseFloat(rawGstStr);
            state.pricing.gstRate = (!isNaN(parsedGst) && parsedGst >= 0) ? parsedGst : null;
        }
    }

    /**
     * Recalculate everything and update all results, subtotals, and totals
     */
    function recalculate(options) {
        const opts = options || {};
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

        // Summary warning if incomplete or invalid rows exist
        const hasValidMaterials = batchResult.materials.some(m => m.calc && m.calc.isValid);
        // Completely blank unused material rows are ignored when at least one valid material exists
        const hasCalculationErrors = batchResult.hasInvalidRows || !hasValidMaterials;

        if (elements.summaryWarningNotice) {
            if (batchResult.hasInvalidRows || (!hasValidMaterials && batchResult.materials.some(m => !m.calc.isBlank))) {
                elements.summaryWarningNotice.classList.remove('d-none');
            } else {
                elements.summaryWarningNotice.classList.add('d-none');
            }
        }

        // Export & Print Guards: Disable final Excel, Print, and Print Preview when rows are incomplete or invalid
        // JSON Export ALWAYS remains enabled so employees can save unfinished drafts
        if (elements.btnExportExcel && !isExportingExcel) {
            elements.btnExportExcel.disabled = hasCalculationErrors;
            elements.btnExportExcel.title = hasCalculationErrors
                ? "Complete at least one valid material row and resolve any errors to enable Excel export"
                : "Export calculation to Excel (.xlsx)";
        }

        if (elements.btnPrintCalculation) {
            elements.btnPrintCalculation.disabled = hasCalculationErrors;
            elements.btnPrintCalculation.title = hasCalculationErrors
                ? "Complete at least one valid material row and resolve any errors to enable printing or PDF saving"
                : "Print quotation or save as PDF";
        }

        if (elements.btnStickyPrint) {
            elements.btnStickyPrint.disabled = hasCalculationErrors;
            elements.btnStickyPrint.title = hasCalculationErrors
                ? "Complete at least one valid material row and resolve any errors to enable printing or PDF saving"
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

        // Trigger autosave if not skipped (e.g. initial blank load before draft check)
        if (state.autoSaveEnabled && !opts.skipSave) {
            saveDraftToLocalStorage();
        }
    }

    /**
     * Render the dedicated executive 4-column quotation layout for Print and Print Preview
     */
    function renderDedicatedPrintQuotation(batch) {
        const container = document.getElementById('dedicatedPrintQuotation');
        if (!container) return;

        const norm = Core.buildNormalizedQuotation(state, batch);
        const meta = norm.meta;
        const comm = norm.commercial;

        let html = `
        <div class="print-doc">
          <div class="print-header-banner">
            <img src="./assets/nsp-letterhead.png" alt="NSP Engineering Products" class="print-letterhead-img">
          </div>
          <div class="print-title">QUOTATION</div>
          <div class="print-meta-grid">
            <div class="print-meta-left">
              <div class="print-meta-to">To: <strong>${escapeHtml(meta.customerName)}</strong></div>
              ${meta.customerAddress ? `<div class="print-meta-address">${escapeHtml(meta.customerAddress)}</div>` : ''}
              ${meta.kindAttention ? `<div class="print-meta-attn"><strong>Kind Attn: ${escapeHtml(meta.kindAttention)}</strong></div>` : ''}
            </div>
            <div class="print-meta-right">
              <div><span class="meta-lbl">Quotation No.:</span> <strong>${escapeHtml(meta.quoteNo)}</strong></div>
              <div><span class="meta-lbl">Date:</span> ${escapeHtml(meta.quoteDate)}</div>
              ${meta.hsnCode ? `<div><span class="meta-lbl">HSN Code:</span> ${escapeHtml(meta.hsnCode)}</div>` : (meta.productCode ? `<div><span class="meta-lbl">Product Code:</span> ${escapeHtml(meta.productCode)}</div>` : '')}
            </div>
          </div>
          ${meta.subjectLine ? `<div class="print-subject"><strong>Subject:</strong> ${escapeHtml(meta.subjectLine)}</div>` : ''}

          <table class="print-table">
            <colgroup>
              <col style="width: 50%;">
              <col style="width: 17%;">
              <col style="width: 13%;">
              <col style="width: 20%;">
            </colgroup>
            <thead>
              <tr>
                <th style="text-align: left;">DESCRIPTION</th>
                <th style="text-align: right;">PRICE (Rs.)</th>
                <th style="text-align: center;">QTY</th>
                <th style="text-align: right;">TOTAL (Rs.)</th>
              </tr>
            </thead>
        `;

        // Components (each wrapped in its own tbody so components do not split awkwardly)
        norm.components.forEach(comp => {
            html += `
            <tbody class="print-comp-group">
              <tr class="row-comp-header">
                <td colspan="4"><strong>${comp.sNo}. ${escapeHtml(comp.componentName)}</strong></td>
              </tr>
              <tr class="row-spec">
                <td colspan="4" class="spec-text">
                  Matl: ${escapeHtml(comp.materialName)} &nbsp;|&nbsp; Size: ${escapeHtml(comp.dimensionsText)}<br>
                  Weight: ${escapeHtml(comp.chargeableWeightText)} &nbsp;|&nbsp; Rate: ${escapeHtml(comp.rateText)}
                </td>
              </tr>
              <tr class="row-item">
                <td class="item-name">Material</td>
                <td class="text-end">${comp.materialUnitPrice !== null ? formatNumber(comp.materialUnitPrice) : ''}</td>
                <td class="text-center">${comp.materialQuantity !== null ? comp.materialQuantity : ''}</td>
                <td class="text-end">${formatNumber(comp.materialCost)}</td>
              </tr>
            `;

            comp.operations.forEach(op => {
                html += `
              <tr class="row-item">
                <td class="item-name">${escapeHtml(op.label)}</td>
                <td class="text-end">${op.unitPrice !== null ? formatNumber(op.unitPrice) : ''}</td>
                <td class="text-center">${op.quantity !== null ? op.quantity : ''}</td>
                <td class="text-end">${formatNumber(op.total)}</td>
              </tr>
                `;
            });

            html += `
              <tr class="row-subtotal">
                <td colspan="3"><strong>Subtotal — ${escapeHtml(comp.componentName)}</strong></td>
                <td class="text-end"><strong>${formatNumber(comp.subtotal)}</strong></td>
              </tr>
            </tbody>
            `;
        });

        // General / Unlinked Operations
        if (norm.unlinkedOperations.length > 0) {
            html += `
            <tbody class="print-comp-group">
              <tr class="row-section-header">
                <td colspan="4"><strong>GENERAL / BATCH OPERATIONS</strong></td>
              </tr>
            `;
            norm.unlinkedOperations.forEach(op => {
                html += `
              <tr class="row-item">
                <td class="item-name">${escapeHtml(op.label)}</td>
                <td class="text-end"></td>
                <td class="text-center"></td>
                <td class="text-end">${formatNumber(op.total)}</td>
              </tr>
                `;
            });
            html += `</tbody>`;
        }

        // Accessories (empty rows already excluded)
        if (norm.accessories.length > 0) {
            html += `
            <tbody class="print-comp-group">
              <tr class="row-section-header">
                <td colspan="4"><strong>ACCESSORIES &amp; BOUGHT-OUT ITEMS</strong></td>
              </tr>
            `;
            norm.accessories.forEach(acc => {
                html += `
              <tr class="row-item">
                <td class="item-name">${escapeHtml(acc.description)}</td>
                <td class="text-end">${acc.unitPrice !== null ? formatNumber(acc.unitPrice) : ''}</td>
                <td class="text-center">${acc.quantity !== null ? acc.quantity : ''}</td>
                <td class="text-end">${formatNumber(acc.total)}</td>
              </tr>
                `;
            });
            html += `
              <tr class="row-subtotal">
                <td colspan="3"><strong>Subtotal — Accessories &amp; Bought-outs</strong></td>
                <td class="text-end"><strong>${formatNumber(norm.accessoriesSubtotal)}</strong></td>
              </tr>
            </tbody>
            `;
        }

        html += `</table>`;

        // Commercial Summary + Footer kept together in one unbreakable block
        html += `
          <div class="print-summary-and-footer">
            <table class="print-table print-summary-table">
              <colgroup>
                <col style="width: 50%;">
                <col style="width: 17%;">
                <col style="width: 13%;">
                <col style="width: 20%;">
              </colgroup>
              <tbody>
                <tr class="row-summary-divider">
                  <td colspan="3" class="text-end"><strong>Total Manufacturing Cost:</strong></td>
                  <td class="text-end"><strong>${formatNumber(comm.manufacturingCost)}</strong></td>
                </tr>
                <tr>
                  <td colspan="3" class="text-end">${escapeHtml(comm.pricingLabel)}</td>
                  <td class="text-end">${formatNumber(comm.profitAmount)}</td>
                </tr>
                <tr>
                  <td colspan="3" class="text-end"><strong>${comm.hasDiscount ? 'Selling Price (Pre-Discount):' : 'Selling Price:'}</strong></td>
                  <td class="text-end"><strong>${formatNumber(comm.sellingPriceBeforeDiscount)}</strong></td>
                </tr>
        `;

        if (comm.hasDiscount) {
            html += `
                <tr>
                  <td colspan="3" class="text-end text-danger">Discount (${comm.discountType === 'PERCENT' ? comm.discountValue + '%' : 'Flat'}):</td>
                  <td class="text-end text-danger">-${formatNumber(comm.discountAmount)}</td>
                </tr>
                <tr>
                  <td colspan="3" class="text-end"><strong>Subtotal After Discount:</strong></td>
                  <td class="text-end"><strong>${formatNumber(comm.sellingPriceAfterDiscount)}</strong></td>
                </tr>
            `;
        }

        if (comm.gstMode === 'APPLIED' || comm.gstMode === 'ZERO_RATED') {
            html += `
                <tr>
                  <td colspan="3" class="text-end">GST (${comm.gstRate}%):</td>
                  <td class="text-end">${formatNumber(comm.gstAmount)}</td>
                </tr>
            `;
        } else {
            html += `
                <tr>
                  <td colspan="4" class="text-end" style="font-style: italic; color: #475569; font-size: 8pt;">GST: Extra as applicable (Quotation excludes GST)</td>
                </tr>
            `;
        }

        const pdfTotalLabel = comm.gstMode === 'APPLIED'
            ? 'FINAL QUOTE TOTAL (Incl. GST):'
            : (comm.gstMode === 'ZERO_RATED' ? 'FINAL QUOTE TOTAL (Incl. 0% GST):' : 'QUOTE TOTAL (Excl. GST):');

        html += `
                <tr class="row-final-total">
                  <td colspan="3" class="text-end"><strong>${pdfTotalLabel}</strong></td>
                  <td class="text-end"><strong>${formatNumber(comm.finalAmount)}</strong></td>
                </tr>
              </tbody>
            </table>

            <div class="print-footer-banner">
              <img src="./assets/nsp-footer.png" alt="NSP Engineering Products" class="print-footer-img">
            </div>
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
                    const hasData = parsed.state.materials.some(m =>
                        Boolean((m.componentName && m.componentName.trim()) ||
                        (m.pricePerKg !== null && m.pricePerKg !== undefined && m.pricePerKg !== '') ||
                        (m.dimensions && Object.values(m.dimensions).some(v => v !== null && v !== undefined && v !== '')))
                    );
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
            elements.gstRateInput.value = (state.pricing.gstRate !== null && state.pricing.gstRate !== undefined) ? state.pricing.gstRate : '';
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
     * Generates official company quotation using ExcelJS with loading state,
     * duplicate-request guard, and explicit error reporting.
     */
    async function exportToExcel() {
        if (isExportingExcel) {
            return;
        }

        const btn = elements.btnExportExcel;
        const originalHtml = btn ? btn.innerHTML : '';

        isExportingExcel = true;
        if (btn) {
            btn.disabled = true;
            btn.innerHTML = 'Preparing Excel...';
        }

        try {
            syncStateFromInputs();
            const batch = Core.calculateEntireBatch({
                materials: state.materials,
                operations: state.operations,
                accessories: state.accessories,
                pricing: state.pricing
            });

            const hasValidMaterials = batch.materials.some(m => m.calc && m.calc.isValid);
            if (batch.hasInvalidRows || !hasValidMaterials) {
                const msg = batch.invalidReasons.length > 0
                    ? `Cannot export Excel: ${batch.invalidReasons[0]}`
                    : 'Cannot export Excel: Please enter at least one valid material row.';
                if (elements.validationBanner && elements.validationBannerText) {
                    elements.validationBanner.className = 'notification-banner danger';
                    elements.validationBanner.style.display = 'flex';
                    elements.validationBannerText.textContent = msg;
                }
                alert(msg);
                return;
            }

            if (typeof NspExcelQuotation === 'undefined' || typeof ExcelJS === 'undefined') {
                throw new Error('ExcelJS export engine is unavailable or failed to load.');
            }

            await NspExcelQuotation.downloadQuotationExcel(state, batch);
        } catch (err) {
            console.error('Excel export failed:', err);
            const errMsg = `Excel export failed: ${err && err.message ? err.message : 'Unexpected error while generating workbook.'}`;
            if (elements.validationBanner && elements.validationBannerText) {
                elements.validationBanner.className = 'notification-banner danger';
                elements.validationBanner.style.display = 'flex';
                elements.validationBannerText.textContent = errMsg;
            }
            alert(errMsg);
        } finally {
            isExportingExcel = false;
            if (btn) {
                btn.innerHTML = originalHtml;
            }
            recalculate();
        }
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
        const rawGstVal = rawPricing.gstRate;
        const gst = (rawGstVal !== null && rawGstVal !== undefined && rawGstVal !== '') ? parseFloat(rawGstVal) : null;

        clean.pricing = {
            pricingMethod: rawPricing.pricingMethod === 'MARKUP' ? 'MARKUP' : 'MARGIN',
            marginOrMarkupPercentage: (!isNaN(percentage) && percentage >= 0 && percentage < 100) ? percentage : 18,
            discountType: rawPricing.discountType === 'PERCENT' ? 'PERCENT' : 'AMOUNT',
            discountValue: (!isNaN(discountVal) && discountVal >= 0) ? discountVal : 0,
            gstRate: (gst !== null && !isNaN(gst) && gst >= 0) ? gst : null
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

        isExportingExcel = false;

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
            gstRate: null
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

        function addMaterialRow() {
            const newMat = {
                id: nextId('mat'),
                componentName: '',
                materialName: 'Mild Steel',
                densityKgM3: 7850,
                shape: 'Flat Plate',
                dimensions: {},
                quantity: 1,
                pricePerKg: null,
                weightPolicy: 'exact'
            };
            state.materials.push(newMat);
            renderMaterialsTable();
            recalculate();
            const tr = document.getElementById(`mat_tr_${newMat.id}`);
            if (tr) {
                tr.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
                const input = tr.querySelector('.comp-name-input');
                if (input) input.focus();
            }
        }

        function duplicateLastMaterialRow() {
            if (state.materials.length === 0) {
                addMaterialRow();
                return;
            }
            const lastMat = state.materials[state.materials.length - 1];
            const copy = JSON.parse(JSON.stringify(lastMat));
            copy.id = nextId('mat');
            state.materials.push(copy);
            renderMaterialsTable();
            recalculate();
            const tr = document.getElementById(`mat_tr_${copy.id}`);
            if (tr) {
                tr.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
                const input = tr.querySelector('.comp-name-input');
                if (input) {
                    input.focus();
                    if (input.select) input.select();
                }
            }
        }

        function addOperationRow() {
            const compNames = getComponentNames();
            let defaultComp = '';
            if (state.operations.length > 0) {
                const lastOpComp = (state.operations[state.operations.length - 1].componentName || '').trim();
                if (lastOpComp && compNames.includes(lastOpComp)) {
                    defaultComp = lastOpComp;
                }
            } else if (compNames.length > 0) {
                defaultComp = compNames[compNames.length - 1];
            }

            const newOp = {
                id: nextId('op'),
                componentName: defaultComp,
                operationName: 'Rough Machining',
                method: 'FIXED',
                scope: 'BATCH',
                hours: null,
                rate: null
            };
            state.operations.push(newOp);
            renderOperationsTable();
            recalculate();
            const tr = document.getElementById(`op_tr_${newOp.id}`);
            if (tr) {
                tr.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
                const sel = tr.querySelector('.op-name-select');
                if (sel) sel.focus();
            }
        }

        function duplicateLastOperationRow() {
            if (state.operations.length === 0) {
                addOperationRow();
                return;
            }
            const lastOp = state.operations[state.operations.length - 1];
            const copy = JSON.parse(JSON.stringify(lastOp));
            copy.id = nextId('op');
            state.operations.push(copy);
            renderOperationsTable();
            recalculate();
            const tr = document.getElementById(`op_tr_${copy.id}`);
            if (tr) {
                tr.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
                const sel = tr.querySelector('.op-name-select');
                if (sel) sel.focus();
            }
        }

        function addAccessoryRow() {
            const newAcc = {
                id: nextId('acc'),
                description: '',
                quantity: 1,
                unitPrice: null,
                isFixedAmount: false,
                totalAmount: null
            };
            state.accessories.push(newAcc);
            renderAccessoriesTable();
            recalculate();
            const tr = document.getElementById(`acc_tr_${newAcc.id}`);
            if (tr) {
                tr.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
                const input = tr.querySelector('.acc-desc-input');
                if (input) input.focus();
            }
        }

        elements.btnAddMaterialRow.addEventListener('click', addMaterialRow);
        if (elements.btnAddMaterialRowBottom) {
            elements.btnAddMaterialRowBottom.addEventListener('click', addMaterialRow);
        }
        if (elements.btnDuplicateLastMaterialRow) {
            elements.btnDuplicateLastMaterialRow.addEventListener('click', duplicateLastMaterialRow);
        }

        elements.btnAddOperationRow.addEventListener('click', addOperationRow);
        if (elements.btnAddOperationRowBottom) {
            elements.btnAddOperationRowBottom.addEventListener('click', addOperationRow);
        }
        if (elements.btnDuplicateLastOperationRow) {
            elements.btnDuplicateLastOperationRow.addEventListener('click', duplicateLastOperationRow);
        }

        elements.btnAddAccessoryRow.addEventListener('click', addAccessoryRow);
        if (elements.btnAddAccessoryRowBottom) {
            elements.btnAddAccessoryRowBottom.addEventListener('click', addAccessoryRow);
        }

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

        function handleCalculateAllInPlace() {
            const savedX = window.scrollX;
            const savedY = window.scrollY;
            recalculate();
            window.scrollTo(savedX, savedY);
        }

        elements.btnCalculateAll.addEventListener('click', handleCalculateAllInPlace);
        if (elements.btnCalculateAllBottom) {
            elements.btnCalculateAllBottom.addEventListener('click', handleCalculateAllInPlace);
        }

        function hasExistingCalculationData() {
            syncStateFromInputs();
            const j = state.jobInfo;
            const hasJobText = Boolean(
                (j.productName && j.productName.trim()) ||
                (j.productCode && j.productCode.trim()) ||
                (j.customerName && j.customerName.trim()) ||
                (j.customerAddress && j.customerAddress.trim()) ||
                (j.kindAttention && j.kindAttention.trim()) ||
                (j.referenceNumber && j.referenceNumber.trim()) ||
                (j.hsnCode && j.hsnCode.trim()) ||
                (j.description && j.description.trim())
            );
            const hasMatData = state.materials.some(m =>
                Boolean((m.componentName && m.componentName.trim()) ||
                (m.pricePerKg !== null && m.pricePerKg !== undefined && m.pricePerKg !== '') ||
                (m.dimensions && Object.values(m.dimensions).some(v => v !== null && v !== undefined && v !== '')))
            );
            const hasOpData = state.operations.some(o =>
                Boolean((o.rate !== null && o.rate !== undefined && o.rate !== '') ||
                (o.hours !== null && o.hours !== undefined && o.hours !== ''))
            );
            const hasAccData = state.accessories.some(a =>
                Boolean((a.description && a.description.trim()) ||
                (a.unitPrice !== null && a.unitPrice !== undefined && a.unitPrice !== '') ||
                (a.totalAmount !== null && a.totalAmount !== undefined && a.totalAmount !== ''))
            );
            return hasJobText || hasMatData || hasOpData || hasAccData;
        }

        // Load Fictional Demonstration Sample
        elements.btnLoadDemoSample.addEventListener('click', function () {
            if (hasExistingCalculationData()) {
                if (!confirm('Replace your current calculation with the demonstration dataset? Unsaved changes will be lost.')) {
                    return;
                }
            }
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
        if (elements.btnStickyPrint) {
            elements.btnStickyPrint.addEventListener('click', function () {
                window.print();
            });
        }
        if (elements.btnPrintFromPreview) {
            elements.btnPrintFromPreview.addEventListener('click', function () {
                window.print();
            });
        }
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
        // Check if an existing draft exists from a previous session BEFORE initial recalculate overwrites it
        checkExistingDraft();
        recalculate({ skipSave: true });
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    } else {
        init();
    }

})();
