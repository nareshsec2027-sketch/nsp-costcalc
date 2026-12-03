/**
 * NSP CostCalc - Core Engineering Calculation Engine
 * NSP Engineering Products
 *
 * Formulas, validation rules, density table, and pricing logic.
 * Independent pure JS module, testable in Node.js and browser.
 * Contains no proprietary company quotation data or confidential pricing.
 */

(function (root, factory) {
    if (typeof define === 'function' && define.amd) {
        define([], factory);
    } else if (typeof module === 'object' && module.exports) {
        module.exports = factory();
    } else {
        root.NSPCostCalcCore = factory();
    }
}(typeof self !== 'undefined' ? self : this, function () {

    // Default engineering materials with densities in kg/m³
    const DEFAULT_MATERIALS = [
        { id: 'ms', name: 'Mild Steel', density: 7850 },
        { id: 'ss', name: 'Stainless Steel', density: 8000 },
        { id: 'al', name: 'Aluminium', density: 2700 },
        { id: 'cu', name: 'Copper', density: 8960 },
        { id: 'brass', name: 'Brass', density: 8500 },
        { id: 'ci', name: 'Cast Iron', density: 7200 },
        { id: 'c45', name: 'C45', density: 7850 }
    ];

    // Supported shapes and required dimensions in mm
    const SHAPE_DEFINITIONS = {
        'Round Bar': {
            fields: [
                { key: 'diameter', label: 'Diameter (d)', unit: 'mm' },
                { key: 'length', label: 'Length (L)', unit: 'mm' }
            ]
        },
        'Square Bar': {
            fields: [
                { key: 'width', label: 'Width (w)', unit: 'mm' },
                { key: 'length', label: 'Length (L)', unit: 'mm' }
            ]
        },
        'Rectangular Bar': {
            fields: [
                { key: 'width', label: 'Width (w)', unit: 'mm' },
                { key: 'height', label: 'Height (h)', unit: 'mm' },
                { key: 'length', label: 'Length (L)', unit: 'mm' }
            ]
        },
        'Flat Plate': {
            fields: [
                { key: 'length', label: 'Length (L)', unit: 'mm' },
                { key: 'width', label: 'Width (w)', unit: 'mm' },
                { key: 'thickness', label: 'Thickness (t)', unit: 'mm' }
            ]
        },
        'Circular Plate': {
            fields: [
                { key: 'diameter', label: 'Diameter (d)', unit: 'mm' },
                { key: 'thickness', label: 'Thickness (t)', unit: 'mm' }
            ]
        },
        'Hollow Round Pipe': {
            fields: [
                { key: 'outer_diameter', label: 'Outer Dia (OD)', unit: 'mm' },
                { key: 'wall_thickness', label: 'Wall Thk (t)', unit: 'mm' },
                { key: 'length', label: 'Length (L)', unit: 'mm' }
            ]
        },
        'Square Hollow Section': {
            fields: [
                { key: 'outer_width', label: 'Outer Width (W)', unit: 'mm' },
                { key: 'wall_thickness', label: 'Wall Thk (t)', unit: 'mm' },
                { key: 'length', label: 'Length (L)', unit: 'mm' }
            ]
        },
        'Rectangular Hollow Section': {
            fields: [
                { key: 'outer_width', label: 'Outer Width (W)', unit: 'mm' },
                { key: 'outer_height', label: 'Outer Height (H)', unit: 'mm' },
                { key: 'wall_thickness', label: 'Wall Thk (t)', unit: 'mm' },
                { key: 'length', label: 'Length (L)', unit: 'mm' }
            ]
        }
    };

    const COMMON_OPERATIONS = [
        'Gas Cutting',
        'Rough Machining',
        'Surface Grinding',
        'VMC Machining',
        'CNC Turning',
        'Milling',
        'Drilling',
        'Chamfering',
        'Assembly'
    ];

    /**
     * Helper to parse float safely
     */
    function parsePositiveNumber(val) {
        if (val === null || val === undefined || val === '') return null;
        const num = parseFloat(val);
        if (isNaN(num) || !isFinite(num) || num <= 0) return null;
        return num;
    }

    function parseNonNegativeNumber(val) {
        if (val === null || val === undefined || val === '') return null;
        const num = parseFloat(val);
        if (isNaN(num) || !isFinite(num) || num < 0) return null;
        return num;
    }

    function parsePositiveInteger(val) {
        if (val === null || val === undefined || val === '') return null;
        const num = Number(val);
        if (!Number.isInteger(num) || num <= 0) return null;
        return num;
    }

    /**
     * Volume calculation in mm³
     */
    function calculateVolumeMm3(shape, dims) {
        dims = dims || {};
        switch (shape) {
            case 'Round Bar': {
                const d = parsePositiveNumber(dims.diameter);
                const l = parsePositiveNumber(dims.length);
                if (!d || !l) return { error: 'Diameter and Length must be positive numbers.' };
                const vol = (Math.PI * Math.pow(d, 2) * l) / 4;
                return { volumeMm3: vol };
            }
            case 'Square Bar': {
                const w = parsePositiveNumber(dims.width);
                const l = parsePositiveNumber(dims.length);
                if (!w || !l) return { error: 'Width and Length must be positive numbers.' };
                const vol = Math.pow(w, 2) * l;
                return { volumeMm3: vol };
            }
            case 'Rectangular Bar': {
                const w = parsePositiveNumber(dims.width);
                const h = parsePositiveNumber(dims.height);
                const l = parsePositiveNumber(dims.length);
                if (!w || !h || !l) return { error: 'Width, Height, and Length must be positive numbers.' };
                const vol = w * h * l;
                return { volumeMm3: vol };
            }
            case 'Flat Plate': {
                const l = parsePositiveNumber(dims.length);
                const w = parsePositiveNumber(dims.width);
                const t = parsePositiveNumber(dims.thickness);
                if (!l || !w || !t) return { error: 'Length, Width, and Thickness must be positive numbers.' };
                const vol = l * w * t;
                return { volumeMm3: vol };
            }
            case 'Circular Plate': {
                const d = parsePositiveNumber(dims.diameter);
                const t = parsePositiveNumber(dims.thickness);
                if (!d || !t) return { error: 'Diameter and Thickness must be positive numbers.' };
                const vol = (Math.PI * Math.pow(d, 2) * t) / 4;
                return { volumeMm3: vol };
            }
            case 'Hollow Round Pipe': {
                const od = parsePositiveNumber(dims.outer_diameter);
                const t = parsePositiveNumber(dims.wall_thickness);
                const l = parsePositiveNumber(dims.length);
                if (!od || !t || !l) return { error: 'Outer Diameter, Wall Thickness, and Length must be positive numbers.' };
                if (t >= od / 2) {
                    return { error: 'Wall thickness must be less than half of outer diameter (OD/2).' };
                }
                const id = od - 2 * t;
                const vol = (Math.PI * (Math.pow(od, 2) - Math.pow(id, 2)) * l) / 4;
                return { volumeMm3: vol, innerDiameter: id };
            }
            case 'Square Hollow Section': {
                const ow = parsePositiveNumber(dims.outer_width);
                const t = parsePositiveNumber(dims.wall_thickness);
                const l = parsePositiveNumber(dims.length);
                if (!ow || !t || !l) return { error: 'Outer Width, Wall Thickness, and Length must be positive numbers.' };
                if (t >= ow / 2) {
                    return { error: 'Wall thickness must be less than half of outer width (OW/2).' };
                }
                const innerWidth = ow - 2 * t;
                const vol = (Math.pow(ow, 2) - Math.pow(innerWidth, 2)) * l;
                return { volumeMm3: vol, innerWidth: innerWidth };
            }
            case 'Rectangular Hollow Section': {
                const ow = parsePositiveNumber(dims.outer_width);
                const oh = parsePositiveNumber(dims.outer_height);
                const t = parsePositiveNumber(dims.wall_thickness);
                const l = parsePositiveNumber(dims.length);
                if (!ow || !oh || !t || !l) return { error: 'Outer Width, Outer Height, Wall Thickness, and Length must be positive numbers.' };
                if (t >= ow / 2 || t >= oh / 2) {
                    return { error: 'Wall thickness must be less than half of outer width and height.' };
                }
                const innerWidth = ow - 2 * t;
                const innerHeight = oh - 2 * t;
                const vol = (ow * oh - innerWidth * innerHeight) * l;
                return { volumeMm3: vol, innerWidth: innerWidth, innerHeight: innerHeight };
            }
            default:
                return { error: `Unsupported shape: ${shape}` };
        }
    }

    /**
     * Check if a row is completely blank (initial unedited state)
     */
    function isBlankRow(row) {
        if (!row) return true;
        const hasDims = row.dimensions && Object.values(row.dimensions).some(v => v !== null && v !== undefined && v !== '');
        const hasPrice = row.pricePerKg !== null && row.pricePerKg !== undefined && row.pricePerKg !== '';
        const hasCompName = !!(row.componentName && row.componentName.trim());
        return !hasDims && !hasPrice && !hasCompName;
    }

    /**
     * Calculate row material values
     */
    function calculateMaterialRow(row) {
        const result = {
            isValid: false,
            isBlank: false,
            errors: [],
            volumeMm3: 0,
            volumeM3: 0,
            unitWeightKg: 0,
            totalExactWeightKg: 0,
            chargeableWeightKg: 0,
            materialCost: 0,
            densityKgM3: 0,
            quantity: 0,
            pricePerKg: 0
        };

        if (!row) {
            result.errors.push('Row data is missing.');
            return result;
        }

        if (isBlankRow(row)) {
            result.isBlank = true;
            result.isValid = false;
            return result;
        }

        // Density
        const density = parsePositiveNumber(row.densityKgM3);
        if (!density) {
            result.errors.push('Density must be a positive number (kg/m³).');
        } else {
            result.densityKgM3 = density;
        }

        // Quantity (must be integer >= 1)
        const qty = parsePositiveInteger(row.quantity);
        if (!qty) {
            result.errors.push('Quantity must be a positive whole number (integer >= 1).');
        } else {
            result.quantity = qty;
        }

        // Price per kg (non-negative)
        const price = parseNonNegativeNumber(row.pricePerKg);
        if (price === null) {
            result.errors.push('Price per kg must be entered.');
        } else {
            result.pricePerKg = price;
        }

        // Shape & Volume
        const volResult = calculateVolumeMm3(row.shape, row.dimensions);
        if (volResult.error) {
            result.errors.push(volResult.error);
        } else {
            result.volumeMm3 = volResult.volumeMm3;
            // 1 m³ = 1,000,000,000 mm³
            result.volumeM3 = volResult.volumeMm3 / 1000000000;
        }

        if (result.errors.length > 0) {
            result.isValid = false;
            return result;
        }

        // Weights
        result.unitWeightKg = result.volumeM3 * result.densityKgM3;
        result.totalExactWeightKg = result.unitWeightKg * result.quantity;

        // Chargeable weight option
        const policy = row.weightPolicy || 'exact';
        switch (policy) {
            case 'nearest_kg':
                result.chargeableWeightKg = Math.round(result.totalExactWeightKg);
                break;
            case 'round_up_kg':
                result.chargeableWeightKg = Math.ceil(result.totalExactWeightKg);
                break;
            case 'manual': {
                const manualWt = parsePositiveNumber(row.manualChargeableWeight);
                if (!manualWt) {
                    result.errors.push('Manual chargeable weight must be a positive number.');
                    result.isValid = false;
                    return result;
                }
                result.chargeableWeightKg = manualWt;
                break;
            }
            case 'exact':
            default:
                result.chargeableWeightKg = result.totalExactWeightKg;
                break;
        }

        // Material Cost = Chargeable Weight * Price per kg
        result.materialCost = result.chargeableWeightKg * result.pricePerKg;
        result.isValid = true;
        return result;
    }

    /**
     * Calculate manufacturing operation cost
     */
    function calculateOperation(op, linkedMaterialQty = 1) {
        const result = {
            isValid: false,
            isBlank: false,
            errors: [],
            cost: 0,
            method: op.method || 'FIXED',
            scope: op.scope || 'BATCH',
            multiplier: 1
        };

        if (!op || (!op.rate && op.rate !== 0 && !op.hours && !op.operationName)) {
            result.isBlank = true;
            result.isValid = false;
            return result;
        }

        const qtyMultiplier = result.scope === 'PER_PIECE' ? Math.max(1, linkedMaterialQty) : 1;
        result.multiplier = qtyMultiplier;

        if (result.method === 'HOURLY') {
            const hours = parsePositiveNumber(op.hours);
            const rate = parseNonNegativeNumber(op.rate);
            if (hours === null) {
                result.errors.push('Hours must be entered.');
            }
            if (rate === null) {
                result.errors.push('Hourly rate must be entered.');
            }
            if (result.errors.length === 0) {
                result.cost = hours * rate * qtyMultiplier;
                result.isValid = true;
            }
        } else {
            // FIXED method
            const rate = parseNonNegativeNumber(op.rate);
            if (rate === null) {
                result.errors.push('Fixed charge must be entered.');
            } else {
                result.cost = rate * qtyMultiplier;
                result.isValid = true;
            }
        }

        return result;
    }

    /**
     * Calculate accessory / additional expense
     */
    function calculateAccessory(item) {
        const result = {
            isValid: false,
            isBlank: false,
            errors: [],
            amount: 0,
            quantity: 1,
            unitPrice: 0,
            isFixedAmount: !!item.isFixedAmount
        };

        if (!item || (!item.description && !item.unitPrice && !item.totalAmount)) {
            result.isBlank = true;
            result.isValid = false;
            return result;
        }

        if (item.isFixedAmount) {
            const amount = parseNonNegativeNumber(item.totalAmount !== undefined ? item.totalAmount : item.unitPrice);
            if (amount === null) {
                result.errors.push('Amount must be entered.');
            } else {
                result.amount = amount;
                result.isValid = true;
            }
        } else {
            const qty = parsePositiveInteger(item.quantity);
            const price = parseNonNegativeNumber(item.unitPrice);
            if (qty === null) {
                result.errors.push('Quantity must be an integer >= 1.');
            }
            if (price === null) {
                result.errors.push('Unit price must be entered.');
            }
            if (result.errors.length === 0) {
                result.quantity = qty;
                result.unitPrice = price;
                result.amount = qty * price;
                result.isValid = true;
            }
        }

        return result;
    }

    /**
     * Financial integer-paisa currency rounding helper (2 decimal places)
     */
    function roundPaisa(val) {
        return Math.round((Number(val) || 0) * 100) / 100;
    }

    /**
     * Commercial pricing calculation: Profit Margin vs Markup
     * Implements consistent 2-decimal currency rounding at every stage
     * so Taxable Amount + GST Amount strictly equals Final Payable Amount without paisa drift.
     */
    function calculateCommercialPricing(manufacturingCost, pricingOptions) {
        pricingOptions = pricingOptions || {};
        const method = pricingOptions.pricingMethod || 'MARGIN';
        const percentage = parseNonNegativeNumber(pricingOptions.marginOrMarkupPercentage) || 0;
        const discountType = pricingOptions.discountType || 'AMOUNT';
        const discountValue = parseNonNegativeNumber(pricingOptions.discountValue) || 0;
        const gstRate = parseNonNegativeNumber(pricingOptions.gstRate) || 0;

        const mfgCost = roundPaisa(manufacturingCost);
        let sellingPriceBeforeDiscount = 0;
        let profitAmount = 0;

        if (method === 'MARGIN') {
            if (percentage >= 100) {
                throw new Error('Profit margin percentage must be less than 100%.');
            }
            const preDiscountUnrounded = mfgCost / (1 - percentage / 100);
            profitAmount = roundPaisa(preDiscountUnrounded - mfgCost);
            sellingPriceBeforeDiscount = roundPaisa(mfgCost + profitAmount);
        } else {
            profitAmount = roundPaisa(mfgCost * (percentage / 100));
            sellingPriceBeforeDiscount = roundPaisa(mfgCost + profitAmount);
        }

        let discountAmount = 0;
        if (discountType === 'PERCENT') {
            discountAmount = roundPaisa(sellingPriceBeforeDiscount * (Math.min(100, discountValue) / 100));
        } else {
            discountAmount = roundPaisa(Math.min(sellingPriceBeforeDiscount, discountValue));
        }

        const sellingPriceAfterDiscount = roundPaisa(Math.max(0, sellingPriceBeforeDiscount - discountAmount));
        const gstAmount = roundPaisa(sellingPriceAfterDiscount * (gstRate / 100));
        const finalAmount = roundPaisa(sellingPriceAfterDiscount + gstAmount);

        return {
            manufacturingCost: mfgCost,
            pricingMethod: method,
            percentage,
            profitAmount,
            sellingPriceBeforeDiscount,
            discountType,
            discountValue,
            discountAmount,
            sellingPriceAfterDiscount,
            gstRate,
            gstAmount,
            finalAmount
        };
    }

    /**
     * Complete calculation batch reconciliation
     */
    function calculateEntireBatch(data) {
        data = data || {};
        const materials = data.materials || [];
        const operations = data.operations || [];
        const accessories = data.accessories || [];
        const pricing = data.pricing || {};

        const result = {
            hasInvalidRows: false,
            hasIncompleteRows: false,
            invalidReasons: [],
            materials: [],
            operations: [],
            accessories: [],
            componentBreakdowns: {},
            totalExactWeightKg: 0,
            totalChargeableWeightKg: 0,
            totalMaterialCost: 0,
            totalMachiningCost: 0,
            totalAccessoriesCost: 0,
            totalManufacturingCost: 0,
            commercial: null
        };

        // 1. Process materials
        materials.forEach((matRow, idx) => {
            const calc = calculateMaterialRow(matRow);
            const compName = (matRow.componentName || '').trim() || `Item ${idx + 1}`;
            
            result.materials.push({
                sNo: idx + 1,
                id: matRow.id,
                componentName: compName,
                materialName: matRow.materialName || 'Custom Material',
                densityKgM3: matRow.densityKgM3,
                shape: matRow.shape,
                dimensions: matRow.dimensions,
                quantity: matRow.quantity,
                pricePerKg: matRow.pricePerKg,
                weightPolicy: matRow.weightPolicy || 'exact',
                manualChargeableWeight: matRow.manualChargeableWeight,
                calc: calc
            });

            if (calc.isBlank) {
                // Blank initial row, not a hard error until other rows calculate
                result.hasIncompleteRows = true;
            } else if (!calc.isValid) {
                result.hasInvalidRows = true;
                result.hasIncompleteRows = true;
                result.invalidReasons.push(`Material Row #${idx + 1} (${compName}): ${calc.errors.join('; ')}`);
            } else {
                result.totalExactWeightKg += calc.totalExactWeightKg;
                result.totalChargeableWeightKg += calc.chargeableWeightKg;
                result.totalMaterialCost += calc.materialCost;

                if (!result.componentBreakdowns[compName]) {
                    result.componentBreakdowns[compName] = {
                        componentName: compName,
                        materialCost: 0,
                        machiningCost: 0,
                        totalWeightKg: 0,
                        chargeableWeightKg: 0,
                        operationsCount: 0,
                        subtotal: 0
                    };
                }
                result.componentBreakdowns[compName].materialCost += calc.materialCost;
                result.componentBreakdowns[compName].totalWeightKg += calc.totalExactWeightKg;
                result.componentBreakdowns[compName].chargeableWeightKg += calc.chargeableWeightKg;
            }
        });

        // 2. Process operations
        operations.forEach((opRow, idx) => {
            const compName = (opRow.componentName || '').trim();
            let compQty = 1;
            if (compName) {
                const linkedMat = materials.find(m => (m.componentName || '').trim() === compName);
                if (linkedMat && linkedMat.quantity) {
                    compQty = parseInt(linkedMat.quantity, 10) || 1;
                }
            }

            const calc = calculateOperation(opRow, compQty);
            result.operations.push({
                sNo: idx + 1,
                id: opRow.id,
                componentName: compName || 'General',
                operationName: opRow.operationName,
                method: opRow.method,
                scope: opRow.scope,
                hours: opRow.hours,
                rate: opRow.rate,
                calc: calc
            });

            if (calc.isBlank) {
                // ignore unedited operation
            } else if (!calc.isValid) {
                result.hasInvalidRows = true;
                result.hasIncompleteRows = true;
                result.invalidReasons.push(`Operation Row #${idx + 1} (${opRow.operationName || 'Unnamed'}): ${calc.errors.join('; ')}`);
            } else {
                result.totalMachiningCost += calc.cost;
                const targetComp = compName || 'General';
                if (!result.componentBreakdowns[targetComp]) {
                    result.componentBreakdowns[targetComp] = {
                        componentName: targetComp,
                        materialCost: 0,
                        machiningCost: 0,
                        totalWeightKg: 0,
                        chargeableWeightKg: 0,
                        operationsCount: 0,
                        subtotal: 0
                    };
                }
                result.componentBreakdowns[targetComp].machiningCost += calc.cost;
                result.componentBreakdowns[targetComp].operationsCount += 1;
            }
        });

        // Sum component subtotals
        for (const k in result.componentBreakdowns) {
            const c = result.componentBreakdowns[k];
            c.materialCost = roundPaisa(c.materialCost);
            c.machiningCost = roundPaisa(c.machiningCost);
            c.subtotal = roundPaisa(c.materialCost + c.machiningCost);
        }

        // 3. Process accessories
        accessories.forEach((accRow, idx) => {
            const calc = calculateAccessory(accRow);
            result.accessories.push({
                sNo: idx + 1,
                id: accRow.id,
                description: accRow.description,
                quantity: accRow.quantity,
                unitPrice: accRow.unitPrice,
                isFixedAmount: accRow.isFixedAmount,
                totalAmount: accRow.totalAmount,
                calc: calc
            });

            if (calc.isBlank) {
                // ignore unedited accessory
            } else if (!calc.isValid) {
                result.hasInvalidRows = true;
                result.hasIncompleteRows = true;
                result.invalidReasons.push(`Accessory Row #${idx + 1} (${accRow.description || 'Unnamed'}): ${calc.errors.join('; ')}`);
            } else {
                result.totalAccessoriesCost += calc.amount;
            }
        });

        // 4. Manufacturing Cost
        result.totalMaterialCost = roundPaisa(result.totalMaterialCost);
        result.totalMachiningCost = roundPaisa(result.totalMachiningCost);
        result.totalAccessoriesCost = roundPaisa(result.totalAccessoriesCost);
        result.totalManufacturingCost = roundPaisa(result.totalMaterialCost + result.totalMachiningCost + result.totalAccessoriesCost);

        // 5. Commercial pricing
        result.commercial = calculateCommercialPricing(result.totalManufacturingCost, pricing);

        return result;
    }

    /**
     * Fictional Demonstration Dataset
     * Mirrors the 100 Ton Press Mould Plate Set structure with fictional
     * customer details and fictional public rates (no proprietary pricing).
     */
    function getDemonstrationTestData() {
        return {
            jobInfo: {
                productName: '100 Ton Press Mould Plate Set',
                productCode: '14062',
                customerName: 'Apex Precision Moulds Pvt. Ltd.',
                customerAddress: 'Plot 24, SIPCOT Industrial Estate, Chennai',
                kindAttention: 'Engineering Manager',
                referenceNumber: 'DEMO-NSP-2026-01',
                hsnCode: '',
                date: new Date().toISOString().split('T')[0],
                description: 'Ø50 Bore | 36 Cavity | 2RT | With Guide Pin & Bush'
            },
            materials: [
                {
                    id: 'demo_mat_1',
                    componentName: 'Bottom Plate',
                    materialName: 'C45',
                    densityKgM3: 7850,
                    shape: 'Flat Plate',
                    dimensions: { length: 430, width: 400, thickness: 25 },
                    quantity: 1,
                    pricePerKg: 105,
                    weightPolicy: 'nearest_kg'
                },
                {
                    id: 'demo_mat_2',
                    componentName: 'Top Plate',
                    materialName: 'C45',
                    densityKgM3: 7850,
                    shape: 'Flat Plate',
                    dimensions: { length: 430, width: 400, thickness: 16 },
                    quantity: 1,
                    pricePerKg: 105,
                    weightPolicy: 'nearest_kg'
                }
            ],
            operations: [
                { id: 'demo_op_1', componentName: 'Bottom Plate', operationName: 'Gas Cutting', method: 'FIXED', scope: 'BATCH', rate: 250 },
                { id: 'demo_op_2', componentName: 'Bottom Plate', operationName: 'Rough Machining', method: 'FIXED', scope: 'BATCH', rate: 1000 },
                { id: 'demo_op_3', componentName: 'Bottom Plate', operationName: 'Surface Grinding', method: 'FIXED', scope: 'BATCH', rate: 1400 },
                { id: 'demo_op_4', componentName: 'Bottom Plate', operationName: 'VMC Machining', method: 'HOURLY', scope: 'BATCH', hours: 12, rate: 350 },
                { id: 'demo_op_5', componentName: 'Bottom Plate', operationName: 'Chamfering Work', method: 'FIXED', scope: 'BATCH', rate: 400 },
                { id: 'demo_op_6', componentName: 'Top Plate', operationName: 'Gas Cutting', method: 'FIXED', scope: 'BATCH', rate: 250 },
                { id: 'demo_op_7', componentName: 'Top Plate', operationName: 'Rough Machining', method: 'FIXED', scope: 'BATCH', rate: 1000 },
                { id: 'demo_op_8', componentName: 'Top Plate', operationName: 'Surface Grinding', method: 'FIXED', scope: 'BATCH', rate: 1400 },
                { id: 'demo_op_9', componentName: 'Top Plate', operationName: 'VMC Machining', method: 'HOURLY', scope: 'BATCH', hours: 10, rate: 350 },
                { id: 'demo_op_10', componentName: 'Top Plate', operationName: 'Chamfering Work', method: 'FIXED', scope: 'BATCH', rate: 400 }
            ],
            accessories: [
                {
                    id: 'demo_acc_1',
                    description: 'Guide Pin & Bush',
                    quantity: 4,
                    unitPrice: 300,
                    isFixedAmount: false
                }
            ],
            pricing: {
                pricingMethod: 'MARKUP',
                marginOrMarkupPercentage: 18,
                discountType: 'AMOUNT',
                discountValue: 0,
                gstRate: null
            }
        };
    }

    /**
     * Normalize Kind Attention field by stripping repeated prefixes
     */
    function normalizeKindAttention(raw) {
        if (!raw) return '';
        let s = String(raw).trim();
        // Strip repeated prefixes like "Kind Attn to :", "Kind Attn:", "Attn:", "Kind Attention:"
        s = s.replace(/^(?:(?:kind\s*)?attn(?:\s*to)?|kind\s*attention)\s*[:\-]*\s*/i, '');
        // Repeat once in case of nested prefixes like "Kind Attn: Kind Attn to :Mr. X"
        s = s.replace(/^(?:(?:kind\s*)?attn(?:\s*to)?|kind\s*attention)\s*[:\-]*\s*/i, '');
        return s.trim();
    }

    /**
     * Build clean Subject line without duplicating product name
     */
    function buildSubjectLine(jobInfo) {
        const info = jobInfo || {};
        const cleanTrailing = (str) => String(str || '').replace(/[:\-\s]+$/, '').trim();
        const prodName = cleanTrailing(info.productName);
        const prodCode = String(info.productCode || '').trim();
        const desc = String(info.description || '').trim();

        let core = '';
        if (prodCode && prodName) {
            const codeLower = prodCode.toLowerCase();
            const nameLower = prodName.toLowerCase();
            if (codeLower.includes(nameLower)) {
                core = prodCode;
            } else if (nameLower.includes(codeLower)) {
                core = prodName;
            } else {
                core = `${prodCode} — ${prodName}`;
            }
        } else {
            core = prodName || prodCode || '';
        }

        if (desc) {
            if (!core) {
                core = desc;
            } else if (!core.toLowerCase().includes(desc.toLowerCase())) {
                core = `${core} — ${desc}`;
            }
        }

        return core ? `Quotation for ${core}` : '';
    }

    /**
     * Format shape dimensions consistently
     */
    function formatShapeDimensions(mat) {
        const d = (mat && mat.dimensions) || {};
        switch (mat && mat.shape) {
            case 'Flat Plate':
            case 'Rectangular Bar':
                return `${d.length || 0} x ${d.width || 0} x ${d.thickness || 0} mm`;
            case 'Round Bar':
                return `Ø${d.diameter || 0} x ${d.length || 0} mm`;
            case 'Square Bar':
                return `${d.width || d.side || 0} x ${d.width || d.side || 0} x ${d.length || 0} mm`;
            case 'Circular Plate':
                return `Ø${d.diameter || 0} x ${d.thickness || 0} mm`;
            case 'Hollow Round Pipe':
                return `OD Ø${d.outer_diameter || 0} x Wall ${d.wall_thickness || 0} x ${d.length || 0} mm`;
            case 'Square Hollow Section':
                return `${d.outer_width || 0} x ${d.outer_width || 0} x ${d.wall_thickness || 0} thk x ${d.length || 0} mm`;
            case 'Rectangular Hollow Section':
                return `${d.outer_width || 0} x ${d.outer_height || 0} x ${d.wall_thickness || 0} thk x ${d.length || 0} mm`;
            default:
                return Object.entries(d).map(([k, v]) => `${k}:${v}`).join(' x ') + ' mm';
        }
    }

    function formatWeightCompact(kg) {
        const num = Number(kg) || 0;
        if (Math.abs(num - Math.round(num)) < 1e-6) {
            return `${Math.round(num)} kg`;
        }
        return `${parseFloat(num.toFixed(3))} kg`;
    }

    function formatRateCompact(rate) {
        const num = Number(rate) || 0;
        if (Math.abs(num - Math.round(num)) < 1e-6) {
            return `Rs. ${Math.round(num)}/kg`;
        }
        return `Rs. ${num.toFixed(2)}/kg`;
    }

    function formatHoursCompact(hours) {
        const num = Number(hours) || 0;
        if (Math.abs(num - Math.round(num)) < 1e-6) {
            return `${Math.round(num)}`;
        }
        return `${parseFloat(num.toFixed(2))}`;
    }

    function formatDisplayDate(dateStr) {
        if (!dateStr) return '';
        if (String(dateStr).includes('-')) {
            const parts = String(dateStr).split('-');
            if (parts.length === 3) return `${parts[2]}.${parts[1]}.${parts[0]}`;
        }
        return String(dateStr);
    }

    /**
     * Build a shared normalized quotation snapshot for both Excel and PDF exporters.
     * Excludes completely blank unused rows, normalizes labels, and ensures
     * identical line items, descriptions, and commercial totals across formats.
     */
    function buildNormalizedQuotation(state, batch) {
        const jobInfo = (state && state.jobInfo) || {};
        const calcBatch = batch || calculateEntireBatch(state || {});

        const customerName = String(jobInfo.customerName || '').trim() || 'Customer';
        const customerAddress = String(jobInfo.customerAddress || '').trim();
        const kindAttention = normalizeKindAttention(jobInfo.kindAttention);
        const quoteNo = String(jobInfo.referenceNumber || '').trim() || 'NSP-QUO-001';
        const quoteDate = formatDisplayDate(jobInfo.date) || formatDisplayDate(new Date().toISOString().split('T')[0]);
        const hsnCode = String(jobInfo.hsnCode || '').trim();
        const productCode = String(jobInfo.productCode || '').trim();
        const productName = String(jobInfo.productName || '').trim();
        const subjectLine = buildSubjectLine(jobInfo);

        // Filter out completely blank material rows
        const validMaterials = (calcBatch.materials || []).filter(m => m && m.calc && !m.calc.isBlank && m.calc.isValid);
        // Filter out completely blank operation rows
        const validOperations = (calcBatch.operations || []).filter(o => o && o.calc && !o.calc.isBlank && o.calc.isValid);
        // Filter out completely blank accessory rows (keep valid zero-cost named accessories)
        const validAccessories = (calcBatch.accessories || []).filter(a => a && a.calc && !a.calc.isBlank && a.calc.isValid);

        const matchedOpIds = new Set();
        const components = validMaterials.map((mat, idx) => {
            const rawCompName = (mat.componentName || '').trim() || `Component ${idx + 1}`;
            const displayCompName = rawCompName.replace(/[:\-\s]+$/, '').trim() || `Component ${idx + 1}`;
            const matQty = mat.quantity || 1;
            const totalMatCost = roundPaisa(mat.calc.materialCost);
            const unitMatPrice = matQty > 1 ? roundPaisa(totalMatCost / matQty) : null;

            const compOps = validOperations.filter(o => {
                const opComp = (o.componentName || '').trim().toLowerCase();
                if (opComp && opComp === rawCompName.toLowerCase()) {
                    matchedOpIds.add(o.id);
                    return true;
                }
                return false;
            });

            const opsList = compOps.map(op => {
                const isPerPiece = op.scope === 'PER_PIECE';
                const opQty = (isPerPiece && matQty > 1) ? matQty : null;
                const totalOpCost = roundPaisa(op.calc.cost);
                const unitOpPrice = (isPerPiece && matQty > 1) ? roundPaisa(totalOpCost / matQty) : null;

                let label = String(op.operationName || '').trim();
                if (op.method === 'HOURLY' && op.hours) {
                    label = `${label} (${formatHoursCompact(op.hours)} hrs)`;
                }

                return {
                    id: op.id,
                    label,
                    method: op.method,
                    scope: op.scope,
                    hours: op.hours,
                    rate: op.rate,
                    unitPrice: unitOpPrice,
                    quantity: opQty,
                    total: totalOpCost
                };
            });

            const opsSubtotal = opsList.reduce((s, o) => s + o.total, 0);
            const subtotal = roundPaisa(totalMatCost + opsSubtotal);

            return {
                sNo: idx + 1,
                id: mat.id,
                componentName: displayCompName,
                rawComponentName: rawCompName,
                materialName: mat.materialName || 'Mild Steel',
                dimensionsText: formatShapeDimensions(mat),
                chargeableWeightKg: mat.calc.chargeableWeightKg,
                chargeableWeightText: formatWeightCompact(mat.calc.chargeableWeightKg),
                exactWeightKg: mat.calc.totalExactWeightKg,
                densityKgM3: mat.densityKgM3,
                weightPolicy: mat.weightPolicy || 'exact',
                ratePerKg: mat.pricePerKg || 0,
                rateText: formatRateCompact(mat.pricePerKg || 0),
                quantity: matQty,
                materialUnitPrice: unitMatPrice,
                materialQuantity: matQty > 1 ? matQty : null,
                materialCost: totalMatCost,
                operations: opsList,
                subtotal
            };
        });

        // Any valid operations not matched to a valid material component (e.g. General / Batch)
        const unlinkedOps = validOperations
            .filter(o => !matchedOpIds.has(o.id))
            .map(op => {
                const totalOpCost = roundPaisa(op.calc.cost);
                let label = String(op.operationName || '').trim();
                if (op.method === 'HOURLY' && op.hours) {
                    label = `${label} (${formatHoursCompact(op.hours)} hrs)`;
                }
                return {
                    id: op.id,
                    label,
                    method: op.method,
                    scope: op.scope,
                    hours: op.hours,
                    rate: op.rate,
                    unitPrice: null,
                    quantity: null,
                    total: totalOpCost
                };
            });

        const accessories = validAccessories.map(acc => {
            const isFixed = !!acc.isFixedAmount;
            const totalAccCost = roundPaisa(acc.calc.amount);
            const accQty = isFixed ? null : (acc.quantity || 1);
            const unitAccPrice = isFixed ? null : roundPaisa(acc.unitPrice || 0);
            const desc = String(acc.description || '').trim() || 'Accessory / Expense';

            return {
                id: acc.id,
                description: desc,
                isFixedAmount: isFixed,
                unitPrice: unitAccPrice,
                quantity: accQty,
                total: totalAccCost
            };
        });

        const accessoriesSubtotal = roundPaisa(accessories.reduce((s, a) => s + a.total, 0));
        const comm = calcBatch.commercial || calculateCommercialPricing(calcBatch.totalManufacturingCost || 0, state.pricing);

        const rawGst = state && state.pricing ? state.pricing.gstRate : comm.gstRate;
        const isGstEntered = rawGst !== null && rawGst !== undefined && rawGst !== '' && !isNaN(Number(rawGst));
        let gstMode = 'EXCLUDED';
        if (isGstEntered) {
            gstMode = Number(rawGst) > 0 ? 'APPLIED' : 'ZERO_RATED';
        }

        return {
            meta: {
                customerName,
                customerAddress,
                kindAttention,
                quoteNo,
                quoteDate,
                hsnCode,
                productCode,
                productName,
                subjectLine
            },
            components,
            unlinkedOperations: unlinkedOps,
            accessories,
            accessoriesSubtotal,
            commercial: {
                manufacturingCost: roundPaisa(comm.manufacturingCost),
                pricingMethod: comm.pricingMethod,
                pricingLabel: comm.pricingMethod === 'MARKUP'
                    ? `Cost Markup (${comm.percentage}%):`
                    : `Profit Margin (${comm.percentage}%):`,
                percentage: comm.percentage,
                profitAmount: roundPaisa(comm.profitAmount),
                sellingPriceBeforeDiscount: roundPaisa(comm.sellingPriceBeforeDiscount),
                hasDiscount: comm.discountAmount > 0,
                discountType: comm.discountType,
                discountValue: comm.discountValue,
                discountAmount: roundPaisa(comm.discountAmount),
                sellingPriceAfterDiscount: roundPaisa(comm.sellingPriceAfterDiscount),
                gstMode,
                hasGst: gstMode === 'APPLIED',
                gstRate: comm.gstRate,
                gstAmount: roundPaisa(comm.gstAmount),
                finalAmount: roundPaisa(comm.finalAmount)
            }
        };
    }

    return {
        DEFAULT_MATERIALS,
        SHAPE_DEFINITIONS,
        COMMON_OPERATIONS,
        calculateVolumeMm3,
        calculateMaterialRow,
        calculateOperation,
        calculateAccessory,
        calculateCommercialPricing,
        calculateEntireBatch,
        getDemonstrationTestData,
        normalizeKindAttention,
        buildSubjectLine,
        formatShapeDimensions,
        formatWeightCompact,
        formatRateCompact,
        formatDisplayDate,
        buildNormalizedQuotation
    };
}));
