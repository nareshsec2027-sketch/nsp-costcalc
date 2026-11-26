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
     * Contains generic demonstration engineering items.
     * Contains no proprietary company quotation data or customer information.
     */
    function getDemonstrationTestData() {
        return {
            jobInfo: {
                productName: 'Sample Fixture Base Assembly',
                productCode: 'DEMO-FIX-01',
                customerName: 'Precision Engineering Works',
                customerAddress: 'Plot 12, Industrial Estate, Ambattur, Chennai',
                kindAttention: 'Purchase Manager',
                referenceNumber: 'DEMO-QUO-2026-01',
                hsnCode: '',
                date: new Date().toISOString().split('T')[0],
                description: 'Demonstration fixture calculation with machined base plate and structural tube.'
            },
            materials: [
                {
                    id: 'demo_mat_1',
                    componentName: 'Base Plate',
                    materialName: 'Mild Steel',
                    densityKgM3: 7850,
                    shape: 'Flat Plate',
                    dimensions: { length: 300, width: 200, thickness: 20 },
                    quantity: 1,
                    pricePerKg: 85,
                    weightPolicy: 'exact'
                },
                {
                    id: 'demo_mat_2',
                    componentName: 'Support Column',
                    materialName: 'Mild Steel',
                    densityKgM3: 7850,
                    shape: 'Square Hollow Section',
                    dimensions: { outer_width: 80, wall_thickness: 4, length: 400 },
                    quantity: 2,
                    pricePerKg: 90,
                    weightPolicy: 'nearest_kg'
                }
            ],
            operations: [
                { id: 'demo_op_1', componentName: 'Base Plate', operationName: 'Gas Cutting', method: 'FIXED', scope: 'BATCH', rate: 250 },
                { id: 'demo_op_2', componentName: 'Base Plate', operationName: 'Surface Grinding', method: 'FIXED', scope: 'BATCH', rate: 800 },
                { id: 'demo_op_3', componentName: 'Base Plate', operationName: 'VMC Machining', method: 'HOURLY', scope: 'BATCH', hours: 3, rate: 450 },
                { id: 'demo_op_4', componentName: 'Support Column', operationName: 'Milling', method: 'FIXED', scope: 'BATCH', rate: 400 },
                { id: 'demo_op_5', componentName: 'Support Column', operationName: 'Drilling', method: 'FIXED', scope: 'BATCH', rate: 200 }
            ],
            accessories: [
                {
                    id: 'demo_acc_1',
                    description: 'M12 High-Tensile Fasteners',
                    quantity: 12,
                    unitPrice: 25,
                    isFixedAmount: false
                },
                {
                    id: 'demo_acc_2',
                    description: 'Surface Powder Coating',
                    quantity: 1,
                    unitPrice: 1200,
                    isFixedAmount: true,
                    totalAmount: 1200
                }
            ],
            pricing: {
                pricingMethod: 'MARGIN',
                marginOrMarkupPercentage: 15,
                discountType: 'AMOUNT',
                discountValue: 0,
                gstRate: 18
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
        getDemonstrationTestData
    };
}));
