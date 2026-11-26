# NSP CostCalc — Material & Manufacturing Cost Calculator
### Company: NSP Engineering Products

A fast, accurate, client-side engineering material and manufacturing cost calculator built with vanilla HTML5, modern CSS, and JavaScript. Designed specifically for engineering estimators to replace cumbersome manual Excel workflows, eliminate human calculation errors, and instantly generate production cost estimations and quotations.

---

## 1. Key Highlights & Scope Adherence

- **100% Client-Side / Static Web Application:** No backend server, no Flask, no Python runtime required for normal usage, no databases, and no user accounts.
- **Privacy & Security:** All proprietary material prices, component designs, and customer information remain strictly on the user's local device. Nothing is sent to external servers.
- **Zero-Dependency Deployment:** Works directly from local file system (`index.html`) or deployable as a static site to **Vercel**, **Render**, and **GitHub Pages**.
- **Self-Contained Offline Libraries:** Bundled local SheetJS (`lib/xlsx.full.min.js`, Version 0.20.1) for native `.xlsx` spreadsheet export without any external CDN dependencies.
- **Privacy & Security Audit:** Zero external network calls (`fetch`, `XMLHttpRequest`, `sendBeacon`, or WebSockets). No customer names or proprietary pricing transmitted.
- **Pre-deployment Sanitization:** Deployed application uses an optional fictional demonstration dataset (`Sample Fixture Base Assembly`) and opens with a clean, empty workspace.
- **Engineering Regression Tested:** Fully verified against the mathematical regression benchmark in `tests/test_calculator.js`.

---

## 2. Supported Shapes & Geometric Formulas

All dimensional inputs are entered in **millimetres (mm)** and converted to volume in $\text{m}^3$ using the exact conversion:

$$\text{Volume } (\text{m}^3) = \frac{\text{Volume } (\text{mm}^3)}{1,000,000,000}$$

$$\text{Unit Weight } (\text{kg}) = \text{Volume } (\text{m}^3) \times \text{Density } (\text{kg/m}^3)$$

$$\text{Total Weight } (\text{kg}) = \text{Unit Weight } \times \text{Quantity}$$

$$\text{Material Cost } (₹) = \text{Chargeable Weight } \times \text{Price per kg}$$

### Geometric Formulas by Shape:

1. **Round Bar:**
   $$\text{Volume} = \frac{\pi \times d^2 \times L}{4}$$
   *(Inputs: Diameter $d$, Length $L$)*

2. **Square Bar:**
   $$\text{Volume} = w^2 \times L$$
   *(Inputs: Width $w$, Length $L$)*

3. **Rectangular Bar:**
   $$\text{Volume} = w \times h \times L$$
   *(Inputs: Width $w$, Height $h$, Length $L$)*

4. **Flat Plate:**
   $$\text{Volume} = L \times w \times t$$
   *(Inputs: Length $L$, Width $w$, Thickness $t$)*

5. **Circular Plate:**
   $$\text{Volume} = \frac{\pi \times d^2 \times t}{4}$$
   *(Inputs: Diameter $d$, Thickness $t$)*

6. **Hollow Round Pipe:**
   $$\text{Inner Diameter } (ID) = OD - 2t$$
   $$\text{Volume} = \frac{\pi \times (OD^2 - ID^2) \times L}{4}$$
   *(Inputs: Outer Diameter $OD$, Wall Thickness $t$, Length $L$)*

7. **Square Hollow Section:**
   $$\text{Volume} = [OW^2 - (OW - 2t)^2] \times L$$
   *(Inputs: Outer Width $OW$, Wall Thickness $t$, Length $L$)*

8. **Rectangular Hollow Section:**
   $$\text{Volume} = [OW \times OH - (OW - 2t) \times (OH - 2t)] \times L$$
   *(Inputs: Outer Width $OW$, Outer Height $OH$, Wall Thickness $t$, Length $L$)*

*Note: Hollow section formulas assume idealized geometry without corner-radius corrections.*

### Chargeable Weight Policies:
Rounding applies to the row's total weight:
- **Exact calculated weight:** Preserves floating-point weight.
- **Round to nearest kilogram:** Mathematical rounding (`Math.round`).
- **Round up to next kilogram:** Ceiling rounding (`Math.ceil`).
- **Manual chargeable weight:** Custom positive engineering weight input.

---

## 3. Commercial Pricing Engine

NSP CostCalc supports both industry standard commercial pricing strategies:

1. **Profit Margin (Default):**
   $$\text{Selling Price} = \frac{\text{Manufacturing Cost}}{1 - \frac{\text{Margin } \%}{100}}$$
   $$\text{Profit Amount} = \text{Selling Price} - \text{Manufacturing Cost}$$

2. **Cost Markup:**
   $$\text{Profit Amount} = \text{Manufacturing Cost} \times \frac{\text{Markup } \%}{100}$$
   $$\text{Selling Price} = \text{Manufacturing Cost} + \text{Profit Amount}$$

### Taxes and Discounts:
- **Discount:** Flat amount (₹) or percentage (%) subtracted from selling price before tax.
- **GST:** Entered manually by the estimator (e.g. 18%, 12%, 5%, 0%). Calculated on selling price after discount:
  $$\text{GST Amount} = \text{Discounted Selling Price} \times \frac{\text{GST } \%}{100}$$
  $$\text{Final Quotation Amount} = \text{Discounted Selling Price} + \text{GST Amount}$$

---

## 4. Demonstration Fixture Verification

The application includes an optional pre-loaded demonstration dataset (`Sample Fixture Base Assembly`) to illustrate complete multi-component calculations:

| Component / Item | Dimensions & Material | Weight (Exact / Chargeable) | Material Cost | Operations Breakdown | Total Cost |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **Base Plate** | Mild Steel Flat Plate: 300 × 200 × 20 mm | 9.420 kg / 9.420 kg (Exact) | ₹800.70 (@ ₹85/kg) | Gas Cutting (₹250) + Surface Grinding (₹800) + VMC (3h × ₹450 = ₹1350) | **₹3,200.70** |
| **Support Column** | Square Hollow Section: 80 × 4 × 400 mm (Qty 2) | 7.636 kg / 8.000 kg (Nearest kg) | ₹720.00 (@ ₹90/kg) | Milling (₹400) + Drilling (₹200) | **₹1,320.00** |
| **Accessories** | Fasteners (12 pcs @ ₹25 = ₹300) + Coating (Fixed ₹1200) | — | — | Fixed & Unit Accessories | **₹1,500.00** |
| **TOTAL MANUFACTURING COST** | — | **17.056 kg / 17.420 kg** | **₹1,520.70** | **Machining Subtotal: ₹3,000.00** | **₹6,020.70** |

### Commercial Pricing Verification:
- **At 15% Profit Margin:**
  $$\text{Selling Price} = \frac{₹6,020.70}{1 - 0.15} = \frac{₹6,020.70}{0.85} = \mathbf{₹7,083.18}$$
- **At 18% GST (added after discount):**
  $$\text{Final Net Quotation Amount} = ₹7,083.18 \times 1.18 = \mathbf{₹8,358.15}$$

---

## 5. Local Execution Instructions

Because **NSP CostCalc** is a zero-dependency static web application, you can run it immediately without installing any server or package manager.

### Option A: Direct Browser Execution (Simplest)
Double-click `index.html` in your file explorer, or open it in any modern browser:
```
file:///c:/Users/Lenovo/Desktop/NARESH/2_PROJECTS/NSP/index.html
```

### Option B: Local Static Server (Python)
```bash
# In the project directory:
python -m http.server 8080
```
Open [http://localhost:8080](http://localhost:8080) in your web browser.

### Option C: Local Static Server (Node.js)
```bash
npx serve .
```

---

## 6. Running Automated Tests

Run the test suite via Node.js to verify all mathematical formulas, shapes, edge conditions, and regression values:

```bash
node tests/test_calculator.js
```

### Test Results:
```text
--- STARTING NSP COSTCALC REGRESSION & AUDIT TESTS ---

[Suite 1: Engineering Mathematical Regression Benchmark]
  [PASS] Bottom/Middle Plate regression: 430x400x25mm C45 @ 34kg chargeable = Rs. 10,710
  [PASS] Top Plate regression: 430x400x16mm C45 @ 22kg chargeable = Rs. 8,880
  [PASS] Commercial Pricing: 18% Markup = Rs. 39,058.00 and 18% Profit Margin = Rs. 40,365.85 on Rs. 33,100 cost

[Suite 2: All 8 Geometric Shapes & Accurate Volume Formulas]
  [PASS] Round Bar volume formula: π * d² * L / 4
  [PASS] Square Bar volume formula: w² * L
  [PASS] Rectangular Bar volume formula: w * h * L
  [PASS] Flat Plate volume formula: L * w * t
  [PASS] Circular Plate volume formula: π * d² * t / 4
  [PASS] Hollow Round Pipe volume formula: π * (OD² - ID²) * L / 4
  [PASS] Square Hollow Section formula: [OW² - (OW - 2t)²] * L
  [PASS] Rectangular Hollow Section formula: [OW*OH - (OW-2t)*(OH-2t)] * L

[Suite 3: Decimal Dimensions and Custom Material Densities]
  [PASS] Supports precise decimal dimensions (e.g. 125.75 x 45.5 x 12.25 mm)
  [PASS] Supports custom materials with editable custom densities (e.g. Titanium 4500 kg/m³)

[Suite 4: Fictional Demonstration Dataset Verification]
  [PASS] Demonstration sample calculates correctly without errors

[Suite 5: Validation, Blank & Incomplete Rows]
  [PASS] Initial blank row is flagged as isBlank and does not produce NaN
  [PASS] Rejects negative prices, negative dimensions, and wall thickness >= OD/2

[Suite 6: SheetJS 0.20.3 & JSON Data Sanitization]
  [PASS] SheetJS library is at least version 0.20.2 (actual: >= 0.20.3)
  [PASS] SheetJS generates valid multi-sheet workbook without errors

========================================
ALL 18 OF 18 TESTS PASSED SUCCESSFULLY!
========================================
```

---

## 7. Deployment Instructions

### Deploy to Vercel
1. Push this repository to GitHub.
2. Log in to [Vercel](https://vercel.com) and click **"Add New Project"**.
3. Import your GitHub repository.
4. Framework Preset: Select **"Other"**.
5. Build & Output Settings: Leave Build Command blank, Output Directory as `.` (root).
6. Click **Deploy**. Vercel will instantly serve `index.html` with fast global CDN delivery.

### Deploy to Render
1. Push this repository to GitHub.
2. In the [Render Dashboard](https://dashboard.render.com), click **New +** and select **Static Site**.
3. Connect your repository.
4. Set:
   - **Build Command:** *(leave empty)*
   - **Publish Directory:** `.` *(or `./`)*
5. Click **Create Static Site**.
*(Alternatively, use the included `render.yaml` for automatic Blueprint deployment).*

### Deploy to GitHub Pages
1. Go to repository **Settings** -> **Pages**.
2. Under **Source**, select `Deploy from a branch`.
3. Choose branch `main` (or `master`) and folder `/(root)`.
4. Click **Save**. Your site will be live at `https://<username>.github.io/<repo>/`.

---

## 8. Remaining Limitations & Intentional Boundary Conditions

- **Idealized Geometry:** Hollow pipe and section formulas use standard idealized sharp-corner formulas without proprietary corner radii (as specified in requirement Section 5).
- **Client-Side Storage:** Draft recovery relies on `localStorage`. Clearing browser data or using incognito mode will wipe local drafts (employees should use **Export JSON** or **Export Excel** for permanent archiving).
- **Single Currency:** Formatted in Indian Rupees (₹) by default.
- **Strictly No ERP / Accounts:** Intentionally does not include user authentication, billing lifecycles, or server databases in accordance with company requirements.
