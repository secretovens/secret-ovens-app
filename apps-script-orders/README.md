# Secret Ovens — Online orders: one-time setup (about 15 minutes)

Customer website: **https://secretovens.github.io/secret-ovens-app/order/**

## 1. Order inbox (Google Sheet)
1. Open sheets.google.com with the restaurant Gmail and make a **new blank sheet**. Name it "Secret Ovens – Online Orders".
2. Go to **Extensions → Apps Script**. Delete everything there, paste all of **`Loader.gs`** from this folder, and press Save.
   Loader.gs downloads the real code (`Code.gs`) from GitHub by itself, so future updates go live automatically (within 5 minutes). You never paste code again.
3. Click **Deploy → New deployment → ⚙ → Web app**.
   - Execute as: **Me** · Who has access: **Anyone** → **Deploy** → allow access (Advanced → Go to project → Allow).
4. Copy the **Web app link** (it ends with `/exec`).

## 2. Connect the POS
POS → Owner → **Settings → 📱 Online orders**:
- Paste the link in **Order inbox link**.
- Enter the **UPI ID** that receives money (a business UPI such as PhonePe Business or Paytm for Business works best).
- Check the ready times (Momos 15, Thali 25, everything else 30, +2 min per extra portion, extra time when the kitchen is busy).
- Paste the restaurant's **Google Maps link** (and latitude/longitude if you have them, for the Uber button).
- Press **Save & test connection** and check that it shows ✔ Connected.

## 3. Connect the website
Send the same `/exec` link to Claude, or open `docs/order/config.js` on GitHub (✏️ edit) and paste it between the quotes.

## 4. Cards (optional, recommended)
1. Create a Razorpay account (razorpay.com) and finish KYC. Razorpay charges about 2% + GST per payment and has no setup fee.
2. Razorpay Dashboard → Account & Settings → **API Keys** → Generate key.
3. In the order inbox Google Sheet → **Setup** tab, paste **Key ID** in row 6 and **Key Secret** in row 7.
4. Within about 5 minutes the website shows **UPI** and **Credit / Debit card**, and payments are confirmed automatically.
Keep the Key Secret private. It stays only in your own Google Sheet.

## How an order works
Every order is **paid first** — there is no pay-at-counter option, so food is never cooked for a no-show.

| Customer chooses | Payment | At the counter |
|---|---|---|
| **Takeaway** (comes and collects) | **Prepaid only**: UPI or card | Popup with sound → check UPI (card payments are already verified) → Accept → KOT prints. |
| **Send my rider** (Rapido / Uber / Ola / Porter, booked by the customer) | **Prepaid only**: UPI or card | Popup → check UPI (card payments are already verified) → Accept → KOT prints. |

Customers see live status: confirmed → cooking (countdown) → **"Book your rider now"** when 10 minutes are left → Ready → Picked up.
The counter marks items ready on the Billing screen, as usual, and presses **Handed over** when the rider or customer takes the food.
Busy kitchen? Press **⏸ Pause app orders** in the App orders window.
The website shows **Open** only while the restaurant laptop is on and connected, and only during app-order hours.
