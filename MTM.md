# mtm.py — Core Logic (simple bhasha mein)

Yeh file ek web app hai jo daily MTM data leke batata hai ki har account **INT** (intraday) hai ya **POS** (positional), aur phir har algo ka AUM, MTM aur MTM% nikalta hai. Neeche sirf logic samjhaya hai, example ke saath.

---

## 1. Data kya chahiye

**CSV (zaroori):** har row = ek user, ek algo, ek din. Usme date, algo, user_id, allocation, mtm_all aur dte hona chahiye (alias, broker, server optional hain).

**Positional Algos Excel (optional):** har sheet ka pehla column date hai aur ek `UserID` column hai. Matlab: "is din yeh user positional chala tha". Yeh file doge to POS/INT isi file se decide hoga, nahi doge to DTE column se.

---

## 2. AUM kaise banta hai

Sabse basic rule: **AUM = allocation × 100**.

```
allocation 25,000    →  AUM 25,00,000    = 25L
allocation 1,25,000  →  AUM 1,25,00,000  = 1.25CR
allocation 2,00,000  →  AUM 2,00,00,000  = 2CR
```

Ek account (ek user + ek algo) ka **AUM = us account ke saare dino ke allocation ka average × 100**.

Example: User A ne Algo 1 pe 3 din trade kiya, allocation 50,000 / 50,000 / 80,000 tha. Average = 60,000, to AUM = 60L.

---

## 3. INT ya POS — kaise decide hota hai

Ek "account" matlab **ek user + ek algo**. Agar user 2 algo chalata hai to woh 2 alag account hain, aur dono ka type alag ho sakta hai.

**Rule 0 — User AM022 hamesha INT.** Yeh sabse pehle check hota hai. Algo kuch bhi ho (19/27/29 bhi), DTE kuch bhi ho, positional file mein naam ho ya na ho — AM022 ka har account INT. Uski cycles ka allocation bhi 0DTE pe re-price nahi hota (section 4). Aur aise users jodne ho to code mein `ALWAYS_INT_USERS` set mein ID daal do.

**Rule 1 — Algo 19, 27, 29 hamesha POS.** Kuch bhi ho, yeh POS hi rahenge (Rule 0 wale users ko chhod ke).

**Rule 2 — Positional file nahi di (DTE wala rule).** Account ki saari rows dekho. Agar ek bhi row mein 0 ke alawa koi DTE aaya (1DTE, 4DTE, 1DTE_3DTE…) to account **POS**. Agar sirf 0DTE hi hai to **INT**.

```
User A, Algo 1:  0DTE, 0DTE, 0DTE, 0DTE        → INT
User B, Algo 1:  0DTE, 0DTE, 1DTE, 0DTE        → POS   (ek 1DTE aa gaya)
User C, Algo 19: 0DTE, 0DTE                    → POS   (algo 19 hamesha POS)
```

**Rule 3 — Positional file di hai.** Ab DTE column ignore. Account **POS** hai agar us user ka naam positional file mein kisi aise din pe hai jis din is account ne trade kiya tha (ya account kisi positional cycle ka hissa hai, neeche dekho). Warna **INT**.

```
Positional file: User D → 15-Oct
User D, Algo 1 ne 15-Oct ko trade kiya   → POS
User D, Algo 7 ne 15-Oct ko trade nahi kiya (aur koi positional cycle bhi nahi) → INT
```

---

## 4. 0DTE allocation wala logic (sirf jab positional file di ho)

**Problem:** Positional trade kai din chalta hai, aur har din ka allocation alag ho sakta hai. Lekin asli capital woh hai jo **expiry din (0DTE)** pe laga. Isliye poori position ko 0DTE wale allocation pe count karte hain.

**Cycle kya hai:** ek user + ek algo + ek expiry date. Har row ki expiry = **date + DTE din**. Jitni rows ki expiry same hai, woh ek cycle hain.

**Example (NF, ek normal cycle):**

```
Date            DTE    Expiry (date + DTE)   Allocation   →  Naya allocation
Fri 25-Sep      4DTE   25 + 4 = Tue 29-Sep   1,00,000     →  2,00,000
Mon 28-Sep      1DTE   28 + 1 = Tue 29-Sep   1,50,000     →  2,00,000
Tue 29-Sep      0DTE   29 + 0 = Tue 29-Sep   2,00,000     →  2,00,000
```

Teeno ki expiry 29-Sep hai, to teeno ek cycle hain. 0DTE ka allocation 2,00,000 hai, to **teeno rows 2,00,000 ho jaati hain**. Cycle ka naam banta hai `250926-290926` (pehla din – expiry).

**NF aur SX mix nahi hote:** SX ka Wed 1DTE → expiry Thursday, NF ka → Tuesday. Expiry alag hai, to cycle bhi alag hai.

**Agar user 0DTE tak pahuncha hi nahi** (jaise 1DTE pe stop-loss hit ho gaya), to cycle ki **last leg ka allocation** use hota hai:

```
Fri 4DTE  allocation 1,00,000  →  1,20,000
Mon 1DTE  allocation 1,20,000  →  1,20,000   (yahi last leg hai, 0DTE nahi aaya)
```

**Holiday wala case (expiry shift):** Kabhi expiry din holiday hota hai to expiry ek din pehle aa jaati hai. Jaise Tue 24-Nov holiday tha, expiry Mon 23-Nov ho gayi, aur data mein Fri 20-Nov ko "1DTE" likha aata hai (4DTE nahi). Ab date + DTE = 20 + 1 = **Sat 21-Nov** — yeh koi expiry din hai hi nahi, to Friday wali row akeli cycle ban jaati thi aur Monday ka 0DTE alag. Result: Monday sab INT dikhte the aur Friday ko 0DTE allocation nahi milta tha.

Fix: code pehle poore data se **asli expiry din** nikalta hai (jis date pe 0DTE rows hain: 17-Nov, 19-Nov, 23-Nov …). Agar kisi leg ka date + DTE in asli expiry dino mein nahi aata, to usko **uske baad wale pehle expiry din** pe le jaate hain (max 7 din aage tak).

```
Fri 20-Nov  1DTE   20 + 1 = Sat 21-Nov  ✗ expiry din nahi  →  agla expiry din = Mon 23-Nov
Mon 23-Nov  0DTE   23 + 0 = Mon 23-Nov  ✔
→ dono ek cycle "201126-231126", Monday bhi POS, Friday ko Monday ka allocation
```

Normal hafte mein date + DTE already sahi expiry din pe aata hai, to wahan kuch nahi badalta. Asli expiry din hamesha **poore CSV** se lete hain (filter se pehle), taaki filter lagane se kisi aur user ki 0DTE row chhup jaaye to bhi expiry din pata rahe.

**Kaun si cycle positional hai:** agar cycle ki kisi bhi row pe user positional file mein hai (ya algo 19/27/29 hai), to **poori cycle** positional hai. Isliye agar 0DTE wala din agle mahine mein chala gaya (30-Sep 1DTE → 1-Oct 0DTE), to 1-Oct wali row bhi POS hi rahegi.

Jo cycle positional nahi hai, uska allocation waise ka waisa rehta hai.

**Ye step date range cut karne se pehle hota hai.** Example: tumne date range 28-Sep se di, to bhi 28-Sep wali 1DTE row ko 29-Sep wala 0DTE allocation milega, kyunki poora data pehle dekh liya gaya.

---

## 5. Weighted AUM — ek client ka paisa do baar na gina jaaye

**Problem:** Client X ke paas 2CR hai. Woh 4 din Algo 1 pe 2CR lagata hai, aur 3 alag din Algo 7 pe 2CR. Agar dono algo ka AUM jod do to 4CR aata hai — galat, client ke paas to 2CR hi hai.

**Solution:** Weighted AUM = (account ka allocation sab dino ka total × 100) ÷ (client ne total kitne alag dino trade kiya, kisi bhi algo pe).

```
Client X ne total 7 alag din trade kiya.

Algo 1:  2CR × 4 din ÷ 7  = 1.14CR
Algo 7:  2CR × 3 din ÷ 7  = 0.86CR
                    Total = 2.00CR   ✔  (normal AUM jodte to 4CR aata)
```

Isliye **jab bhi accounts ya algos ka total banta hai (summary, month table, bucket report), Weighted AUM hi joda jaata hai.** Normal AUM sirf ek account ki "size" batane ke liye hai (1.25CR split aur buckets ke liye).

---

## 6. MTM% kaise nikalta hai

**Ek account ka MTM%** = Total MTM ÷ AUM × 100

```
AUM 50L, Total MTM 1,00,000   →   1,00,000 ÷ 50,00,000 × 100 = 2.00%
```

**Group ka MTM%** (algo total, INT total, POS total, bucket, month) = sab accounts ka MTM jodo ÷ sab ka Weighted AUM jodo × 100. Simple average nahi lete, kyunki bade account ka weight zyada hona chahiye.

```
Account P: Weighted AUM 1CR,  MTM  2,00,000
Account Q: Weighted AUM 25L,  MTM −50,000
Group MTM% = (2,00,000 − 50,000) ÷ (1,25,00,000) × 100 = 1.20%
```

---

## 7. Below Average flag

Har algo + type (jaise "Algo 1 INT") ka ek average MTM% nikalta hai (upar wala group formula). Phir har account check hota hai: **apna MTM% is average se kam hai to TRUE, warna FALSE.**

```
Algo 1 INT ka average = 1.50%
Account A: 2.00%  → FALSE
Account B: 0.80%  → TRUE   (average se neeche)
```

---

## 8. Teen views: Overall / 1.25CR & above / Below 1.25CR

Result teen tab mein dikhta hai. Split har account ke **normal AUM** pe hota hai:

```
AUM ≥ 1.25CR  (average allocation ≥ 1,25,000)  → "1.25CR & above"
AUM < 1.25CR                                    → "Below 1.25CR"
Sab accounts                                    → "Overall"
```

Ek hi user Algo 1 pe 2CR aur Algo 7 pe 50L chala raha hai, to uska Algo 1 account upar wale tab mein aur Algo 7 account neeche wale tab mein jaayega.

---

## 9. Allocation bucket report

Har account ko uske **normal AUM** ke hisaab se sabse paas wale 25L ke step pe rakhte hain: 25L, 50L, 75L, 1CR, 1.25CR … 2.25CR. Isse upar → "≥2.5CR". 25L se neeche wale bhi 25L mein.

```
AUM 60L    → 60 ÷ 25 = 2.4 → 2   → 50L
AUM 1.1CR  → 110 ÷ 25 = 4.4 → 4  → 1CR
AUM 1.15CR → 115 ÷ 25 = 4.6 → 5  → 1.25CR
AUM 10L    → 0.4 → 0            → 25L   (minimum)
AUM 2.4CR  → 9.6 → 10 = 2.5CR   → ≥2.5CR
```

(Agar bilkul beech mein ho jaise 62.5L → 2.5, to Python ka round even number ki taraf jaata hai → 2 → 50L.)

**Algo 8 alag hai** kyunki woh crore mein chalta hai. AUM ko sabse paas wale crore pe round karte hain, phir **odd crore (1, 3, 5, 7, 9) → ODD** aur **even crore (2, 4, 6, 8) → EVEN**.

```
AUM 3.2CR → 3 → ODD
AUM 4.6CR → 5 → ODD
AUM 4.4CR → 4 → EVEN
```

Har bucket ka number = us bucket ke accounts ka MTM jodo ÷ unka Weighted AUM jodo × 100 (group wala formula). "All" column = us algo ke saare buckets milake.

---

## 10. Month-wise table

Har mahine ka data **alag se** calculate hota hai — type bhi har mahine naya decide hota hai, aur Weighted AUM bhi us mahine ke dino pe banta hai. Isliye ek account Sept mein POS aur Oct mein INT ho sakta hai.

Neeche wali TOTAL row mein **sirf MTM jodte hain**, AUM nahi — kyunki AUM har mahine ka average capital hai, mahine jodne se capital double nahi hota.

---

## 11. Poora flow ek nazar mein

```
1. CSV upload  → data load, special user IDs fix (6954037 → 06954037, 4101961 → 04101961)
2. Filters     → User / Broker / Algo / Server (jo tick kiya, sirf woh)
3. 0DTE step   → positional cycles ko 0DTE allocation (sirf positional file ho to)
4. Date range  → from–to ke beech ki rows
5. Har account → type (INT/POS), AUM, Weighted AUM, MTM, MTM%
6. Teen views  → Overall / ≥1.25CR / <1.25CR
7. Har view    → Summary, Month table, Bucket report, Algo-wise list + Below Avg
8. Excel       → har view ki alag file
```

**Excel ke baare mein:** Summary aur Algo sheets mein numbers formula hain jo "Data" sheet se aate hain — Data sheet mein allocation/MTM badloge to yeh update ho jaayenge. Month aur Bucket sheet fixed numbers hain.

**Data sheet ka INT/POS column:** Cycle ke baad wala column batata hai ki us row ko report mein **kya maana gaya** — POS ya INT. Yeh account (user + algo) ka final type hai, yaani us row ka MTM "Algo1 POS" sheet mein gaya ya "Algo1 INT" mein. Isliye Data sheet mein INT/POS se filter karke MTM jodoge to bilkul report ke INT/POS total jitna aayega.

```
User A, Algo 1:  20-Nov 1dte, 23-Nov 0dte  → account POS → dono rows "POS"
User I, Algo 1:  23-Nov 0dte (sirf intraday) → account INT → "INT"
AM022, Algo 1:   koi bhi din                → hamesha INT → "INT"
```

Dhyan do: yeh **account** ka type hai, poori date range ka. Agar account POS hai to uski har row "POS" likhegi — us din ki intraday rows bhi, kyunki report mein unka MTM bhi POS mein hi juda hai.

---

## 12. Dhyan rakhne wali baatein

- **Filter ke baad Apply Filters dabana zaroori hai.** Calculate wahi filter use karta hai jo last baar Apply kiya tha.
- **CSV mein user_id ya algo khaali ho to filter kaam nahi karta** — IDs `222.0` ban jaati hain aur filter `222` dhoondta hai, to 0 rows aati hain.
- **"QS" filter page pe hai hi nahi**, sirf code ke comment mein naam hai.
- **Naya CSV upload karte hi purana data, filters aur download links sab clear** ho jaate hain (sab users ke liye, kyunki sab server ki memory mein hai). App restart pe bhi sab chala jaata hai.
- **Alias khaali ho to woh account "Accounts" count mein nahi gina jaata**, lekin uska AUM aur MTM total mein aata hai.
