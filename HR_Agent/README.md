# HR Agent

Automated HR & Payroll System — attendance, salary, aur loans/advances sab ek jagah.

## Chalana (Run)

```
pip install -r requirements.txt
python app.py
```

Browser me kholo: **http://localhost:5000**
Default login: **admin / admin123** (Super Admin — pehle login karke password badal lena, aur ek company banana).

## Pehla Setup

1. Login karo (admin / admin123).
2. **Companies** → nai company add karo (RM Salt Pakistan waghera), shift timing aur weekly-off set karo.
3. Company "Open" karo. Ab aap us company ke andar kaam kar rahe ho.
4. **Employees** → employees add karo (ek-ek karke ya Excel/CSV se Bulk Import). **Emp Code wahi hona chahiye jo punch machine me us employee ka User ID/PIN hai** — yehi link hai attendance aur employee ke darmiyan.
5. **Attendance → Import / Calculate**:
   - Punch machine ki software se monthly attendance Excel/CSV export karo aur upload karo (system khud column headers detect kar leta hai — Emp ID, Date/Time waghera).
   - Phir "Calculate Attendance" chalao — system khud Present / Late / Absent nikal dega (shift timing aur grace minutes ke hisab se).
6. **Loans / Advance** → kisi employee ko advance ya loan diya hai to yahan add karo (total amount + monthly installment). Har payroll run pe installment khud kat jayegi jab tak balance khatam na ho.
7. **Payroll → Generate** → month/year choose karo, salary khud ban jayegi (Basic − Absent Deduction − Loan Installment + Bonus − Other Deduction). Payslip row pe Bonus/Deduction manually adjust bhi kar sakte ho.
8. **Export Excel** se poori salary sheet download ho jayegi.

## Punch Machine Connection

Ye version **file-based import** use karta hai: apni ZKTeco (ya kisi bhi) machine ki software se attendance report Excel/CSV me export karo aur upload karo — ye sab se reliable tareeqa hai kyunke har machine model/firmware ka direct network protocol alag hota hai.

Agar aap chahte ho ke software **seedha punch machine se (network/TCP se) khud connect ho kar data khairch le**, wo agla step hai — uske liye machine ka exact model, IP address aur network access chahiye hoga.

## Multi-Company

Super Admin (`admin`) multiple companies bana sakta hai aur har company ke liye alag login user bana sakta hai (Companies → Users), jo sirf apni company ka data dekhega.

## Tech

Python + Flask + SQLite — koi external database ya internet service nahi chahiye. Data `hr_agent.db` file me save hota hai (isko regularly backup karte rehna).
