# 📦 Saloon Internal Inventory System (Formula-Driven Architecture)

![Google Sheets](https://img.shields.io/badge/Google%20Sheets-34A853?style=for-the-badge&logo=google-sheets&logoColor=white)
![Google Apps Script](https://img.shields.io/badge/Apps%20Script-4285F4?style=for-the-badge&logo=google-apps-script&logoColor=white)
![HTML5](https://img.shields.io/badge/HTML5-E34F26?style=for-the-badge&logo=html5&logoColor=white)
![CSS3](https://img.shields.io/badge/CSS3-1572B6?style=for-the-badge&logo=css3&logoColor=white)
![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg?style=for-the-badge)

> A robust, multi-branch inventory management system built entirely on **Google Sheets** and **Google Apps Script**. Engineered with an **Event Sourcing (Log-based) Architecture** to ensure zero data mismatch and 100% accurate live stock tracking across Head Office and multiple branches.

---

## 🎯 Project Purpose
Managing inventory across multiple salon branches manually leads to data mismatch, stockouts, and inefficient order processing. This project was developed to automate the internal fulfillment process. It allows branches to request stock, Head Office (HO) to approve transfers, and automatically calculates live stock balances without manual overwriting (preventing race conditions).

---

## 🚀 Visuals
*(Note: As this is an internal tool, direct access is restricted. Below is a demonstration of the system in action.)*

### 📸 Screenshots
<details>
<summary><b>1. Automated Dashboard</b></summary>
<img width="1786" height="893" alt="saloon inventory Dashboard" src="https://github.com/user-attachments/assets/6b9e5901-fd35-47f3-a3d1-3a0c04ce9f0c" />

</details>
<details>
<summary><b>2. Branch Order Request (Sidebar UI)</b></summary>
<img width="1873" height="897" alt="image" src="https://github.com/user-attachments/assets/6257e5a7-abcd-45ac-91c8-f9d0ba01cfe1" />



</details>
<img width="1431" height="900" alt="saloon inventory HeadOffice_Stock " src="https://github.com/user-attachments/assets/bed3a19a-e3c3-4a19-a417-31e3d2f18508" />
<img width="1759" height="716" alt="saloon inventory automation menu" src="https://github.com/user-attachments/assets/6d3eb7ec-4d9f-4fe8-9172-c97066ecee76" />

---

## 🛠️ Technologies Used (Tech Stack)
* **Database:** Google Sheets (Relational structure via custom ArrayFormulas)
* **Backend Logic:** Google Apps Script (ES5/ES6 Javascript)
* **Frontend UI:** HTML5, CSS3 (Google Workspace Sidebar)
* **Triggers:** Installable `onEdit` and Time-driven triggers

---

## ✨ Core Features
* **Event-Driven Stock Calculation:** Stock is never manually overwritten. The system uses `MAP`, `LAMBDA`, and `SUMIFS` to calculate live stock dynamically from `Transfer_Log` and `Transaction_Log`.
* **Multi-Branch Support:** Scalable architecture currently supporting HO and multiple branches (e.g., North, South).
* **Automated Approval Engine:** When HO marks an order as "Approved", the script automatically verifies HO stock, deducts it, and logs the transfer.
* **Custom UI Sidebars:** User-friendly HTML/CSS sidebars for branching ordering and recording service usage/damages.
* **Real-time Dashboard:** Auto-refreshing dashboard showing total products, pending orders, and low-stock alerts.

---

## 📂 Clean Code Structure
The project follows an industry-standard modular boilerplate for Google Apps Script, ensuring maintainability and scalability.

```text
├── 01_SheetSetup.gs        # Applies Data Validation, Formulas & Triggers
├── 02_OrderRequest.gs      # Branch Order Submission Logic
├── 03_ApprovalEngine.gs    # Core Engine: Approvals & Stock Validation
├── 04_TransactionLog.gs    # Handles Branch Service Use / Damages
├── 05_Dashboard.gs         # Dashboard generation & formatting
├── 06_Alerts.gs            # Low stock and notification logic
├── 07_CustomMenu.gs        # Google Sheets UI Menu Integration
├── 08_Utilities.gs         # Shared Constants, Configs & Helper Functions
├── OrderForm.html          # Frontend: Order Request UI
├── TransactionForm.html    # Frontend: Service Use UI
└── Stylesheet.html         # Shared CSS for all HTML files
```

---

## ⚙️ Installation & Setup Guide

1. **Copy the Sheet:** [Clone the master Google Sheet template](YOUR_SHEET_URL_HERE).
2. **Add Code:** Open **Extensions > Apps Script** and paste the `.gs` and `.html` files following the exact structure above.
3. **Run Setup:** 
   * Go back to the Google Sheet.
   * Click the custom menu: `📦 Saloon Inventory` → `⚙️ Setup (First Time)`.
   * Grant the necessary Google permissions.
   * The script will automatically inject all required `ARRAYFORMULA`s, data validations, conditional formatting, and background triggers.
4. **Environment Variables:** *(If extending with email/SMS APIs)* The system uses Google Apps Script's native `PropertiesService` to securely store and manage credentials. No hardcoded sensitive API keys are exposed in this repository.

---

## 🔐 Security & Best Practices Followed
* **Zero Secret Exposure:** No API keys, client secrets, or sensitive URLs are uploaded to this repository. All private IDs are abstracted.
* **Race Condition Prevention:** Implemented `LockService` (Mutex locks) in Apps Script to prevent concurrent stock update clashes if two branches order simultaneously.
* **Conventional Commits:** Git history is maintained cleanly using standard prefixes (`feat:`, `fix:`, `refactor:`, `docs:`).

---

## 📝 License
This project is licensed under the **MIT License**. See the [LICENSE](LICENSE) file for more information. You are free to use, modify, and distribute this software for your own projects.

---

*Designed and Developed by **Md Harun Or Roshid***  
*Senior Google Apps Script Developer & Workflow Automation Expert*  

*Tags: `Google Apps Script`, `Google Sheets Automation`, `Inventory Management`, `JavaScript`, `Workflow Automation`*
