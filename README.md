🏭 Factory Inventory & Stock Management System
A desktop application developed with C# Windows Forms and SQLite to efficiently manage and track industrial material stocks with category-based filtering.
![C#](https://img.shields.io/badge/C%23-.NET%20Framework-blue)
![SQLite](https://img.shields.io/badge/Database-SQLite-green)
![Platform](https://img.shields.io/badge/Platform-Windows%20Forms-lightgrey)
---
📌 Features
📦 Categorized Inventory Management: Grouped material layout designed for Raw Materials and Consumable Supplies.
➕➖ Stock In / Out Operations: Quick and intuitive stock adjustment with real-time updates.
🛡️ Negative Stock Protection: Built-in safeguards preventing stock quantities from falling below zero.
📊 Detailed Reporting: Filtered inventory report windows powered by `DataGridView` for quick stock audits.
💾 Embedded Database: Automatic initialization of the `SQLite` database on the first run with zero setup required.
🎨 Responsive UI: Clean, modern user interface built using `TableLayoutPanel` for flexible layout scaling.
---
🚀 Getting Started
Prerequisites
.NET Framework
Visual Studio 2019 / 2022
Installation & Run
Clone the repository:
```bash
   git clone https://github.com/YOUR\_USERNAME/YOUR\_REPOSITORY.git
   ```
Open the solution file (`.sln`) in Visual Studio.
Restore missing NuGet packages. Ensure `System.Data.SQLite` is installed:
```bash
   Install-Package System.Data.SQLite
   ```
Build and run the project (F5).
> \*\*Note:\*\* The SQLite database file (`StokTakip.db`) will be automatically created and initialized with pre-populated material items upon the first launch.
---
🛠️ Tech Stack
Language: C#
Framework: Windows Forms (.NET)
Database: SQLite
Data Provider: ADO.NET (`System.Data.SQLite`)
---
📸 Screenshots
(Place your application screenshots 
