# Shop Inventory & Billing System

A Windows desktop application for managing store inventory and creating customer bills. It is written in C using the native Win32 API and stores data in CSV and text files.

## Overview

**SHARMA GENERAL STORE** is a simple inventory and billing application with an admin login, product management, stock alerts, bill generation, sales reporting, and CSV/Excel integration.

The application uses a linked list to hold inventory and cart items in memory. It loads inventory data when it starts and saves changes to local files automatically.

## Features

- Admin login
- Add, edit, restock, and delete products
- Search products by name or product ID
- Filter low-stock and out-of-stock products
- Create customer bills
- Add and remove products from a cart
- Apply discount and 5% GST
- Calculate paid amount and change
- Display and save printable customer bills
- Generate sales reports
- Open inventory and billing reports in Microsoft Excel
- Automatic low-stock warnings
- CSV-based persistent storage

## Screenshots

### Admin Login

![Admin login screen](screenshots/01-login.png)

### Inventory Dashboard

![Main inventory dashboard](screenshots/02-main-dashboard.png)

### Add New Product

![Add product dialog](screenshots/03-add-product.png)

### Inventory Table

![Inventory table view](screenshots/04-inventory-view.png)

### Inventory Table View

![Alternate inventory table view](screenshots/05-inventory-view-alternate.png)

## Login Details

| Field | Value |
| --- | --- |
| Username | `admin` |
| Password | `1234` |

The application closes if three incorrect login attempts are made.

## Requirements

- Windows 10 or Windows 11
- MinGW-w64 GCC for building from source
- Microsoft Excel or another spreadsheet application is optional
- The following Windows libraries: `comctl32` and `gdi32`

## Run the Existing Application

The compiled executable is included in the project:

```text
inventory_gui.exe
```

Double-click `inventory_gui.exe`, or run it from Command Prompt:

```bat
cd /d F:\GIFT\gift_proj\shop-proj-inventory
inventory_gui.exe
```

Sign in with username `admin` and password `1234`.

## Build from Source

Open Command Prompt or PowerShell in the project directory and compile the C source:

```bat
gcc inventory_gui.c -o inventory_gui.exe -mwindows -lcomctl32 -lgdi32
```

PowerShell example:

```powershell
cd "F:\GIFT\gift_proj\shop-proj-inventory"
gcc .\inventory_gui.c -o .\inventory_gui.exe -mwindows -lcomctl32 -lgdi32
.\inventory_gui.exe
```

If `gcc` is not recognized, install MinGW-w64 and add the MinGW `bin` directory to the Windows `PATH`.

To compile in Code::Blocks:

1. Create or open a GUI application project.
2. Add `inventory_gui.c` as the source file.
3. Under **Project > Build options > Linker settings**, add `comctl32` and `gdi32`.
4. Build and run the project.

## How to Use

### Add a Product

1. Select **Add Product**.
2. Enter the product name, price, quantity, and low-stock alert level.
3. Select **Save**.
4. The product ID is generated automatically.

### Edit or Restock a Product

1. Select a product in the table.
2. Select **Edit / Restock** or double-click the product.
3. Update the values and select **Save**.

### Delete a Product

1. Select a product in the table.
2. Select **Delete**.
3. Confirm the deletion.

### Create a New Bill

1. Select **NEW BILL**.
2. Add products and quantities to the cart.
3. Enter customer name, discount percentage, and paid amount.
4. Complete the bill.

The application subtracts sold quantities from inventory, saves the bill, increments the bill counter, and shows a low-stock warning when required.

### View Sales

Select **Sales Report** to view sales grouped by bill. Select **Open in Excel** in the report window to open `bills.csv`.

### Open Inventory in Excel

Select **Open in Excel** on the main screen. Close `inventory.csv` in Excel before adding or editing products if the application reports that the file cannot be saved.

## Project Files

| File | Purpose |
| --- | --- |
| `inventory_gui.c` | Main Win32 C source code |
| `inventory_gui.exe` | Compiled Windows executable |
| `inventory.csv` | Product inventory data |
| `sales.csv` | Individual sold-item records |
| `bills.csv` | Bill summary records |
| `bills.txt` | Printable text copy of generated bills |
| `counter.txt` | Next bill number |
| `screenshots/` | Application screenshots used by this README |

## Data Formats

### Inventory

`inventory.csv` contains:

```text
ID,Name,Price,Quantity,MinStock
```

### Bills

`bills.csv` contains:

```text
BillNo,Date,Time,Customer,SubTotal,Discount,GST,GrandTotal
```

### Sales

`sales.csv` contains:

```text
BillNo,Date,ProductID,Product,Qty,Rate,Amount
```

Keep the CSV files in the same directory as the executable. Close them in Excel before the application saves updates to prevent file-access errors.

## Stock Status

| Quantity | Status |
| --- | --- |
| `0` | Out of stock |
| At or below the alert level | Low stock |
| Above the alert level | OK |

Low-stock rows are highlighted in the inventory table.
