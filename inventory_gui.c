/*
 * ====================================================================
 *   SHOP INVENTORY & BILLING SYSTEM  -  GUI VERSION (Win32 API, C)
 *   B.Tech 1st Semester Project
 * --------------------------------------------------------------------
 *   Pure C + windows.h (no extra library to install).
 *   Uses : Structures, Linked List, Pointers, malloc/free,
 *          File Handling (CSV files that open in Excel), Win32 GUI
 *          (windows, buttons, textboxes, ListView table, colors).
 *
 *   Login : username = admin    password = 1234
 *
 *   COMPILE (MinGW / gcc):
 *     gcc inventory_gui.c -o inventory_gui.exe -mwindows -lcomctl32 -lgdi32
 *
 *   Code::Blocks : Project > Build options > Linker settings, add
 *                  libraries: comctl32, gdi32   (and use a
 *                  "GUI application" project type)
 *
 *   It uses the SAME files as the console version:
 *     inventory.csv, bills.csv, sales.csv, bills.txt, counter.txt
 * ====================================================================
 */

#ifndef _WIN32_IE
#define _WIN32_IE 0x0600
#endif
#ifndef WINVER
#define WINVER 0x0501
#endif

#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <ctype.h>
#include <time.h>
#include <stdarg.h>
#include <windows.h>
#include <commctrl.h>
#include <shellapi.h>

/* ---------------- Settings ---------------- */
#define ADMIN_USER   "admin"
#define ADMIN_PASS   "1234"
#define SHOP_NAME    "SHARMA GENERAL STORE"
#define SHOP_ADDRESS "Main Market, Bhubaneswar, Odisha"
#define GST_PERCENT  5.0f

#define INVENTORY_FILE "inventory.csv"
#define BILLS_FILE     "bills.csv"
#define SALES_FILE     "sales.csv"
#define BILLTXT_FILE   "bills.txt"
#define COUNTER_FILE   "counter.txt"

/* ---------------- Control IDs ---------------- */
/* main window */
#define IDM_SEARCH  201
#define IDM_CHKLOW  202
#define IDM_ADD     210
#define IDM_EDIT    211
#define IDM_DELETE  212
#define IDM_BILL    213
#define IDM_SALES   214
#define IDM_EXCEL   215
#define IDM_EXIT    216
#define IDM_LIST    220
/* product form */
#define IDF_NAME    401
#define IDF_PRICE   402
#define IDF_QTY     403
#define IDF_MIN     404
/* login */
#define IDL_USER    501
#define IDL_PASS    502
/* billing */
#define IDB_PLIST   601
#define IDB_CLIST   602
#define IDB_QTY     603
#define IDB_ADD     604
#define IDB_REMOVE  605
#define IDB_CUST    606
#define IDB_DISC    607
#define IDB_PAID    608
#define IDB_SUB     609
#define IDB_DIS     610
#define IDB_GST     611
#define IDB_GRAND   612
/* report */
#define IDR_LIST    701
#define IDR_SUMMARY 702
#define IDR_EXCEL   703
/* bill view */
#define IDV_EDIT    801

/* ---------------- Data Structures ---------------- */
typedef struct Product {
    int   id;
    char  name[50];
    float price;
    int   qty;
    int   minStock;
    struct Product *next;
} Product;

typedef struct CartItem {
    int   id;
    char  name[50];
    float price;
    int   qty;
    float total;
    struct CartItem *next;
} CartItem;

Product  *head = NULL;          /* inventory linked list */
CartItem *cart = NULL;          /* current customer's cart */

/* ---------------- Globals ---------------- */
HINSTANCE hInst;
HFONT hFont, hFontBold, hFontMono;
HWND  hMain, hList, hSearch, hChkLow, hStatus, hBanner;
HBRUSH hBannerBrush;
int   loginOk = 0, loginTries = 0;

/* =================================================================
 *                      DATA / FILE FUNCTIONS
 * ================================================================= */

void removeCommas(char *s) {
    while (*s) { if (*s == ',') *s = ' '; s++; }
}

int containsIgnoreCase(const char *text, const char *word) {
    char a[100], b[100];
    int i;
    strncpy(a, text, 99); a[99] = '\0';
    strncpy(b, word, 99); b[99] = '\0';
    for (i = 0; a[i]; i++) a[i] = (char)tolower((unsigned char)a[i]);
    for (i = 0; b[i]; i++) b[i] = (char)tolower((unsigned char)b[i]);
    return strstr(a, b) != NULL;
}

Product *findById(int id) {
    Product *p = head;
    while (p != NULL) {
        if (p->id == id) return p;
        p = p->next;
    }
    return NULL;
}

int nextProductId(void) {
    int max = 100;
    Product *p = head;
    while (p != NULL) {
        if (p->id > max) max = p->id;
        p = p->next;
    }
    return max + 1;
}

void appendProduct(Product *n) {
    Product *p;
    n->next = NULL;
    if (head == NULL) { head = n; return; }
    p = head;
    while (p->next != NULL) p = p->next;
    p->next = n;
}

void freeProducts(void) {
    Product *p = head, *t;
    while (p != NULL) { t = p; p = p->next; free(t); }
    head = NULL;
}

void saveProducts(void) {
    FILE *fp = fopen(INVENTORY_FILE, "w");
    Product *p = head;
    if (fp == NULL) {
        MessageBoxA(NULL, "Could not save inventory.csv\n(Is it open in Excel? Close it.)",
                    "Error", MB_ICONERROR);
        return;
    }
    fprintf(fp, "ID,Name,Price,Quantity,MinStock\n");
    while (p != NULL) {
        fprintf(fp, "%d,%s,%.2f,%d,%d\n", p->id, p->name, p->price, p->qty, p->minStock);
        p = p->next;
    }
    fclose(fp);
}

void loadProducts(void) {
    FILE *fp = fopen(INVENTORY_FILE, "r");
    char skip[200], name[50];
    int id, qty, minS;
    float price;
    Product *n;

    if (fp == NULL) return;
    fgets(skip, sizeof(skip), fp);
    while (fscanf(fp, " %d,%49[^,],%f,%d,%d", &id, name, &price, &qty, &minS) == 5) {
        n = (Product *)malloc(sizeof(Product));
        if (n == NULL) break;
        n->id = id;
        strcpy(n->name, name);
        n->price = price;
        n->qty = qty;
        n->minStock = minS;
        appendProduct(n);
    }
    fclose(fp);
}

int getNextBillNo(void) {
    int no = 1001;
    FILE *fp = fopen(COUNTER_FILE, "r");
    if (fp != NULL) {
        if (fscanf(fp, "%d", &no) != 1) no = 1001;
        fclose(fp);
    }
    return no;
}

void saveBillNo(int no) {
    FILE *fp = fopen(COUNTER_FILE, "w");
    if (fp != NULL) { fprintf(fp, "%d", no); fclose(fp); }
}

int fileIsEmpty(const char *name) {
    long size = 0;
    FILE *fp = fopen(name, "r");
    if (fp == NULL) return 1;
    fseek(fp, 0, SEEK_END);
    size = ftell(fp);
    fclose(fp);
    return size == 0;
}

/* ---- cart (second linked list) ---- */
int qtyInCart(CartItem *c, int id) {
    while (c != NULL) {
        if (c->id == id) return c->qty;
        c = c->next;
    }
    return 0;
}

void addToCart(Product *p, int qty) {
    CartItem *c = cart, *n;
    while (c != NULL) {
        if (c->id == p->id) {
            c->qty += qty;
            c->total = c->qty * c->price;
            return;
        }
        c = c->next;
    }
    n = (CartItem *)malloc(sizeof(CartItem));
    if (n == NULL) return;
    n->id = p->id;
    strcpy(n->name, p->name);
    n->price = p->price;
    n->qty = qty;
    n->total = qty * p->price;
    n->next = NULL;
    if (cart == NULL) cart = n;
    else {
        c = cart;
        while (c->next != NULL) c = c->next;
        c->next = n;
    }
}

void removeFromCart(CartItem *target) {
    CartItem *c = cart, *prev = NULL;
    while (c != NULL && c != target) { prev = c; c = c->next; }
    if (c == NULL) return;
    if (prev == NULL) cart = c->next;
    else prev->next = c->next;
    free(c);
}

void freeCart(void) {
    CartItem *t;
    while (cart != NULL) { t = cart; cart = cart->next; free(t); }
}

/* =================================================================
 *                         GUI HELPERS
 * ================================================================= */

void appendf(char *buf, int size, const char *fmt, ...) {
    int len = (int)strlen(buf);
    va_list ap;
    if (len >= size - 1) return;
    va_start(ap, fmt);
    vsnprintf(buf + len, size - len, fmt, ap);
    va_end(ap);
}

HWND mkEx(HWND parent, DWORD ex, const char *cls, const char *text, DWORD style,
          int x, int y, int w, int h, int id) {
    HWND c = CreateWindowExA(ex, cls, text, WS_CHILD | WS_VISIBLE | style,
                             x, y, w, h, parent, (HMENU)(INT_PTR)id, hInst, NULL);
    SendMessage(c, WM_SETFONT, (WPARAM)hFont, TRUE);
    return c;
}

HWND mk(HWND parent, const char *cls, const char *text, DWORD style,
        int x, int y, int w, int h, int id) {
    return mkEx(parent, 0, cls, text, style, x, y, w, h, id);
}

HWND mkEdit(HWND parent, const char *text, DWORD extra, int x, int y, int w, int h, int id) {
    return mkEx(parent, WS_EX_CLIENTEDGE, "EDIT", text,
                ES_AUTOHSCROLL | WS_TABSTOP | extra, x, y, w, h, id);
}

HWND mkButton(HWND parent, const char *text, int x, int y, int w, int h, int id, int isDefault) {
    return mk(parent, "BUTTON", text,
              WS_TABSTOP | (isDefault ? BS_DEFPUSHBUTTON : BS_PUSHBUTTON), x, y, w, h, id);
}

/* ---- ListView helpers ---- */
void lvInit(HWND lv) {
    ListView_SetExtendedListViewStyle(lv, LVS_EX_FULLROWSELECT | LVS_EX_GRIDLINES);
}

void lvColumn(HWND lv, int idx, const char *text, int width, int right) {
    LVCOLUMN c;
    memset(&c, 0, sizeof(c));
    c.mask = LVCF_TEXT | LVCF_WIDTH | LVCF_FMT;
    c.fmt = right ? LVCFMT_RIGHT : LVCFMT_LEFT;
    c.cx = width;
    c.pszText = (char *)text;
    ListView_InsertColumn(lv, idx, &c);
}

int lvAdd(HWND lv, int row, const char *text, LPARAM param) {
    LVITEM it;
    memset(&it, 0, sizeof(it));
    it.mask = LVIF_TEXT | LVIF_PARAM;
    it.iItem = row;
    it.iSubItem = 0;
    it.pszText = (char *)text;
    it.lParam = param;
    return ListView_InsertItem(lv, &it);
}

void lvSet(HWND lv, int row, int col, const char *text) {
    ListView_SetItemText(lv, row, col, (char *)text);
}

LPARAM lvSelParam(HWND lv) {
    LVITEM it;
    int i = ListView_GetNextItem(lv, -1, LVNI_SELECTED);
    if (i < 0) return 0;
    memset(&it, 0, sizeof(it));
    it.mask = LVIF_PARAM;
    it.iItem = i;
    ListView_GetItem(lv, &it);
    return it.lParam;
}

/* ---- modal window helpers ---- */
HWND makeWin(const char *cls, const char *title, int cw, int ch, HWND parent, void *param) {
    DWORD st = WS_POPUP | WS_CAPTION | WS_SYSMENU;
    RECT r;
    int w, h, x, y;
    r.left = 0; r.top = 0; r.right = cw; r.bottom = ch;
    AdjustWindowRect(&r, st, FALSE);
    w = r.right - r.left;
    h = r.bottom - r.top;
    x = (GetSystemMetrics(SM_CXSCREEN) - w) / 2;
    y = (GetSystemMetrics(SM_CYSCREEN) - h) / 2;
    return CreateWindowExA(WS_EX_DLGMODALFRAME, cls, title, st | WS_VISIBLE,
                           x, y, w, h, parent, NULL, hInst, param);
}

void runModal(HWND h, HWND parent) {
    MSG m;
    if (parent) EnableWindow(parent, FALSE);
    while (IsWindow(h) && GetMessage(&m, NULL, 0, 0) > 0) {
        if (!IsDialogMessage(h, &m)) {
            TranslateMessage(&m);
            DispatchMessage(&m);
        }
    }
    if (parent) {
        EnableWindow(parent, TRUE);
        SetForegroundWindow(parent);
    }
}

void regClass(const char *name, WNDPROC proc) {
    WNDCLASSA wc;
    memset(&wc, 0, sizeof(wc));
    wc.lpfnWndProc = proc;
    wc.hInstance = hInst;
    wc.hCursor = LoadCursor(NULL, IDC_ARROW);
    wc.hbrBackground = (HBRUSH)(COLOR_BTNFACE + 1);
    wc.lpszClassName = name;
    RegisterClassA(&wc);
}

void msgInfo(HWND h, const char *t)  { MessageBoxA(h, t, "Inventory System", MB_ICONINFORMATION); }
void msgWarn(HWND h, const char *t)  { MessageBoxA(h, t, "Inventory System", MB_ICONWARNING); }

/* =================================================================
 *                        LOGIN WINDOW
 * ================================================================= */
LRESULT CALLBACK LoginProc(HWND hw, UINT msg, WPARAM wp, LPARAM lp) {
    char user[40], pass[40];
    HWND t;
    switch (msg) {
    case WM_CREATE:
        t = mk(hw, "STATIC", "ADMIN LOGIN", SS_CENTER, 0, 15, 340, 30, 0);
        SendMessage(t, WM_SETFONT, (WPARAM)hFontBold, TRUE);
        mk(hw, "STATIC", SHOP_NAME, SS_CENTER, 0, 48, 340, 20, 0);
        mk(hw, "STATIC", "Username:", 0, 30, 90, 80, 20, 0);
        mkEdit(hw, "", 0, 120, 87, 190, 24, IDL_USER);
        mk(hw, "STATIC", "Password:", 0, 30, 130, 80, 20, 0);
        mkEdit(hw, "", ES_PASSWORD, 120, 127, 190, 24, IDL_PASS);
        mkButton(hw, "Login", 60, 180, 100, 32, IDOK, 1);
        mkButton(hw, "Cancel", 180, 180, 100, 32, IDCANCEL, 0);
        SetFocus(GetDlgItem(hw, IDL_USER));
        return 0;
    case WM_COMMAND:
        if (LOWORD(wp) == IDOK) {
            GetDlgItemTextA(hw, IDL_USER, user, sizeof(user));
            GetDlgItemTextA(hw, IDL_PASS, pass, sizeof(pass));
            if (strcmp(user, ADMIN_USER) == 0 && strcmp(pass, ADMIN_PASS) == 0) {
                loginOk = 1;
                DestroyWindow(hw);
            } else {
                loginTries++;
                if (loginTries >= 3) {
                    MessageBoxA(hw, "Too many wrong attempts. Program will close.",
                                "Access Denied", MB_ICONERROR);
                    DestroyWindow(hw);
                } else {
                    MessageBoxA(hw, "Wrong username or password!", "Login Failed", MB_ICONERROR);
                    SetDlgItemTextA(hw, IDL_PASS, "");
                    SetFocus(GetDlgItem(hw, IDL_PASS));
                }
            }
        } else if (LOWORD(wp) == IDCANCEL) {
            DestroyWindow(hw);
        }
        return 0;
    }
    return DefWindowProc(hw, msg, wp, lp);
}

int showLogin(void) {
    HWND h = makeWin("InvLogin", "Login - Inventory System", 340, 240, NULL, NULL);
    runModal(h, NULL);
    return loginOk;
}

/* =================================================================
 *                   ADD / EDIT PRODUCT FORM
 * ================================================================= */
LRESULT CALLBACK FormProc(HWND hw, UINT msg, WPARAM wp, LPARAM lp) {
    Product *p;
    char name[50], pr[30], q[30], m[30], buf[60];
    float price;
    int qty, mn;

    switch (msg) {
    case WM_CREATE:
        p = (Product *)((CREATESTRUCT *)lp)->lpCreateParams;
        SetWindowLongPtr(hw, GWLP_USERDATA, (LONG_PTR)p);
        if (p) sprintf(buf, "Product ID:  %d", p->id);
        else   strcpy(buf, "Product ID:  (auto-generated)");
        mk(hw, "STATIC", buf, 0, 20, 20, 320, 20, 0);
        mk(hw, "STATIC", "Product name:", 0, 20, 58, 110, 20, 0);
        mkEdit(hw, p ? p->name : "", 0, 140, 55, 200, 24, IDF_NAME);
        mk(hw, "STATIC", "Price (Rs):", 0, 20, 93, 110, 20, 0);
        mkEdit(hw, "", 0, 140, 90, 200, 24, IDF_PRICE);
        mk(hw, "STATIC", "Quantity:", 0, 20, 128, 110, 20, 0);
        mkEdit(hw, "", 0, 140, 125, 200, 24, IDF_QTY);
        mk(hw, "STATIC", "Low-stock alert at:", 0, 20, 163, 120, 20, 0);
        mkEdit(hw, "", 0, 140, 160, 200, 24, IDF_MIN);
        if (p) {
            sprintf(buf, "%.2f", p->price); SetDlgItemTextA(hw, IDF_PRICE, buf);
            sprintf(buf, "%d", p->qty);     SetDlgItemTextA(hw, IDF_QTY, buf);
            sprintf(buf, "%d", p->minStock);SetDlgItemTextA(hw, IDF_MIN, buf);
        } else {
            SetDlgItemTextA(hw, IDF_MIN, "5");
        }
        SendDlgItemMessage(hw, IDF_NAME, EM_LIMITTEXT, 49, 0);
        mkButton(hw, "Save", 60, 210, 110, 32, IDOK, 1);
        mkButton(hw, "Cancel", 190, 210, 110, 32, IDCANCEL, 0);
        SetFocus(GetDlgItem(hw, IDF_NAME));
        return 0;

    case WM_COMMAND:
        if (LOWORD(wp) == IDOK) {
            GetDlgItemTextA(hw, IDF_NAME, name, sizeof(name));
            GetDlgItemTextA(hw, IDF_PRICE, pr, sizeof(pr));
            GetDlgItemTextA(hw, IDF_QTY, q, sizeof(q));
            GetDlgItemTextA(hw, IDF_MIN, m, sizeof(m));
            removeCommas(name);
            price = (float)atof(pr);
            qty = atoi(q);
            mn = atoi(m);
            if (name[0] == '\0')  { msgWarn(hw, "Product name cannot be empty."); return 0; }
            if (price <= 0)       { msgWarn(hw, "Price must be greater than 0."); return 0; }
            if (q[0] == '\0' || qty < 0) { msgWarn(hw, "Enter a valid quantity (0 or more)."); return 0; }
            if (m[0] == '\0' || mn < 0)  { msgWarn(hw, "Enter a valid low-stock level."); return 0; }

            p = (Product *)GetWindowLongPtr(hw, GWLP_USERDATA);
            if (p == NULL) {                       /* ADD new */
                p = (Product *)malloc(sizeof(Product));
                if (p == NULL) { msgWarn(hw, "Out of memory!"); return 0; }
                p->id = nextProductId();
                appendProduct(p);
            }
            strcpy(p->name, name);
            p->price = price;
            p->qty = qty;
            p->minStock = mn;
            saveProducts();
            DestroyWindow(hw);
        } else if (LOWORD(wp) == IDCANCEL) {
            DestroyWindow(hw);
        }
        return 0;
    }
    return DefWindowProc(hw, msg, wp, lp);
}

void showProductForm(HWND parent, Product *p) {
    HWND h = makeWin("InvForm", p ? "Edit / Restock Product" : "Add New Product", 360, 265, parent, p);
    runModal(h, parent);
}

/* =================================================================
 *                         BILL VIEW WINDOW
 * ================================================================= */
LRESULT CALLBACK BillViewProc(HWND hw, UINT msg, WPARAM wp, LPARAM lp) {
    HWND e;
    switch (msg) {
    case WM_CREATE:
        e = mkEx(hw, WS_EX_CLIENTEDGE, "EDIT", "",
                 WS_VSCROLL | ES_MULTILINE | ES_READONLY | ES_AUTOVSCROLL,
                 10, 10, 540, 520, IDV_EDIT);
        SendMessage(e, WM_SETFONT, (WPARAM)hFontMono, TRUE);
        SetWindowTextA(e, (const char *)((CREATESTRUCT *)lp)->lpCreateParams);
        SendMessage(e, EM_SETSEL, 0, 0);
        mkButton(hw, "Close", 220, 540, 120, 34, IDCANCEL, 1);
        return 0;
    case WM_COMMAND:
        if (LOWORD(wp) == IDCANCEL || LOWORD(wp) == IDOK) DestroyWindow(hw);
        return 0;
    }
    return DefWindowProc(hw, msg, wp, lp);
}

/* =================================================================
 *                         BILLING WINDOW
 * ================================================================= */
int billReady = 0;

void billRefreshProducts(HWND hw) {
    HWND lv = GetDlgItem(hw, IDB_PLIST);
    Product *p;
    char buf[40];
    int row = 0;
    ListView_DeleteAllItems(lv);
    for (p = head; p != NULL; p = p->next) {
        int avail = p->qty - qtyInCart(cart, p->id);
        sprintf(buf, "%d", p->id);
        lvAdd(lv, row, buf, (LPARAM)p);
        lvSet(lv, row, 1, p->name);
        sprintf(buf, "%.2f", p->price); lvSet(lv, row, 2, buf);
        sprintf(buf, "%d", avail);      lvSet(lv, row, 3, buf);
        row++;
    }
}

void calcTotals(HWND hw, float *sub, float *disc, float *gst, float *grand, float *dp) {
    CartItem *c;
    char buf[30];
    *sub = 0;
    for (c = cart; c != NULL; c = c->next) *sub += c->total;
    GetDlgItemTextA(hw, IDB_DISC, buf, sizeof(buf));
    *dp = (float)atof(buf);
    if (*dp < 0 || *dp > 100) *dp = 0;
    *disc = *sub * *dp / 100.0f;
    *gst = (*sub - *disc) * GST_PERCENT / 100.0f;
    *grand = *sub - *disc + *gst;
}

void billRefreshCart(HWND hw) {
    HWND lv = GetDlgItem(hw, IDB_CLIST);
    CartItem *c;
    char buf[60];
    float sub, disc, gst, grand, dp;
    int row = 0;

    ListView_DeleteAllItems(lv);
    for (c = cart; c != NULL; c = c->next) {
        sprintf(buf, "%d", c->id);
        lvAdd(lv, row, buf, (LPARAM)c);
        lvSet(lv, row, 1, c->name);
        sprintf(buf, "%.2f", c->price); lvSet(lv, row, 2, buf);
        sprintf(buf, "%d", c->qty);     lvSet(lv, row, 3, buf);
        sprintf(buf, "%.2f", c->total); lvSet(lv, row, 4, buf);
        row++;
    }
    calcTotals(hw, &sub, &disc, &gst, &grand, &dp);
    sprintf(buf, "Sub Total :  Rs %.2f", sub);              SetDlgItemTextA(hw, IDB_SUB, buf);
    sprintf(buf, "Discount (%.1f%%) :  - Rs %.2f", dp, disc);SetDlgItemTextA(hw, IDB_DIS, buf);
    sprintf(buf, "GST (%.1f%%) :  Rs %.2f", GST_PERCENT, gst);SetDlgItemTextA(hw, IDB_GST, buf);
    sprintf(buf, "GRAND TOTAL :  Rs %.2f", grand);          SetDlgItemTextA(hw, IDB_GRAND, buf);
}

void billAddAction(HWND hw) {
    Product *p = (Product *)lvSelParam(GetDlgItem(hw, IDB_PLIST));
    int qty, avail;
    char buf[80];
    if (p == NULL) { msgWarn(hw, "Please select a product from the left list first."); return; }
    qty = (int)GetDlgItemInt(hw, IDB_QTY, NULL, FALSE);
    if (qty <= 0) { msgWarn(hw, "Enter a quantity of 1 or more."); return; }
    avail = p->qty - qtyInCart(cart, p->id);
    if (avail <= 0) { msgWarn(hw, "This product is out of stock!"); return; }
    if (qty > avail) {
        sprintf(buf, "Only %d unit(s) of %s available.", avail, p->name);
        msgWarn(hw, buf);
        return;
    }
    addToCart(p, qty);
    SetDlgItemTextA(hw, IDB_QTY, "1");
    billRefreshProducts(hw);
    billRefreshCart(hw);
}

void generateBill(HWND hw) {
    static char text[16384];
    CartItem *c;
    Product *p;
    char buf[64], cust[40], dateBuf[20], timeBuf[20], warn[600];
    float sub, disc, gst, grand, dp, paid, change;
    int billNo, items = 0, n = 1, lowCount = 0;
    time_t now;
    struct tm *t;
    FILE *f;

    if (cart == NULL) { msgWarn(hw, "Cart is empty! Add some items first."); return; }

    calcTotals(hw, &sub, &disc, &gst, &grand, &dp);
    GetDlgItemTextA(hw, IDB_PAID, buf, sizeof(buf));
    paid = (buf[0] == '\0') ? grand : (float)atof(buf);
    if (paid < grand - 0.005f) { msgWarn(hw, "Amount received is less than the Grand Total."); return; }
    change = paid - grand;

    GetDlgItemTextA(hw, IDB_CUST, cust, sizeof(cust));
    removeCommas(cust);
    if (cust[0] == '\0') strcpy(cust, "Walk-in");

    now = time(NULL);
    t = localtime(&now);
    strftime(dateBuf, sizeof(dateBuf), "%d-%m-%Y", t);
    strftime(timeBuf, sizeof(timeBuf), "%H:%M:%S", t);
    billNo = getNextBillNo();

    /* ---- build bill text ---- */
    text[0] = '\0';
    appendf(text, sizeof(text), "============================================\r\n");
    appendf(text, sizeof(text), "          %s\r\n", SHOP_NAME);
    appendf(text, sizeof(text), "     %s\r\n", SHOP_ADDRESS);
    appendf(text, sizeof(text), "============================================\r\n");
    appendf(text, sizeof(text), "Bill No : %-8d      Date: %s\r\n", billNo, dateBuf);
    appendf(text, sizeof(text), "Customer: %-16s  Time: %s\r\n", cust, timeBuf);
    appendf(text, sizeof(text), "--------------------------------------------\r\n");
    appendf(text, sizeof(text), "%-3s %-16s %7s %4s %9s\r\n", "No", "Item", "Rate", "Qty", "Amount");
    appendf(text, sizeof(text), "--------------------------------------------\r\n");
    for (c = cart; c != NULL; c = c->next) {
        appendf(text, sizeof(text), "%-3d %-16.16s %7.2f %4d %9.2f\r\n",
                n++, c->name, c->price, c->qty, c->total);
        items += c->qty;
    }
    appendf(text, sizeof(text), "--------------------------------------------\r\n");
    appendf(text, sizeof(text), "Total items                        %9d\r\n", items);
    appendf(text, sizeof(text), "Sub Total                          %9.2f\r\n", sub);
    appendf(text, sizeof(text), "Discount (%.1f%%)                   -%8.2f\r\n", dp, disc);
    appendf(text, sizeof(text), "GST (%.1f%%)                        %9.2f\r\n", GST_PERCENT, gst);
    appendf(text, sizeof(text), "--------------------------------------------\r\n");
    appendf(text, sizeof(text), "GRAND TOTAL (Rs)                   %9.2f\r\n", grand);
    appendf(text, sizeof(text), "Paid                               %9.2f\r\n", paid);
    appendf(text, sizeof(text), "Change returned                    %9.2f\r\n", change);
    appendf(text, sizeof(text), "============================================\r\n");
    appendf(text, sizeof(text), "      Thank you! Please visit again.\r\n");
    appendf(text, sizeof(text), "============================================\r\n\r\n");

    /* ---- save printed copy ---- */
    f = fopen(BILLTXT_FILE, "ab");
    if (f) { fwrite(text, 1, strlen(text), f); fclose(f); }

    /* ---- reduce stock ---- */
    for (c = cart; c != NULL; c = c->next) {
        p = findById(c->id);
        if (p) p->qty -= c->qty;
    }
    saveProducts();

    /* ---- bills.csv ---- */
    if (fileIsEmpty(BILLS_FILE)) {
        f = fopen(BILLS_FILE, "w");
        if (f) fprintf(f, "BillNo,Date,Time,Customer,SubTotal,Discount,GST,GrandTotal\n");
    } else f = fopen(BILLS_FILE, "a");
    if (f) {
        fprintf(f, "%d,%s,%s,%s,%.2f,%.2f,%.2f,%.2f\n", billNo, dateBuf, timeBuf, cust, sub, disc, gst, grand);
        fclose(f);
    }

    /* ---- sales.csv ---- */
    if (fileIsEmpty(SALES_FILE)) {
        f = fopen(SALES_FILE, "w");
        if (f) fprintf(f, "BillNo,Date,ProductID,Product,Qty,Rate,Amount\n");
    } else f = fopen(SALES_FILE, "a");
    if (f) {
        for (c = cart; c != NULL; c = c->next)
            fprintf(f, "%d,%s,%d,%s,%d,%.2f,%.2f\n", billNo, dateBuf, c->id, c->name, c->qty, c->price, c->total);
        fclose(f);
    }

    saveBillNo(billNo + 1);
    freeCart();

    /* ---- show the bill ---- */
    {
        HWND v = makeWin("InvBillView", "Customer Bill", 560, 590, hw, text);
        runModal(v, hw);
    }

    /* ---- low stock warning ---- */
    strcpy(warn, "Low stock warning:\n\n");
    for (p = head; p != NULL; p = p->next) {
        if (p->qty <= p->minStock && lowCount < 8) {
            sprintf(buf, " - %.30s (only %d left)\n", p->name, p->qty);
            strcat(warn, buf);
            lowCount++;
        }
    }
    if (lowCount > 0) MessageBoxA(hw, warn, "Low Stock", MB_ICONWARNING);

    DestroyWindow(hw);
}

LRESULT CALLBACK BillingProc(HWND hw, UINT msg, WPARAM wp, LPARAM lp) {
    HWND lv, t;
    NMHDR *nh;
    CartItem *c;

    switch (msg) {
    case WM_CREATE:
        billReady = 0;
        mk(hw, "STATIC", "Products  (double-click to add to cart)", 0, 10, 8, 420, 18, 0);
        lv = mkEx(hw, WS_EX_CLIENTEDGE, WC_LISTVIEW, "",
                  LVS_REPORT | LVS_SINGLESEL | LVS_SHOWSELALWAYS | WS_TABSTOP,
                  10, 28, 430, 300, IDB_PLIST);
        lvInit(lv);
        lvColumn(lv, 0, "ID", 50, 0);
        lvColumn(lv, 1, "Product", 190, 0);
        lvColumn(lv, 2, "Price", 90, 1);
        lvColumn(lv, 3, "In Stock", 80, 1);

        mk(hw, "STATIC", "Quantity:", 0, 10, 342, 60, 20, 0);
        mkEdit(hw, "1", ES_NUMBER, 75, 338, 60, 24, IDB_QTY);
        mkButton(hw, "Add to Cart  >>", 150, 336, 140, 30, IDB_ADD, 0);

        mk(hw, "STATIC", "Shopping Cart", 0, 460, 8, 300, 18, 0);
        lv = mkEx(hw, WS_EX_CLIENTEDGE, WC_LISTVIEW, "",
                  LVS_REPORT | LVS_SINGLESEL | LVS_SHOWSELALWAYS | WS_TABSTOP,
                  460, 28, 420, 300, IDB_CLIST);
        lvInit(lv);
        lvColumn(lv, 0, "ID", 45, 0);
        lvColumn(lv, 1, "Item", 150, 0);
        lvColumn(lv, 2, "Rate", 65, 1);
        lvColumn(lv, 3, "Qty", 45, 1);
        lvColumn(lv, 4, "Amount", 85, 1);
        mkButton(hw, "Remove Selected", 460, 336, 150, 30, IDB_REMOVE, 0);

        mk(hw, "STATIC", "Customer name:", 0, 10, 395, 110, 20, 0);
        mkEdit(hw, "", 0, 130, 392, 200, 24, IDB_CUST);
        mk(hw, "STATIC", "Discount %:", 0, 10, 430, 110, 20, 0);
        mkEdit(hw, "0", 0, 130, 427, 80, 24, IDB_DISC);
        mk(hw, "STATIC", "Amount received:", 0, 10, 465, 115, 20, 0);
        mkEdit(hw, "", 0, 130, 462, 130, 24, IDB_PAID);
        mk(hw, "STATIC", "(leave blank if exact amount)", 0, 130, 490, 200, 18, 0);

        mk(hw, "STATIC", "", 0, 460, 385, 420, 20, IDB_SUB);
        mk(hw, "STATIC", "", 0, 460, 410, 420, 20, IDB_DIS);
        mk(hw, "STATIC", "", 0, 460, 435, 420, 20, IDB_GST);
        t = mk(hw, "STATIC", "", 0, 460, 465, 420, 30, IDB_GRAND);
        SendMessage(t, WM_SETFONT, (WPARAM)hFontBold, TRUE);

        mkButton(hw, "GENERATE BILL", 460, 520, 200, 42, IDOK, 1);
        mkButton(hw, "Cancel", 680, 520, 200, 42, IDCANCEL, 0);

        billReady = 1;
        billRefreshProducts(hw);
        billRefreshCart(hw);
        return 0;

    case WM_NOTIFY:
        nh = (NMHDR *)lp;
        if (nh->code == NM_DBLCLK && nh->idFrom == IDB_PLIST) billAddAction(hw);
        return 0;

    case WM_COMMAND:
        switch (LOWORD(wp)) {
        case IDB_ADD:
            billAddAction(hw);
            break;
        case IDB_REMOVE:
            c = (CartItem *)lvSelParam(GetDlgItem(hw, IDB_CLIST));
            if (c == NULL) msgWarn(hw, "Select an item in the cart first.");
            else {
                removeFromCart(c);
                billRefreshProducts(hw);
                billRefreshCart(hw);
            }
            break;
        case IDB_DISC:
            if (HIWORD(wp) == EN_CHANGE && billReady) billRefreshCart(hw);
            break;
        case IDOK:
            generateBill(hw);
            break;
        case IDCANCEL:
            freeCart();
            DestroyWindow(hw);
            break;
        }
        return 0;

    case WM_CLOSE:
        freeCart();
        DestroyWindow(hw);
        return 0;
    }
    return DefWindowProc(hw, msg, wp, lp);
}

void openBilling(HWND parent) {
    HWND h;
    if (head == NULL) {
        msgWarn(parent, "No products in inventory. Add products first.");
        return;
    }
    freeCart();
    h = makeWin("InvBilling", "New Bill - Customer Billing", 890, 580, parent, NULL);
    runModal(h, parent);
}

/* =================================================================
 *                         SALES REPORT WINDOW
 * ================================================================= */
LRESULT CALLBACK ReportProc(HWND hw, UINT msg, WPARAM wp, LPARAM lp) {
    HWND lv;
    FILE *fp;
    char skip[200], date[20], tm_[20], cust[40], today[20], buf[200];
    int billNo, count = 0, todayCount = 0, row = 0;
    float sub, disc, gst, grand, total = 0, todayTotal = 0, totalGst = 0;
    time_t now;

    switch (msg) {
    case WM_CREATE:
        lv = mkEx(hw, WS_EX_CLIENTEDGE, WC_LISTVIEW, "",
                  LVS_REPORT | LVS_SINGLESEL | LVS_SHOWSELALWAYS,
                  10, 10, 740, 360, IDR_LIST);
        lvInit(lv);
        lvColumn(lv, 0, "Bill No", 70, 0);
        lvColumn(lv, 1, "Date", 90, 0);
        lvColumn(lv, 2, "Time", 80, 0);
        lvColumn(lv, 3, "Customer", 150, 0);
        lvColumn(lv, 4, "Sub Total", 85, 1);
        lvColumn(lv, 5, "Discount", 75, 1);
        lvColumn(lv, 6, "GST", 70, 1);
        lvColumn(lv, 7, "Grand Total", 100, 1);

        now = time(NULL);
        strftime(today, sizeof(today), "%d-%m-%Y", localtime(&now));
        fp = fopen(BILLS_FILE, "r");
        if (fp != NULL) {
            fgets(skip, sizeof(skip), fp);
            while (fscanf(fp, " %d,%19[^,],%19[^,],%39[^,],%f,%f,%f,%f",
                          &billNo, date, tm_, cust, &sub, &disc, &gst, &grand) == 8) {
                sprintf(buf, "%d", billNo);
                lvAdd(lv, row, buf, 0);
                lvSet(lv, row, 1, date);
                lvSet(lv, row, 2, tm_);
                lvSet(lv, row, 3, cust);
                sprintf(buf, "%.2f", sub);   lvSet(lv, row, 4, buf);
                sprintf(buf, "%.2f", disc);  lvSet(lv, row, 5, buf);
                sprintf(buf, "%.2f", gst);   lvSet(lv, row, 6, buf);
                sprintf(buf, "%.2f", grand); lvSet(lv, row, 7, buf);
                row++;
                count++;
                total += grand;
                totalGst += gst;
                if (strcmp(date, today) == 0) { todayCount++; todayTotal += grand; }
            }
            fclose(fp);
        }
        sprintf(buf, "Today (%s):  %d bill(s),  Rs %.2f      |      All time:  %d bill(s),  Rs %.2f   (GST: Rs %.2f)",
                today, todayCount, todayTotal, count, total, totalGst);
        mk(hw, "STATIC", buf, 0, 10, 385, 740, 22, IDR_SUMMARY);
        mkButton(hw, "Open in Excel", 230, 420, 140, 34, IDR_EXCEL, 0);
        mkButton(hw, "Close", 390, 420, 140, 34, IDCANCEL, 1);
        return 0;

    case WM_COMMAND:
        if (LOWORD(wp) == IDR_EXCEL) {
            ShellExecuteA(hw, "open", BILLS_FILE, NULL, NULL, SW_SHOWNORMAL);
        } else if (LOWORD(wp) == IDCANCEL || LOWORD(wp) == IDOK) {
            DestroyWindow(hw);
        }
        return 0;
    }
    return DefWindowProc(hw, msg, wp, lp);
}

void openReport(HWND parent) {
    HWND h = makeWin("InvReport", "Sales Report", 760, 470, parent, NULL);
    runModal(h, parent);
}

/* =================================================================
 *                           MAIN WINDOW
 * ================================================================= */
void refreshList(void) {
    Product *p;
    char filter[60], buf[160], idText[20];
    int row = 0, total = 0, low = 0, lowOnly;
    float value = 0;

    if (hList == NULL) return;
    GetWindowTextA(hSearch, filter, sizeof(filter));
    lowOnly = (SendMessage(hChkLow, BM_GETCHECK, 0, 0) == BST_CHECKED);

    ListView_DeleteAllItems(hList);
    for (p = head; p != NULL; p = p->next) {
        int isLow = (p->qty <= p->minStock);
        total++;
        value += p->price * p->qty;
        if (isLow) low++;

        if (lowOnly && !isLow) continue;
        sprintf(idText, "%d", p->id);
        if (filter[0] != '\0' && !containsIgnoreCase(p->name, filter) && strcmp(idText, filter) != 0)
            continue;

        lvAdd(hList, row, idText, (LPARAM)p);
        lvSet(hList, row, 1, p->name);
        sprintf(buf, "%.2f", p->price);  lvSet(hList, row, 2, buf);
        sprintf(buf, "%d", p->qty);      lvSet(hList, row, 3, buf);
        sprintf(buf, "%d", p->minStock); lvSet(hList, row, 4, buf);
        lvSet(hList, row, 5, p->qty == 0 ? "OUT OF STOCK" : (isLow ? "LOW STOCK" : "OK"));
        row++;
    }
    sprintf(buf, "  Total products: %d      Low / Out of stock: %d      Total stock value: Rs %.2f",
            total, low, value);
    SetWindowTextA(hStatus, buf);
}

void deleteSelected(HWND hw) {
    Product *target = (Product *)lvSelParam(hList);
    Product *p = head, *prev = NULL;
    char buf[120];

    if (target == NULL) { msgWarn(hw, "Select a product in the table first."); return; }
    sprintf(buf, "Delete \"%s\" permanently?", target->name);
    if (MessageBoxA(hw, buf, "Confirm Delete", MB_YESNO | MB_ICONQUESTION) != IDYES) return;

    while (p != NULL && p != target) { prev = p; p = p->next; }
    if (p == NULL) return;
    if (prev == NULL) head = p->next;
    else prev->next = p->next;
    free(p);
    saveProducts();
    refreshList();
}

void editSelected(HWND hw) {
    Product *p = (Product *)lvSelParam(hList);
    if (p == NULL) { msgWarn(hw, "Select a product in the table first."); return; }
    showProductForm(hw, p);
    refreshList();
}

LRESULT CALLBACK MainProc(HWND hw, UINT msg, WPARAM wp, LPARAM lp) {
    NMHDR *nh;
    NMLVCUSTOMDRAW *cd;
    Product *p;
    RECT rc;
    HDC hdc;

    switch (msg) {
    case WM_CREATE:
        hBannerBrush = CreateSolidBrush(RGB(30, 60, 114));
        hBanner = mk(hw, "STATIC", SHOP_NAME "  -  Inventory & Billing System",
                     SS_CENTER | SS_CENTERIMAGE, 0, 0, 900, 50, 0);
        SendMessage(hBanner, WM_SETFONT, (WPARAM)hFontBold, TRUE);

        mk(hw, "STATIC", "Search (name or ID):", 0, 12, 68, 130, 20, 0);
        hSearch = mkEdit(hw, "", 0, 145, 64, 220, 24, IDM_SEARCH);
        hChkLow = mk(hw, "BUTTON", "Show only low / out-of-stock items", BS_AUTOCHECKBOX,
                     390, 66, 280, 22, IDM_CHKLOW);

        mkButton(hw, "Add Product",     10, 98, 120, 32, IDM_ADD, 0);
        mkButton(hw, "Edit / Restock", 135, 98, 120, 32, IDM_EDIT, 0);
        mkButton(hw, "Delete",         260, 98, 120, 32, IDM_DELETE, 0);
        mkButton(hw, "NEW BILL",       385, 98, 130, 32, IDM_BILL, 0);
        mkButton(hw, "Sales Report",   520, 98, 120, 32, IDM_SALES, 0);
        mkButton(hw, "Open in Excel",  645, 98, 120, 32, IDM_EXCEL, 0);
        mkButton(hw, "Exit",           770, 98, 110, 32, IDM_EXIT, 0);

        hList = mkEx(hw, WS_EX_CLIENTEDGE, WC_LISTVIEW, "",
                     LVS_REPORT | LVS_SINGLESEL | LVS_SHOWSELALWAYS,
                     10, 140, 870, 380, IDM_LIST);
        lvInit(hList);
        lvColumn(hList, 0, "ID", 70, 0);
        lvColumn(hList, 1, "Product Name", 280, 0);
        lvColumn(hList, 2, "Price (Rs)", 110, 1);
        lvColumn(hList, 3, "Quantity", 90, 1);
        lvColumn(hList, 4, "Alert Level", 100, 1);
        lvColumn(hList, 5, "Status", 150, 0);

        hStatus = mk(hw, "STATIC", "", SS_SUNKEN, 10, 530, 870, 22, 0);
        refreshList();
        return 0;

    case WM_SIZE:
        GetClientRect(hw, &rc);
        MoveWindow(hBanner, 0, 0, rc.right, 50, TRUE);
        MoveWindow(hList, 10, 140, rc.right - 20, rc.bottom - 140 - 36, TRUE);
        MoveWindow(hStatus, 10, rc.bottom - 28, rc.right - 20, 22, TRUE);
        return 0;

    case WM_GETMINMAXINFO:
        ((MINMAXINFO *)lp)->ptMinTrackSize.x = 910;
        ((MINMAXINFO *)lp)->ptMinTrackSize.y = 400;
        return 0;

    case WM_CTLCOLORSTATIC:
        if ((HWND)lp == hBanner) {
            hdc = (HDC)wp;
            SetTextColor(hdc, RGB(255, 255, 255));
            SetBkColor(hdc, RGB(30, 60, 114));
            return (LRESULT)hBannerBrush;
        }
        break;

    case WM_NOTIFY:
        nh = (NMHDR *)lp;
        if (nh->idFrom == IDM_LIST) {
            if (nh->code == NM_DBLCLK) {
                editSelected(hw);
            } else if (nh->code == NM_CUSTOMDRAW) {
                cd = (NMLVCUSTOMDRAW *)lp;
                if (cd->nmcd.dwDrawStage == CDDS_PREPAINT) return CDRF_NOTIFYITEMDRAW;
                if (cd->nmcd.dwDrawStage == CDDS_ITEMPREPAINT) {
                    p = (Product *)cd->nmcd.lItemlParam;
                    cd->clrText = RGB(0, 0, 0);
                    if (p->qty == 0)                 cd->clrTextBk = RGB(255, 170, 170);
                    else if (p->qty <= p->minStock)  cd->clrTextBk = RGB(255, 238, 150);
                    else                             cd->clrTextBk = RGB(215, 245, 215);
                    return CDRF_NEWFONT;
                }
            }
        }
        return 0;

    case WM_COMMAND:
        switch (LOWORD(wp)) {
        case IDM_SEARCH:
            if (HIWORD(wp) == EN_CHANGE) refreshList();
            break;
        case IDM_CHKLOW:
            refreshList();
            break;
        case IDM_ADD:
            showProductForm(hw, NULL);
            refreshList();
            break;
        case IDM_EDIT:
            editSelected(hw);
            break;
        case IDM_DELETE:
            deleteSelected(hw);
            break;
        case IDM_BILL:
            openBilling(hw);
            refreshList();
            break;
        case IDM_SALES:
            openReport(hw);
            break;
        case IDM_EXCEL:
            saveProducts();
            ShellExecuteA(hw, "open", INVENTORY_FILE, NULL, NULL, SW_SHOWNORMAL);
            break;
        case IDM_EXIT:
            SendMessage(hw, WM_CLOSE, 0, 0);
            break;
        }
        return 0;

    case WM_CLOSE:
        if (MessageBoxA(hw, "Do you want to exit?", "Exit", MB_YESNO | MB_ICONQUESTION) == IDYES)
            DestroyWindow(hw);
        return 0;

    case WM_DESTROY:
        saveProducts();
        DeleteObject(hBannerBrush);
        PostQuitMessage(0);
        return 0;
    }
    return DefWindowProc(hw, msg, wp, lp);
}

/* =================================================================
 *                              WinMain
 * ================================================================= */
int WINAPI WinMain(HINSTANCE hI, HINSTANCE hPrev, LPSTR cmd, int show) {
    MSG m;
    INITCOMMONCONTROLSEX ic;
    (void)hPrev; (void)cmd;

    hInst = hI;
    ic.dwSize = sizeof(ic);
    ic.dwICC = ICC_LISTVIEW_CLASSES;
    InitCommonControlsEx(&ic);

    hFont     = CreateFontA(-14, 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET, 0, 0, DEFAULT_QUALITY, 0, "Segoe UI");
    hFontBold = CreateFontA(-22, 0, 0, 0, FW_BOLD,   0, 0, 0, DEFAULT_CHARSET, 0, 0, DEFAULT_QUALITY, 0, "Segoe UI");
    hFontMono = CreateFontA(-14, 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET, 0, 0, DEFAULT_QUALITY, FIXED_PITCH, "Consolas");

    regClass("InvLogin", LoginProc);
    regClass("InvForm", FormProc);
    regClass("InvBilling", BillingProc);
    regClass("InvBillView", BillViewProc);
    regClass("InvReport", ReportProc);
    regClass("InvMain", MainProc);

    loadProducts();

    if (!showLogin()) {
        freeProducts();
        return 0;
    }

    hMain = CreateWindowExA(0, "InvMain", "Shop Inventory & Billing System",
                            WS_OVERLAPPEDWINDOW | WS_VISIBLE,
                            (GetSystemMetrics(SM_CXSCREEN) - 910) / 2,
                            (GetSystemMetrics(SM_CYSCREEN) - 620) / 2,
                            910, 620, NULL, NULL, hInst, NULL);
    ShowWindow(hMain, show);
    UpdateWindow(hMain);

    while (GetMessage(&m, NULL, 0, 0) > 0) {
        TranslateMessage(&m);
        DispatchMessage(&m);
    }

    freeProducts();
    return (int)m.wParam;
}
