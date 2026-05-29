/*
 * 校园二手图书交易管理系统 - Win32 GUI 版
 *
 * 程序结构说明：
 * 1. 使用单链表保存图书和收藏记录，用户信息保存在固定长度数组中。
 * 2. 数据以 UTF-8 文本格式持久化到 books.dat、users.dat、favorites.dat。
 * 3. 界面全部使用 Win32 API 创建；启动时必须先登录，登录后才能进入主窗口。
 * 4. 图书发布、购买、下架、改价等操作都会绑定当前登录用户，用于权限校验。
 */
#define _CRT_SECURE_NO_WARNINGS
#define UNICODE
#define _UNICODE

#include <windows.h>
#include <commctrl.h>
#include <commdlg.h>
#include <shellapi.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <time.h>
#include <stdarg.h>
#include <wchar.h>

#pragma comment(lib, "comctl32.lib")
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "gdi32.lib")
#pragma comment(lib, "comdlg32.lib")
#pragma comment(lib, "shell32.lib")

/* ---------- 编译期常量与控件 ID ----------
 * Win32 的按钮、编辑框、列表等控件都通过整数 ID 发送 WM_COMMAND。
 * 对话框输入框统一放在 5000+，避免和系统内置 IDOK(1)、IDCANCEL(2) 冲突。
 */
#define APP_TITLE       L"校园二手图书交易管理系统"
#define MAX_STR         120       /* 通用文本字段长度：书名、出版社、联系方式等 */
#define MAX_USERS       50        /* 简化设计：用户保存在固定长度数组中 */
#define MAX_RESULTS     512       /* ListView 一次最多展示的图书节点数 */
#define BK_ID_LEN       10        /* 图书编号形如 BK001，预留结尾 '\0' */
#define ID_BASE         1000

#define ID_SEARCH       101       /* 顶部搜索框 */
#define ID_STATUS       102       /* 状态筛选下拉框 */
#define ID_CAT          103       /* 分类筛选下拉框 */
#define ID_BTN_ALL      201       /* 侧边栏：全部图书 */
#define ID_BTN_PUBLISH  202       /* 侧边栏：发布图书 */
#define ID_BTN_BUY      203       /* 侧边栏：购买选中 */
#define ID_BTN_OFF      204       /* 侧边栏：下架选中 */
#define ID_BTN_PRICE    205       /* 侧边栏：修改价格 */
#define ID_BTN_LOGIN    206       /* 侧边栏：切换账号 */
#define ID_BTN_REGISTER 207       /* 侧边栏：注册用户 */
#define ID_BTN_PERSONAL 208       /* 侧边栏：个人记录 */
#define ID_BTN_FAVORITE 209       /* 侧边栏：收藏/取消 */
#define ID_BTN_FAVVIEW  210       /* 侧边栏：我的收藏 */
#define ID_BTN_STATS    211       /* 侧边栏：统计报表 */
#define ID_BTN_BACKUP   212       /* 侧边栏：数据备份 */
#define ID_BTN_SAVE     213       /* 侧边栏：保存数据 */
#define ID_BTN_EXIT     214       /* 侧边栏：退出系统 */
#define ID_LIST         300       /* 图书列表 ListView */
#define ID_STAT1        310       /* 首页统计卡片 */
#define ID_STAT2        311
#define ID_STAT3        312
#define ID_STAT4        313
#define ID_LOGIN_REGISTER 401     /* 登录框里的“注册账号”按钮 */
#define ID_DLG_FIELD_BASE 5000
#define ID_DLG_FIELD(n) (ID_DLG_FIELD_BASE + (n))
#define ENC_FILE_MAGIC "CBTGENC1\n"
#define ENC_FILE_MAGIC_LEN 9

/* 图书状态：保存到 books.dat 时直接写入整数，显示时再转换为中文。 */
#define ST_ON_SALE      0
#define ST_SOLD         1
#define ST_OFF_SHELF    2

/* 图书分类：数组下标、筛选下拉框、统计报表都依赖这些值从 0 连续排列。 */
#define CAT_TEXTBOOK    0
#define CAT_NOVEL       1
#define CAT_COMPUTER    2
#define CAT_ECON        3
#define CAT_ENGLISH     4
#define CAT_SCIENCE     5
#define CAT_SOCIAL      6
#define CAT_EXAM        7

/* 图书记录。
 * 说明：
 * - 字符串字段在内存和数据文件中都按 UTF-8 保存。
 * - seller* 字段用于权限判断：只有卖家本人能改价/下架。
 * - buyer* 和 tradeTime 只在购买成功后写入。
 */
typedef struct {
    char bookId[BK_ID_LEN];       /* 系统生成编号，例如 BK001 */
    char title[MAX_STR];          /* 书名 */
    char isbn[MAX_STR];           /* ISBN */
    char author[MAX_STR];         /* 作者 */
    char publisher[MAX_STR];      /* 出版社 */
    double price;                 /* 售价 */
    int category;                 /* 分类，取 CAT_* 常量 */
    int condition;                /* 新旧程度，1 到 10 */
    char sellerId[20];            /* 卖家学号 */
    char sellerName[50];          /* 卖家姓名 */
    char sellerContact[MAX_STR];  /* 卖家联系方式 */
    int status;                   /* 状态，取 ST_* 常量 */
    char publishTime[MAX_STR];    /* 发布时间 */
    char buyerId[20];             /* 买家学号 */
    char buyerName[50];           /* 买家姓名 */
    char tradeTime[MAX_STR];      /* 成交时间 */
} Book;

/* 图书用单链表保存，便于追加、筛选和释放。
 * ListView 中保存的是 BookNode*，因此刷新列表后仍能直接定位到原始记录。
 */
typedef struct BookNode {
    Book data;
    struct BookNode* next;
} BookNode;

/* 用户记录。当前是教学/课程设计级别的明文密码存储，便于演示登录流程。 */
typedef struct {
    char userId[20];              /* 学号，也是登录账号 */
    char userName[50];            /* 姓名 */
    char contact[MAX_STR];        /* 邮箱或联系方式 */
    char password[20];            /* 密码 */
} User;

/* 收藏记录也用单链表保存，一条记录表示某个用户收藏了某本书。 */
typedef struct FavNode {
    char userId[20];              /* 收藏人学号 */
    char bookId[BK_ID_LEN];       /* 被收藏图书编号 */
    struct FavNode* next;
} FavNode;

/* 中文显示文本。
 * 注意：这些 char* 是 UTF-8，写到 Win32 宽字符控件前要通过 utf8_to_wide 转换。
 */
static const char* STATUS_STR[]   = {"在售", "已售", "已下架"};
static const char* CATEGORY_STR[] = {"教材类", "小说类", "计算机类", "经管类", "英语类", "自然科学类", "人文社科类", "考研类"};

/* ---------- 全局运行状态 ----------
 * 这是一个单文件 Win32 程序，窗口过程和功能函数都需要访问当前数据集；
 * 为了代码集中易读，这里使用全局变量保存链表、登录用户和控件句柄。
 */
static BookNode* bookHead = NULL;
static BookNode* bookTail = NULL;
static FavNode* favHead = NULL;
static int bookIdCounter = 0;     /* 根据已加载最大 BK 编号递增生成新编号 */
static User users[MAX_USERS];     /* 用户数组 */
static int userCount = 0;         /* 当前用户数 */
static User currentUser;          /* 当前登录用户 */
static int loggedIn = 0;          /* 是否已经登录 */
static int g_dataDecryptFailed = 0; /* 加密文件存在但当前 Windows 用户无法解密时置 1 */
static BookNode* g_view[MAX_RESULTS]; /* 当前列表视图对应的节点快照 */
static int g_viewCount = 0;

static HINSTANCE g_hInst;
static HWND g_hwndMain, g_sidebar, g_logo, g_sideSub, g_list, g_search, g_statusFilter, g_catFilter;
static HWND g_title, g_subtitle, g_detail, g_stat1, g_stat2, g_stat3, g_stat4, g_userInfo;
static HFONT g_font, g_fontTitle, g_fontSmall, g_fontBold;
static HBRUSH g_bgBrush, g_panelBrush, g_sidebarBrush;
static HWND g_navButtons[16];
static int g_navButtonCount = 0;
static int g_activeNav = ID_BTN_ALL;
static COLORREF C_BG = RGB(246,248,247), C_PANEL = RGB(255,255,255), C_PRIMARY = RGB(12,118,105), C_SIDE = RGB(30,45,54), C_MUTED = RGB(98,107,116), C_ACCENT = RGB(218,99,63);

/* 创建字体和画刷。
 * 所有窗口共用同一批 GDI 对象，程序退出时在 destroyGuiResources 中统一释放，
 * 避免每个控件重复创建字体导致资源泄漏。
 */
static void initGuiResources(void) {
    if (g_font) return;
    g_font=CreateFontW(18,0,0,0,FW_NORMAL,0,0,0,DEFAULT_CHARSET,OUT_DEFAULT_PRECIS,CLIP_DEFAULT_PRECIS,CLEARTYPE_QUALITY,DEFAULT_PITCH,L"Microsoft YaHei UI");
    g_fontTitle=CreateFontW(27,0,0,0,FW_BOLD,0,0,0,DEFAULT_CHARSET,OUT_DEFAULT_PRECIS,CLIP_DEFAULT_PRECIS,CLEARTYPE_QUALITY,DEFAULT_PITCH,L"Microsoft YaHei UI");
    g_fontSmall=CreateFontW(15,0,0,0,FW_NORMAL,0,0,0,DEFAULT_CHARSET,OUT_DEFAULT_PRECIS,CLIP_DEFAULT_PRECIS,CLEARTYPE_QUALITY,DEFAULT_PITCH,L"Microsoft YaHei UI");
    g_fontBold=CreateFontW(17,0,0,0,FW_SEMIBOLD,0,0,0,DEFAULT_CHARSET,OUT_DEFAULT_PRECIS,CLIP_DEFAULT_PRECIS,CLEARTYPE_QUALITY,DEFAULT_PITCH,L"Microsoft YaHei UI");
    g_bgBrush=CreateSolidBrush(C_BG);
    g_panelBrush=CreateSolidBrush(C_PANEL);
    g_sidebarBrush=CreateSolidBrush(C_SIDE);
}

/* 释放 initGuiResources 创建的 GDI 对象。
 * Win32 程序中 CreateFont/CreateSolidBrush 得到的对象需要显式 DeleteObject。
 */
static void destroyGuiResources(void) {
    if (g_font) { DeleteObject(g_font); g_font = NULL; }
    if (g_fontTitle) { DeleteObject(g_fontTitle); g_fontTitle = NULL; }
    if (g_fontSmall) { DeleteObject(g_fontSmall); g_fontSmall = NULL; }
    if (g_fontBold) { DeleteObject(g_fontBold); g_fontBold = NULL; }
    if (g_bgBrush) { DeleteObject(g_bgBrush); g_bgBrush = NULL; }
    if (g_panelBrush) { DeleteObject(g_panelBrush); g_panelBrush = NULL; }
    if (g_sidebarBrush) { DeleteObject(g_sidebarBrush); g_sidebarBrush = NULL; }
}

/* ---------- 编码与工具 ----------
 * 数据文件采用 UTF-8，Win32 的 W 系列 API 使用 UTF-16 宽字符。
 * 所有从文件/char 缓冲区进入窗口的文本都要 UTF-8 -> wchar_t；
 * 所有从窗口编辑框读出的文本都要 wchar_t -> UTF-8 后再保存。
 */
static void utf8_to_wide(const char* s, wchar_t* out, int outCount) {
    if (!s) { out[0] = 0; return; }
    MultiByteToWideChar(CP_UTF8, 0, s, -1, out, outCount);
    out[outCount - 1] = 0;
}

static void wide_to_utf8(const wchar_t* ws, char* out, int outCount) {
    if (!ws) { out[0] = 0; return; }
    WideCharToMultiByte(CP_UTF8, 0, ws, -1, out, outCount, NULL, NULL);
    out[outCount - 1] = 0;
}

static void set_text_utf8(HWND h, const char* s) {
    wchar_t w[1024];
    utf8_to_wide(s, w, 1024);
    SetWindowTextW(h, w);
}

static void get_text_utf8(HWND h, char* out, int outCount) {
    wchar_t w[1024];
    GetWindowTextW(h, w, 1024);
    wide_to_utf8(w, out, outCount);
}

static void msg_info(const wchar_t* text) { MessageBoxW(g_hwndMain, text, APP_TITLE, MB_OK | MB_ICONINFORMATION); }
static void msg_warn(const wchar_t* text) { MessageBoxW(g_hwndMain, text, APP_TITLE, MB_OK | MB_ICONWARNING); }
static int msg_confirm(const wchar_t* text) { return MessageBoxW(g_hwndMain, text, APP_TITLE, MB_YESNO | MB_ICONQUESTION) == IDYES; }

/* 生成统一格式的时间字符串，用于发布时间、成交时间和备份文件名。 */
static void getCurrentTimeStr(char* buf, int size) {
    time_t now = time(NULL);
    struct tm* t = localtime(&now);
    strftime(buf, size, "%Y-%m-%d %H:%M:%S", t);
}

/* 根据当前最大编号生成下一本书的编号。
 * loadBooks 会先扫描已有 BKxxx 的最大值，因此重启程序后编号不会从头开始。
 */
static void generateBookId(char* buf) {
    bookIdCounter++;
    sprintf(buf, "BK%03d", bookIdCounter);
}

/* 遍历图书链表并返回节点数量。 */
static int countBooks(void) {
    int c = 0; BookNode* p = bookHead;
    while (p) { c++; p = p->next; }
    return c;
}

/* 简单模糊匹配：只要 title 中包含 kw 即认为匹配。
 * 本程序的搜索会分别对书名、作者、ISBN、卖家调用它。
 */
static int keywordMatch(const char* title, const char* kw) {
    if (!kw || strlen(kw) == 0) return 1;
    return strstr(title, kw) != NULL;
}

/* 将图书追加到链表尾部，保持插入顺序。 */
static void insertBookNode(Book b) {
    BookNode* node = (BookNode*)calloc(1, sizeof(BookNode));
    if (!node) return;
    node->data = b;
    if (!bookHead) bookHead = bookTail = node;
    else { bookTail->next = node; bookTail = node; }
}

/* 根据图书编号查找链表节点，收藏列表恢复时会用到。 */
static BookNode* findBookById(const char* id) {
    BookNode* p = bookHead;
    while (p) {
        if (strcmp(p->data.bookId, id) == 0) return p;
        p = p->next;
    }
    return NULL;
}

/* 释放所有图书节点，通常在重新加载或程序退出时调用。 */
static void freeBookList(void) {
    BookNode* p = bookHead;
    while (p) { BookNode* n = p->next; free(p); p = n; }
    bookHead = bookTail = NULL;
}

/* 释放所有收藏节点。 */
static void freeFavList(void) {
    FavNode* p = favHead;
    while (p) { FavNode* n = p->next; free(p); p = n; }
    favHead = NULL;
}

/* 判断指定用户是否已经收藏指定图书。 */
static int isFavorite(const char* uid, const char* bookId) {
    FavNode* p = favHead;
    while (p) {
        if (strcmp(p->userId, uid) == 0 && strcmp(p->bookId, bookId) == 0) return 1;
        p = p->next;
    }
    return 0;
}

/* 添加收藏记录。若已收藏则直接返回，避免重复记录。 */
static void addFavorite(const char* uid, const char* bookId) {
    if (isFavorite(uid, bookId)) return;
    FavNode* node = (FavNode*)calloc(1, sizeof(FavNode));
    strcpy(node->userId, uid);
    strcpy(node->bookId, bookId);
    node->next = favHead;
    favHead = node;
}

/* 取消收藏：在单链表中找到目标节点并断链释放。 */
static void removeFavorite(const char* uid, const char* bookId) {
    FavNode *p = favHead, *prev = NULL;
    while (p) {
        if (strcmp(p->userId, uid) == 0 && strcmp(p->bookId, bookId) == 0) {
            if (prev) prev->next = p->next; else favHead = p->next;
            free(p); return;
        }
        prev = p; p = p->next;
    }
}

/* ---------- 文件读写 ----------
 * 内存中的数据仍然组织成简单的管道符分隔文本：
 * users.dat:     userId|userName|contact|password
 * books.dat:     bookId|title|isbn|author|publisher|price|category|condition|sellerId|...
 * favorites.dat: userId|bookId
 * 写入磁盘时会先用 Windows DPAPI 加密，再加 ENC_FILE_MAGIC 文件头。
 * 如果读取到没有加密头的旧文件，会按明文兼容读取；下次保存会自动迁移为密文。
 */
/* 动态字符串缓冲区，用于先把数据表序列化到内存，再统一加密落盘。 */
typedef struct {
    char* data;
    int len;
    int cap;
} TextBuffer;

static int tb_init(TextBuffer* b) {
    b->cap = 4096;
    b->len = 0;
    b->data = (char*)malloc(b->cap);
    if (!b->data) return 0;
    b->data[0] = 0;
    return 1;
}

static void tb_free(TextBuffer* b) {
    free(b->data);
    b->data = NULL;
    b->len = b->cap = 0;
}

static int tb_appendf(TextBuffer* b, const char* fmt, ...) {
    for (;;) {
        va_list ap;
        va_start(ap, fmt);
        int n = vsnprintf(b->data + b->len, b->cap - b->len, fmt, ap);
        va_end(ap);
        if (n >= 0 && b->len + n < b->cap) {
            b->len += n;
            return 1;
        }
        int newCap = b->cap * 2;
        while (n > 0 && b->len + n >= newCap) newCap *= 2;
        char* p = (char*)realloc(b->data, newCap);
        if (!p) return 0;
        b->data = p;
        b->cap = newCap;
    }
}

static int readRawFile(const char* path, BYTE** out, DWORD* outLen) {
    FILE* f = fopen(path, "rb");
    if (!f) return 0;
    if (fseek(f, 0, SEEK_END) != 0) { fclose(f); return 0; }
    long size = ftell(f);
    if (size < 0) { fclose(f); return 0; }
    rewind(f);
    BYTE* data = (BYTE*)malloc(size > 0 ? (size_t)size : 1);
    if (!data) { fclose(f); return 0; }
    if (size > 0 && fread(data, 1, (size_t)size, f) != (size_t)size) {
        free(data); fclose(f); return 0;
    }
    fclose(f);
    *out = data;
    *outLen = (DWORD)size;
    return 1;
}

/* 读取数据文件。
 * - 加密文件：校验 ENC_FILE_MAGIC 后用 CryptUnprotectData 解密。
 * - 旧明文文件：直接复制为文本，便于自动迁移。
 */
static int readDataFile(const char* path, char** outText) {
    BYTE* raw = NULL;
    DWORD rawLen = 0;
    if (!readRawFile(path, &raw, &rawLen)) return 0;

    if (rawLen >= ENC_FILE_MAGIC_LEN && memcmp(raw, ENC_FILE_MAGIC, ENC_FILE_MAGIC_LEN) == 0) {
        DATA_BLOB in, out;
        memset(&in, 0, sizeof(in));
        memset(&out, 0, sizeof(out));
        in.pbData = raw + ENC_FILE_MAGIC_LEN;
        in.cbData = rawLen - ENC_FILE_MAGIC_LEN;
        if (!CryptUnprotectData(&in, NULL, NULL, NULL, NULL, CRYPTPROTECT_UI_FORBIDDEN, &out)) {
            g_dataDecryptFailed = 1;
            free(raw);
            return 0;
        }
        char* text = (char*)malloc(out.cbData + 1);
        if (!text) {
            LocalFree(out.pbData);
            free(raw);
            return 0;
        }
        memcpy(text, out.pbData, out.cbData);
        text[out.cbData] = 0;
        LocalFree(out.pbData);
        free(raw);
        *outText = text;
        return 1;
    }

    char* text = (char*)malloc(rawLen + 1);
    if (!text) { free(raw); return 0; }
    memcpy(text, raw, rawLen);
    text[rawLen] = 0;
    free(raw);
    *outText = text;
    return 1;
}

/* 写入数据文件。
 * DPAPI 会把密钥交给 Windows 当前用户保护；复制到其他用户/机器通常无法解密。
 */
static int writeDataFile(const char* path, const char* text, int len) {
    DATA_BLOB in, out;
    const char emptyText = '\n';
    memset(&in, 0, sizeof(in));
    memset(&out, 0, sizeof(out));
    if (len <= 0) { text = &emptyText; len = 1; }
    in.pbData = (BYTE*)text;
    in.cbData = (DWORD)len;
    if (!CryptProtectData(&in, L"CampusBookTradeData", NULL, NULL, NULL, CRYPTPROTECT_UI_FORBIDDEN, &out)) return 0;

    FILE* f = fopen(path, "wb");
    if (!f) {
        LocalFree(out.pbData);
        return 0;
    }
    int ok = 1;
    if (fwrite(ENC_FILE_MAGIC, 1, ENC_FILE_MAGIC_LEN, f) != ENC_FILE_MAGIC_LEN) ok = 0;
    if (ok && fwrite(out.pbData, 1, out.cbData, f) != out.cbData) ok = 0;
    fclose(f);
    LocalFree(out.pbData);
    return ok;
}

static char* nextLine(char** cursor) {
    if (!cursor || !*cursor || **cursor == 0) return NULL;
    char* line = *cursor;
    char* end = strchr(line, '\n');
    if (end) {
        *end = 0;
        *cursor = end + 1;
    } else {
        *cursor = line + strlen(line);
    }
    line[strcspn(line, "\r")] = 0;
    return line;
}

/* 加载用户文件。
 * 返回 1 表示打开并读取成功，返回 0 表示文件不存在或无法打开。
 */
static int loadUsers(void) {
    char* text = NULL;
    if (!readDataFile("users.dat", &text)) return 0;
    userCount = 0;
    char* cursor = text;
    char* line;
    while ((line = nextLine(&cursor)) && userCount < MAX_USERS) {
        if (strlen(line) < 3) continue;
        char* p1 = strtok(line, "|"); char* p2 = strtok(NULL, "|"); char* p3 = strtok(NULL, "|"); char* p4 = strtok(NULL, "|");
        if (p1) strcpy(users[userCount].userId, p1);
        if (p2) strcpy(users[userCount].userName, p2);
        if (p3) strcpy(users[userCount].contact, p3);
        if (p4) strcpy(users[userCount].password, p4);
        userCount++;
    }
    free(text); return 1;
}

/* 保存用户数组到 users.dat。 */
static int saveUsers(void) {
    TextBuffer b;
    if (!tb_init(&b)) return 0;
    for (int i = 0; i < userCount; i++)
        if (!tb_appendf(&b, "%s|%s|%s|%s\n", users[i].userId, users[i].userName, users[i].contact, users[i].password)) { tb_free(&b); return 0; }
    int ok = writeDataFile("users.dat", b.data, b.len);
    tb_free(&b);
    return ok;
}

/* 加载图书文件，并重建 bookHead/bookTail 链表。
 * 读取时同步计算最大 BK 编号，供后续 generateBookId 继续递增。
 */
static int loadBooks(void) {
    char* text = NULL;
    if (!readDataFile("books.dat", &text)) return 0;
    freeBookList();
    char line[2048]; int maxC = 0;
    char* cursor = text;
    char* src;
    while ((src = nextLine(&cursor))) {
        if (strlen(src) < 3) continue;
        strncpy(line, src, sizeof(line) - 1);
        line[sizeof(line) - 1] = 0;
        Book b; memset(&b, 0, sizeof(Book));
        char* tok = strtok(line, "|"); if (tok) strcpy(b.bookId, tok);
        tok = strtok(NULL, "|"); if (tok) strcpy(b.title, tok);
        tok = strtok(NULL, "|"); if (tok) strcpy(b.isbn, tok);
        tok = strtok(NULL, "|"); if (tok) strcpy(b.author, tok);
        tok = strtok(NULL, "|"); if (tok) strcpy(b.publisher, tok);
        tok = strtok(NULL, "|"); if (tok) b.price = atof(tok);
        tok = strtok(NULL, "|"); if (tok) b.category = atoi(tok);
        tok = strtok(NULL, "|"); if (tok) b.condition = atoi(tok);
        tok = strtok(NULL, "|"); if (tok) strcpy(b.sellerId, tok);
        tok = strtok(NULL, "|"); if (tok) strcpy(b.sellerName, tok);
        tok = strtok(NULL, "|"); if (tok) strcpy(b.sellerContact, tok);
        tok = strtok(NULL, "|"); if (tok) b.status = atoi(tok);
        tok = strtok(NULL, "|"); if (tok) strcpy(b.publishTime, tok);
        tok = strtok(NULL, "|"); if (tok) strcpy(b.buyerId, tok);
        tok = strtok(NULL, "|"); if (tok) strcpy(b.buyerName, tok);
        tok = strtok(NULL, "|"); if (tok) strcpy(b.tradeTime, tok);
        /* 防止手工改坏数据文件后数组越界。 */
        if (b.category < 0 || b.category > 7) b.category = 0;
        if (b.status < 0 || b.status > 2) b.status = 0;
        insertBookNode(b);
        if (strncmp(b.bookId, "BK", 2) == 0) { int n = atoi(b.bookId + 2); if (n > maxC) maxC = n; }
    }
    bookIdCounter = maxC;
    free(text); return 1;
}

/* 保存图书链表到 books.dat。 */
static int saveBooks(void) {
    TextBuffer buf;
    if (!tb_init(&buf)) return 0;
    BookNode* p = bookHead;
    while (p) {
        Book* book = &p->data;
        if (!tb_appendf(&buf, "%s|%s|%s|%s|%s|%.2f|%d|%d|%s|%s|%s|%d|%s|%s|%s|%s\n",
            book->bookId,book->title,book->isbn,book->author,book->publisher,book->price,book->category,book->condition,
            book->sellerId,book->sellerName,book->sellerContact,book->status,book->publishTime,book->buyerId,book->buyerName,book->tradeTime)) { tb_free(&buf); return 0; }
        p = p->next;
    }
    int ok = writeDataFile("books.dat", buf.data, buf.len);
    tb_free(&buf);
    return ok;
}

/* 加载收藏文件，并重建 favHead 链表。 */
static int loadFavorites(void) {
    char* text = NULL;
    if (!readDataFile("favorites.dat", &text)) return 0;
    freeFavList();
    char* cursor = text;
    char* line;
    while ((line = nextLine(&cursor))) {
        char* p1 = strtok(line, "|"); char* p2 = strtok(NULL, "|");
        if (p1 && p2) { FavNode* node = (FavNode*)calloc(1, sizeof(FavNode)); strcpy(node->userId,p1); strcpy(node->bookId,p2); node->next=favHead; favHead=node; }
    }
    free(text); return 1;
}

/* 保存收藏链表到 favorites.dat。 */
static int saveFavorites(void) {
    TextBuffer b;
    if (!tb_init(&b)) return 0;
    FavNode* p = favHead;
    while (p) { if (!tb_appendf(&b, "%s|%s\n", p->userId, p->bookId)) { tb_free(&b); return 0; } p = p->next; }
    int ok = writeDataFile("favorites.dat", b.data, b.len);
    tb_free(&b);
    return ok;
}

/* 将当前图书数据备份到 backup/books_时间戳.dat。 */
static int backupData(void) {
    CreateDirectoryW(L"backup", NULL);
    char t[MAX_STR]; getCurrentTimeStr(t, MAX_STR);
    /* Windows 文件名不能包含冒号，时间戳里的 ':' 和空格替换成 '_'。 */
    for (int i=0; t[i]; i++) if (t[i]==':' || t[i]==' ') t[i]='_';
    char fn[260]; sprintf(fn, "backup/books_%s.dat", t);
    TextBuffer out;
    if (!tb_init(&out)) return 0;
    BookNode* p = bookHead;
    while (p) {
        Book* b = &p->data;
        if (!tb_appendf(&out, "%s|%s|%s|%s|%s|%.2f|%d|%d|%s|%s|%s|%d|%s|%s|%s|%s\n",
            b->bookId,b->title,b->isbn,b->author,b->publisher,b->price,b->category,b->condition,
            b->sellerId,b->sellerName,b->sellerContact,b->status,b->publishTime,b->buyerId,b->buyerName,b->tradeTime)) { tb_free(&out); return 0; }
        p=p->next;
    }
    int ok = writeDataFile(fn, out.data, out.len);
    tb_free(&out);
    return ok;
}

/* ---------- 测试数据 ----------
 * 第一次启动或数据文件为空时写入一批演示数据，方便直接体验系统。
 * 同时补齐图书中出现过的卖家/买家学号，保证“个人记录”和权限判断能对上。
 */
static void addUser(const char* uid, const char* name, const char* contact, const char* pwd) {
    /* 避免每次启动都重复追加同一个默认用户。 */
    for (int i = 0; i < userCount; i++) {
        if (strcmp(users[i].userId, uid) == 0) return;
    }
    if (userCount >= MAX_USERS) return;
    strcpy(users[userCount].userId, uid); strcpy(users[userCount].userName, name); strcpy(users[userCount].contact, contact); strcpy(users[userCount].password, pwd); userCount++;
}

static void initDefaultUsers(void) {
    addUser("202505486633","朱越","xyzy11230719@qq.com","123456");
    addUser("2021001","张明","zhangming@qq.com","1234");
    addUser("2021002","李华","lihua@163.com","1234");
    addUser("2021003","王芳","wangfang@126.com","1234");
    addUser("2021004","刘洋","liuyang@outlook.com","1234");
    addUser("2021005","赵磊","zhaolei@qq.com","1234");
    addUser("2021006","孙婷","sunting@qq.com","1234");
    addUser("2021007","陈静","chenjing@163.com","1234");
    addUser("2021008","周杰","zhoujie@qq.com","1234");
    addUser("202100266256","李华","lihua@163.com","1234");
    addUser("202200356552","王芳","wangfang@126.com","1234");
    addUser("202500458455","刘洋","liuyang@outlook.com","1234");
    addUser("202600556523","赵磊","zhaolei@qq.com","1234");
    addUser("202607562326","孙婷","sunting@qq.com","1234");
    saveUsers();
}

static void addTestBook(const char* title, const char* isbn, const char* author, const char* publisher, double price, int category, int condition, int status, const char* sellerId, const char* sellerName, const char* sellerContact, const char* publishTime, const char* buyerId, const char* buyerName, const char* tradeTime) {
    Book b; memset(&b, 0, sizeof(Book)); generateBookId(b.bookId);
    strcpy(b.title,title); strcpy(b.isbn,isbn); strcpy(b.author,author); strcpy(b.publisher,publisher);
    b.price=price; b.category=category; b.condition=condition; b.status=status;
    strcpy(b.sellerId,sellerId); strcpy(b.sellerName,sellerName); strcpy(b.sellerContact,sellerContact);
    strcpy(b.publishTime,publishTime); strcpy(b.buyerId,buyerId); strcpy(b.buyerName,buyerName); strcpy(b.tradeTime,tradeTime);
    insertBookNode(b);
}
static void initTestData(void) {
    addTestBook("高等数学(同济第七版)","978-7-04-039663-8","同济大学数学系","高等教育出版社",15.0,CAT_TEXTBOOK,7,ST_SOLD,"2021001","张明","zhangming@qq.com","2026-01-05 09:00:00","2021005","赵磊","2026-01-15 10:30:00");
    addTestBook("线性代数","978-7-04-039664-5","同济大学数学系","高等教育出版社",12.0,CAT_TEXTBOOK,8,ST_ON_SALE,"2021001","张明","zhangming@qq.com","2026-01-05 09:05:00","","","");
    addTestBook("大学物理","978-7-302-12345-6","张三慧","清华大学出版社",18.0,CAT_SCIENCE,6,ST_SOLD,"2021002","李华","lihua@163.com","2026-01-08 14:20:00","2021006","孙婷","2026-02-10 16:00:00");
    addTestBook("C程序设计(第五版)","978-7-302-56789-0","谭浩强","清华大学出版社",20.0,CAT_COMPUTER,9,ST_SOLD,"2021003","王芳","wangfang@126.com","2026-01-10 08:30:00","2021008","周杰","2026-02-01 09:00:00");
    addTestBook("数据结构(C语言版)","978-7-302-33064-8","严蔚敏","清华大学出版社",22.0,CAT_COMPUTER,7,ST_ON_SALE,"2021003","王芳","wangfang@126.com","2026-01-10 08:35:00","","","");
    addTestBook("计算机网络(第七版)","978-7-121-35489-2","谢希仁","电子工业出版社",25.0,CAT_COMPUTER,8,ST_ON_SALE,"2021003","王芳","wangfang@126.com","2026-01-12 10:00:00","","","");
    addTestBook("操作系统(第四版)","978-7-5606-3350-3","汤小丹","西安电子科技大学出版社",19.0,CAT_COMPUTER,6,ST_OFF_SHELF,"2021004","刘洋","liuyang@outlook.com","2026-01-15 11:00:00","","","");
    addTestBook("三体","978-7-5366-9293-0","刘慈欣","重庆出版社",35.0,CAT_NOVEL,9,ST_SOLD,"2021005","赵磊","zhaolei@qq.com","2026-01-20 15:30:00","2021002","李华","2026-01-25 12:00:00");
    addTestBook("活着","978-7-5063-6615-2","余华","作家出版社",15.0,CAT_NOVEL,7,ST_ON_SALE,"2021005","赵磊","zhaolei@qq.com","2026-01-20 15:35:00","","","");
    addTestBook("百年孤独","978-7-5442-5556-7","马尔克斯","南海出版公司",30.0,CAT_NOVEL,8,ST_ON_SALE,"2021006","孙婷","sunting@qq.com","2026-02-01 09:00:00","","","");
    addTestBook("经济学原理(微观)","978-7-301-15091-2","曼昆","北京大学出版社",28.0,CAT_ECON,8,ST_ON_SALE,"2021007","陈静","chenjing@163.com","2026-02-05 10:00:00","","","");
    addTestBook("算法导论(第三版)","978-7-111-40701-0","科尔曼","机械工业出版社",40.0,CAT_COMPUTER,9,ST_ON_SALE,"2021008","周杰","zhoujie@qq.com","2026-03-15 11:00:00","","","");
    addTestBook("Python编程从入门到实践","978-7-115-45678-9","埃里克·马瑟斯","人民邮电出版社",30.0,CAT_COMPUTER,9,ST_ON_SALE,"2021004","刘洋","liuyang@outlook.com","2026-04-15 09:00:00","","","");
    initDefaultUsers();
    saveBooks();
}
static void initSystem(void) {
    int loaded = loadBooks(); loadUsers(); loadFavorites();
    if (g_dataDecryptFailed) return;
    /* books.dat 不存在或没有任何图书时，初始化演示数据。 */
    if (!loaded || countBooks() == 0) initTestData();
    /* 即使 books.dat 已存在，也确保 users.dat 至少有可登录的默认账号。 */
    initDefaultUsers();
    /* 立即保存一次，把旧明文文件迁移为 DPAPI 加密文件，并创建空的加密收藏文件。 */
    saveBooks(); saveUsers(); saveFavorites();
}

/* ---------- GUI 创建辅助 ----------
 * Win32 控件创建参数较长，这里封装常用的按钮、标签、输入框和下拉框。
 * 这样主窗口/对话框代码只关注位置、文本和 ID。
 */
static HWND ctl(HWND parent, const wchar_t* cls, const wchar_t* text, DWORD style, int x, int y, int w, int h, int id) {
    HWND hwnd = CreateWindowExW(0, cls, text, style, x, y, w, h, parent, (HMENU)(INT_PTR)id, g_hInst, NULL);
    SendMessageW(hwnd, WM_SETFONT, (WPARAM)g_font, TRUE);
    return hwnd;
}
static HWND btn(HWND parent, const wchar_t* text, int x, int y, int w, int h, int id) {
    return ctl(parent, L"BUTTON", text, WS_CHILD|WS_VISIBLE|BS_PUSHBUTTON, x, y, w, h, id);
}
static HWND navBtn(HWND parent, const wchar_t* text, int x, int y, int w, int h, int id) {
    /* 侧边栏按钮使用 BS_OWNERDRAW，由 drawNavButton 统一绘制颜色和选中状态。 */
    HWND b = CreateWindowExW(0, L"BUTTON", text, WS_CHILD|WS_VISIBLE|BS_OWNERDRAW, x, y, w, h, parent, (HMENU)(INT_PTR)id, g_hInst, NULL);
    SendMessageW(b, WM_SETFONT, (WPARAM)g_fontBold, TRUE);
    if (g_navButtonCount < (int)(sizeof(g_navButtons) / sizeof(g_navButtons[0]))) g_navButtons[g_navButtonCount++] = b;
    return b;
}
static HWND lbl(HWND parent, const wchar_t* text, int x, int y, int w, int h) {
    return ctl(parent, L"STATIC", text, WS_CHILD|WS_VISIBLE|SS_LEFT, x, y, w, h, 0);
}
static HWND edit(HWND parent, int x, int y, int w, int h, int id) {
    HWND e = CreateWindowExW(WS_EX_CLIENTEDGE, L"EDIT", L"", WS_CHILD|WS_VISIBLE|ES_AUTOHSCROLL, x, y, w, h, parent, (HMENU)(INT_PTR)id, g_hInst, NULL);
    SendMessageW(e, WM_SETFONT, (WPARAM)g_font, TRUE); return e;
}
static HWND passwordEdit(HWND parent, int x, int y, int w, int h, int id) {
    HWND e = CreateWindowExW(WS_EX_CLIENTEDGE, L"EDIT", L"", WS_CHILD|WS_VISIBLE|ES_PASSWORD|ES_AUTOHSCROLL, x, y, w, h, parent, (HMENU)(INT_PTR)id, g_hInst, NULL);
    SendMessageW(e, WM_SETFONT, (WPARAM)g_font, TRUE); return e;
}
static HWND combo(HWND parent, int x, int y, int w, int h, int id) {
    HWND c = CreateWindowExW(0, WC_COMBOBOXW, L"", WS_CHILD|WS_VISIBLE|CBS_DROPDOWNLIST, x, y, w, h, parent, (HMENU)(INT_PTR)id, g_hInst, NULL);
    SendMessageW(c, WM_SETFONT, (WPARAM)g_font, TRUE); return c;
}
static HWND statCard(HWND parent, int x, int y, int w, int h, int id) {
    /* 首页统计块也使用自绘，避免默认 STATIC 灰底显得粗糙。 */
    HWND s = CreateWindowExW(0, L"STATIC", L"", WS_CHILD|WS_VISIBLE|SS_OWNERDRAW, x, y, w, h, parent, (HMENU)(INT_PTR)id, g_hInst, NULL);
    SendMessageW(s, WM_SETFONT, (WPARAM)g_fontBold, TRUE); return s;
}

/* 设置当前高亮的侧边栏按钮，并通知所有导航按钮重绘。 */
static void setActiveNav(int id) {
    g_activeNav = id;
    for (int i = 0; i < g_navButtonCount; i++) InvalidateRect(g_navButtons[i], NULL, TRUE);
}

/* 刷新右上角当前登录用户信息。 */
static void updateHeader(void) {
    if (!g_userInfo) return;
    char buf[256];
    if (loggedIn) sprintf(buf, "当前用户：%s（%s）", currentUser.userName, currentUser.userId);
    else strcpy(buf, "当前状态：未登录");
    set_text_utf8(g_userInfo, buf);
}

/* 统计当前全部图书的数量、状态分布和成交金额。 */
static void calcStats(int* total, int* onSale, int* sold, int* off, double* amount) {
    *total = *onSale = *sold = *off = 0; *amount = 0;
    BookNode* p = bookHead;
    while (p) {
        (*total)++;
        if (p->data.status == ST_ON_SALE) (*onSale)++;
        else if (p->data.status == ST_SOLD) { (*sold)++; *amount += p->data.price; }
        else (*off)++;
        p = p->next;
    }
}

/* 将统计结果写入四个首页卡片。 */
static void updateCards(void) {
    int total,onSale,sold,off; double amount;
    calcStats(&total,&onSale,&sold,&off,&amount);
    wchar_t w[128];
    swprintf(w, 128, L"总图书\r\n%d 本", total); SetWindowTextW(g_stat1, w);
    swprintf(w, 128, L"在售\r\n%d 本", onSale); SetWindowTextW(g_stat2, w);
    swprintf(w, 128, L"已售\r\n%d 本", sold); SetWindowTextW(g_stat3, w);
    swprintf(w, 128, L"成交额\r\n%.2f 元", amount); SetWindowTextW(g_stat4, w);
}

/* 给 ListView 添加一列。 */
static void listAddCol(int i, int w, const wchar_t* title) {
    LVCOLUMNW c; memset(&c,0,sizeof(c)); c.mask = LVCF_TEXT|LVCF_WIDTH|LVCF_SUBITEM; c.pszText=(LPWSTR)title; c.cx=w; c.iSubItem=i;
    ListView_InsertColumn(g_list, i, &c);
}

/* 初始化图书列表的列和显示样式。 */
static void initListView(void) {
    ListView_SetExtendedListViewStyle(g_list, LVS_EX_FULLROWSELECT | LVS_EX_DOUBLEBUFFER | LVS_EX_LABELTIP);
    listAddCol(0, 75, L"编号"); listAddCol(1, 220, L"书名"); listAddCol(2, 130, L"作者"); listAddCol(3, 100, L"类别");
    listAddCol(4, 80, L"售价"); listAddCol(5, 80, L"状态"); listAddCol(6, 80, L"新旧"); listAddCol(7, 150, L"卖家"); listAddCol(8, 170, L"发布时间");
}

/* 设置 ListView 某一行某一列的文本。 */
static void setLVText(int row, int col, const char* s) {
    wchar_t w[512]; utf8_to_wide(s, w, 512);
    ListView_SetItemText(g_list, row, col, w);
}

/* 用传入的 BookNode* 数组刷新 ListView。
 * arr 只是筛选结果视图，不改变原始链表。
 */
static void refreshList(BookNode** arr, int count) {
    ListView_DeleteAllItems(g_list);
    g_viewCount = 0;
    for (int i=0; i<count && i<MAX_RESULTS; i++) {
        g_view[i] = arr[i]; g_viewCount++;
        /* lParam 保存原始 BookNode*，用户选中行后可以直接拿到链表节点。 */
        LVITEMW item; memset(&item,0,sizeof(item)); item.mask=LVIF_TEXT|LVIF_PARAM; item.iItem=i; item.pszText=L""; item.lParam=(LPARAM)arr[i];
        ListView_InsertItem(g_list, &item);
        char tmp[128]; Book* b = &arr[i]->data;
        setLVText(i,0,b->bookId); setLVText(i,1,b->title); setLVText(i,2,b->author); setLVText(i,3,CATEGORY_STR[b->category]);
        sprintf(tmp,"%.2f",b->price); setLVText(i,4,tmp); setLVText(i,5,STATUS_STR[b->status]);
        sprintf(tmp,"%d/10",b->condition); setLVText(i,6,tmp); setLVText(i,7,b->sellerName); setLVText(i,8,b->publishTime);
    }
    wchar_t sub[256]; swprintf(sub, 256, L"当前显示 %d 条记录。可用顶部搜索框按书名、作者、ISBN、卖家模糊查询。", count);
    SetWindowTextW(g_subtitle, sub);
    updateCards(); updateHeader();
}

/* 显示全部图书，并把侧边栏高亮切回“全部图书”。 */
static void showAllBooks(void) {
    BookNode* arr[MAX_RESULTS]; int c=0; BookNode* p=bookHead;
    while (p && c<MAX_RESULTS) { arr[c++]=p; p=p->next; }
    refreshList(arr,c);
    setActiveNav(ID_BTN_ALL);
}

/* 返回当前 ListView 选中的图书节点；没有选中则返回 NULL。 */
static BookNode* selectedBook(void) {
    int idx = ListView_GetNextItem(g_list, -1, LVNI_SELECTED);
    if (idx < 0) return NULL;
    LVITEMW item; memset(&item,0,sizeof(item)); item.mask=LVIF_PARAM; item.iItem=idx;
    if (ListView_GetItem(g_list, &item)) return (BookNode*)item.lParam;
    return NULL;
}

/* 在右侧详情框显示图书的完整信息。 */
static void updateDetail(BookNode* n) {
    if (!n) { SetWindowTextW(g_detail, L"选中表格中的一本书，这里会显示详细信息。双击表格也可以查看详情。"); return; }
    Book* b=&n->data;
    char buf[2048];
    sprintf(buf,
        "图书编号：%s\r\n书名：%s\r\nISBN：%s\r\n作者：%s\r\n出版社：%s\r\n类别：%s\r\n售价：%.2f 元\r\n新旧程度：%d/10\r\n状态：%s\r\n发布时间：%s\r\n\r\n卖家：%s（%s）\r\n联系方式：%s\r\n\r\n买家：%s %s\r\n交易时间：%s",
        b->bookId,b->title,b->isbn,b->author,b->publisher,CATEGORY_STR[b->category],b->price,b->condition,STATUS_STR[b->status],b->publishTime,
        b->sellerName,b->sellerId,b->sellerContact,b->buyerId,b->buyerName,b->tradeTime);
    set_text_utf8(g_detail, buf);
}

/* 根据顶部搜索框、状态下拉框和分类下拉框生成筛选结果。 */
static void applySearch(void) {
    char kw[MAX_STR]; get_text_utf8(g_search, kw, MAX_STR);
    int st = (int)SendMessageW(g_statusFilter, CB_GETCURSEL, 0, 0) - 1;
    int cat = (int)SendMessageW(g_catFilter, CB_GETCURSEL, 0, 0) - 1;
    /* 下拉框第 0 项是“全部”，所以实际状态/分类值要减 1；-1 表示不过滤。 */
    BookNode* arr[MAX_RESULTS]; int c=0; BookNode* p=bookHead;
    while (p && c<MAX_RESULTS) {
        Book* b=&p->data; int ok=1;
        if (strlen(kw)>0 && !keywordMatch(b->title,kw) && !keywordMatch(b->author,kw) && !keywordMatch(b->isbn,kw) && !keywordMatch(b->sellerName,kw)) ok=0;
        if (st!=-1 && b->status!=st) ok=0;
        if (cat!=-1 && b->category!=cat) ok=0;
        if (ok) arr[c++]=p;
        p=p->next;
    }
    refreshList(arr,c);
}

/* ---------- 简单模态表单框架 ----------
 * 程序没有使用资源脚本(.rc)，所有弹窗都通过 CreateWindowExW 动态创建。
 * DialogData 保存弹窗类型、待操作图书和各输入控件句柄，FormProc 根据 type
 * 构造不同表单，并在 IDOK 时读取控件内容完成业务操作。
 */
typedef struct {
    int type;
    Book* book;
    int ok;
    HWND e[16];
    HWND c[4];
} DialogData;

enum { DLG_PUBLISH=1, DLG_LOGIN, DLG_REGISTER, DLG_PRICE, DLG_BUY };

static LRESULT CALLBACK FormProc(HWND h, UINT m, WPARAM w, LPARAM l) {
    DialogData* d = (DialogData*)GetWindowLongPtrW(h, GWLP_USERDATA);
    switch (m) {
    case WM_CREATE: {
        /* WM_CREATE 时根据 DialogData.type 动态创建对应表单控件。 */
        CREATESTRUCTW* cs=(CREATESTRUCTW*)l; d=(DialogData*)cs->lpCreateParams; SetWindowLongPtrW(h,GWLP_USERDATA,(LONG_PTR)d);
        SendMessageW(h, WM_SETFONT, (WPARAM)g_font, TRUE);
        if (d->type==DLG_PUBLISH) {
            /* 发布图书：填写基本信息，卖家自动使用当前登录用户。 */
            lbl(h,L"书名",24,24,80,24); d->e[0]=edit(h,110,20,300,28,ID_DLG_FIELD(1));
            lbl(h,L"ISBN",24,64,80,24); d->e[1]=edit(h,110,60,300,28,ID_DLG_FIELD(2));
            lbl(h,L"作者",24,104,80,24); d->e[2]=edit(h,110,100,300,28,ID_DLG_FIELD(3));
            lbl(h,L"出版社",24,144,80,24); d->e[3]=edit(h,110,140,300,28,ID_DLG_FIELD(4));
            lbl(h,L"售价",24,184,80,24); d->e[4]=edit(h,110,180,120,28,ID_DLG_FIELD(5));
            lbl(h,L"类别",250,184,80,24); d->c[0]=combo(h,300,180,110,220,ID_DLG_FIELD(6));
            for(int i=0;i<8;i++){wchar_t ww[64];utf8_to_wide(CATEGORY_STR[i],ww,64);SendMessageW(d->c[0],CB_ADDSTRING,0,(LPARAM)ww);} SendMessageW(d->c[0],CB_SETCURSEL,0,0);
            lbl(h,L"新旧",24,224,80,24); d->c[1]=combo(h,110,220,120,220,ID_DLG_FIELD(7));
            for(int i=1;i<=10;i++){wchar_t ww[16];swprintf(ww,16,L"%d / 10",i);SendMessageW(d->c[1],CB_ADDSTRING,0,(LPARAM)ww);} SendMessageW(d->c[1],CB_SETCURSEL,7,0);
            char seller[160]; sprintf(seller, "卖家：%s（%s）", currentUser.userName, currentUser.userId); HWND sellerLabel=lbl(h,L"",24,264,386,24); set_text_utf8(sellerLabel,seller);
            btn(h,L"发布",220,308,90,32,IDOK); btn(h,L"取消",320,308,90,32,IDCANCEL);
        } else if (d->type==DLG_LOGIN) {
            /* 登录：账号是学号，密码来自 users.dat。 */
            HWND title=lbl(h,L"BookTrade 登录",36,24,310,34); SendMessageW(title,WM_SETFONT,(WPARAM)g_fontTitle,TRUE);
            HWND tip=lbl(h,L"请输入学号和密码后进入系统",38,62,310,24); SendMessageW(tip,WM_SETFONT,(WPARAM)g_fontSmall,TRUE);
            lbl(h,L"学号",40,106,70,24); d->e[0]=edit(h,112,102,240,30,ID_DLG_FIELD(8));
            lbl(h,L"密码",40,150,70,24); d->e[1]=passwordEdit(h,112,146,240,30,ID_DLG_FIELD(9));
            btn(h,L"登录",112,200,86,34,IDOK); btn(h,L"注册账号",210,200,90,34,ID_LOGIN_REGISTER); btn(h,L"退出",312,200,72,34,IDCANCEL);
            SetFocus(d->e[0]);
        } else if (d->type==DLG_REGISTER) {
            /* 注册：写入 users 数组并保存到 users.dat。 */
            lbl(h,L"学号",32,24,70,24); d->e[0]=edit(h,110,20,240,28,ID_DLG_FIELD(10));
            lbl(h,L"姓名",32,64,70,24); d->e[1]=edit(h,110,60,240,28,ID_DLG_FIELD(11));
            lbl(h,L"联系方式",32,104,70,24); d->e[2]=edit(h,110,100,240,28,ID_DLG_FIELD(12));
            lbl(h,L"密码",32,144,70,24); d->e[3]=passwordEdit(h,110,140,240,28,ID_DLG_FIELD(13));
            btn(h,L"注册",160,190,90,32,IDOK); btn(h,L"取消",260,190,90,32,IDCANCEL);
        } else if (d->type==DLG_PRICE) {
            /* 改价：只收集新的价格，权限在 doModifyPrice 中提前校验。 */
            wchar_t info[128]; swprintf(info,128,L"当前价格：%.2f 元", d->book->price); lbl(h,info,28,24,260,24);
            lbl(h,L"新价格",28,66,80,24); d->e[0]=edit(h,110,62,160,28,ID_DLG_FIELD(14));
            btn(h,L"确定",90,112,80,32,IDOK); btn(h,L"取消",190,112,80,32,IDCANCEL);
        } else if (d->type==DLG_BUY) {
            /* 购买：买家固定为当前登录用户，确认后写入 buyerId/buyerName。 */
            wchar_t info[256]; swprintf(info,256,L"将以当前登录用户购买："); lbl(h,info,28,30,300,24);
            char tmp[128]; sprintf(tmp,"%s（%s）",currentUser.userName,currentUser.userId); HWND s=lbl(h,L"",28,62,300,24); set_text_utf8(s,tmp);
            btn(h,L"确认购买",120,112,90,32,IDOK); btn(h,L"取消",220,112,80,32,IDCANCEL);
        }
        break;
    }
    case WM_COMMAND:
        /* 只响应按钮点击/默认按钮触发，避免编辑框通知被误判为 IDOK。 */
        if (d && d->type==DLG_LOGIN && LOWORD(w)==ID_LOGIN_REGISTER && (HIWORD(w)==BN_CLICKED || HIWORD(w)==0)) { d->ok=2; DestroyWindow(h); return 0; }
        if (LOWORD(w)==IDCANCEL && (HIWORD(w)==BN_CLICKED || HIWORD(w)==0)) { DestroyWindow(h); return 0; }
        if (LOWORD(w)==IDOK && (HIWORD(w)==BN_CLICKED || HIWORD(w)==0)) {
            if (d->type==DLG_PUBLISH) {
                if(!loggedIn){msg_warn(L"请先登录后再发布图书。 "); return 0;}
                Book b; memset(&b,0,sizeof(b)); generateBookId(b.bookId);
                /* 读取并校验表单字段。失败时回退刚生成的编号，避免编号跳号。 */
                get_text_utf8(d->e[0],b.title,MAX_STR); if(strlen(b.title)==0){msg_warn(L"书名不能为空。 "); bookIdCounter--; return 0;}
                get_text_utf8(d->e[1],b.isbn,MAX_STR); get_text_utf8(d->e[2],b.author,MAX_STR); get_text_utf8(d->e[3],b.publisher,MAX_STR);
                char price[32]; get_text_utf8(d->e[4],price,32); b.price=atof(price); if(b.price<=0){msg_warn(L"售价必须大于 0。 "); bookIdCounter--; return 0;}
                b.category=(int)SendMessageW(d->c[0],CB_GETCURSEL,0,0); b.condition=(int)SendMessageW(d->c[1],CB_GETCURSEL,0,0)+1;
                strcpy(b.sellerId,currentUser.userId);strcpy(b.sellerName,currentUser.userName);strcpy(b.sellerContact,currentUser.contact);
                b.status=ST_ON_SALE; getCurrentTimeStr(b.publishTime,MAX_STR); insertBookNode(b); saveBooks(); d->ok=1; DestroyWindow(h); return 0;
            } else if (d->type==DLG_LOGIN) {
                char uid[20],pwd[20]; get_text_utf8(d->e[0],uid,20); get_text_utf8(d->e[1],pwd,20);
                /* 遍历用户数组进行账号密码匹配。 */
                for(int i=0;i<userCount;i++) if(strcmp(users[i].userId,uid)==0 && strcmp(users[i].password,pwd)==0){currentUser=users[i];loggedIn=1;d->ok=1;DestroyWindow(h);return 0;}
                msg_warn(L"学号或密码错误。 "); return 0;
            } else if (d->type==DLG_REGISTER) {
                if(userCount>=MAX_USERS){msg_warn(L"用户数量已达上限。 ");return 0;}
                User u; memset(&u,0,sizeof(u)); get_text_utf8(d->e[0],u.userId,20); get_text_utf8(d->e[1],u.userName,50); get_text_utf8(d->e[2],u.contact,MAX_STR); get_text_utf8(d->e[3],u.password,20);
                if(strlen(u.userId)==0||strlen(u.userName)==0||strlen(u.password)==0){msg_warn(L"学号、姓名、密码不能为空。 ");return 0;}
                /* 学号是登录账号，因此必须唯一。 */
                for(int i=0;i<userCount;i++) if(strcmp(users[i].userId,u.userId)==0){msg_warn(L"该学号已注册。 ");return 0;}
                users[userCount++]=u; saveUsers(); d->ok=1; DestroyWindow(h); return 0;
            } else if (d->type==DLG_PRICE) {
                char p[32]; get_text_utf8(d->e[0],p,32); double np=atof(p); if(np<=0){msg_warn(L"价格必须大于 0。 ");return 0;} d->book->price=np; d->ok=1; DestroyWindow(h); return 0;
            } else if (d->type==DLG_BUY) {
                if(!loggedIn){msg_warn(L"请先登录后再购买图书。 ");return 0;}
                strcpy(d->book->buyerId,currentUser.userId); strcpy(d->book->buyerName,currentUser.userName);
                d->book->status=ST_SOLD; getCurrentTimeStr(d->book->tradeTime,MAX_STR); d->ok=1; DestroyWindow(h); return 0;
            }
        }
        break;
    case WM_CTLCOLORSTATIC: {
        HDC dc=(HDC)w;
        SetBkMode(dc, TRANSPARENT);
        SetTextColor(dc, RGB(31,41,55));
        return (LRESULT)g_panelBrush;
    }
    case WM_CTLCOLOREDIT: {
        HDC dc=(HDC)w;
        SetTextColor(dc, RGB(17,24,39));
        SetBkColor(dc, RGB(255,255,255));
        return (LRESULT)g_panelBrush;
    }
    case WM_CLOSE: DestroyWindow(h); return 0;
    }
    return DefWindowProcW(h,m,w,l);
}

static int showModalForm(int type, Book* book, int w, int h, const wchar_t* title) {
    initGuiResources();
    DialogData d; memset(&d,0,sizeof(d)); d.type=type; d.book=book;
    WNDCLASSW wc; memset(&wc,0,sizeof(wc)); wc.lpfnWndProc=FormProc; wc.hInstance=g_hInst; wc.lpszClassName=L"BookGuiForm"; wc.hbrBackground=g_panelBrush; wc.hCursor=LoadCursor(NULL,IDC_ARROW);
    RegisterClassW(&wc);
    HWND owner = (g_hwndMain && IsWindow(g_hwndMain)) ? g_hwndMain : NULL;
    RECT rc;
    if (owner) GetWindowRect(owner,&rc);
    else SystemParametersInfoW(SPI_GETWORKAREA, 0, &rc, 0);
    HWND form=CreateWindowExW(WS_EX_DLGMODALFRAME|WS_EX_WINDOWEDGE,L"BookGuiForm",title,WS_CAPTION|WS_SYSMENU|WS_POPUP,
        rc.left+(rc.right-rc.left-w)/2, rc.top+(rc.bottom-rc.top-h)/2, w,h,owner,NULL,g_hInst,&d);
    if (owner) EnableWindow(owner,FALSE);
    ShowWindow(form,SW_SHOW); UpdateWindow(form);
    MSG msg;
    /* 手写模态循环：禁用父窗口，直到弹窗 DestroyWindow 后再恢复父窗口。 */
    while(IsWindow(form) && GetMessageW(&msg,NULL,0,0)) { if(!IsDialogMessageW(form,&msg)){TranslateMessage(&msg);DispatchMessageW(&msg);} }
    if (owner) { EnableWindow(owner,TRUE); SetActiveWindow(owner); }
    return d.ok;
}

/* ---------- 欢迎界面 ----------
 * 欢迎页在主窗口和登录框之前显示，用于展示系统名称、核心特性和入口按钮。
 * 点击“进入系统”后进入登录流程；关闭或点击“退出”则终止程序。
 */
static LRESULT CALLBACK WelcomeProc(HWND h, UINT m, WPARAM w, LPARAM l) {
    int* ok = (int*)GetWindowLongPtrW(h, GWLP_USERDATA);
    switch (m) {
    case WM_CREATE: {
        CREATESTRUCTW* cs = (CREATESTRUCTW*)l;
        ok = (int*)cs->lpCreateParams;
        SetWindowLongPtrW(h, GWLP_USERDATA, (LONG_PTR)ok);

        HWND title = lbl(h, L"校园二手图书交易管理系统", 54, 34, 450, 42);
        SendMessageW(title, WM_SETFONT, (WPARAM)g_fontTitle, TRUE);
        HWND sub = lbl(h, L"Campus Book Trade Management", 58, 78, 430, 24);
        SendMessageW(sub, WM_SETFONT, (WPARAM)g_fontSmall, TRUE);

        HWND line1 = lbl(h, L"登录门禁 · 卖家权限控制 · 本地加密存储", 58, 126, 450, 28);
        SendMessageW(line1, WM_SETFONT, (WPARAM)g_fontBold, TRUE);
        lbl(h, L"支持图书发布、搜索筛选、购买交易、收藏管理、个人记录和统计报表。", 58, 164, 455, 24);
        lbl(h, L"数据文件使用 Windows DPAPI 加密保存，保护本地用户与交易信息。", 58, 196, 455, 24);

        btn(h, L"进入系统", 288, 270, 108, 36, IDOK);
        btn(h, L"退出", 410, 270, 78, 36, IDCANCEL);
        return 0;
    }
    case WM_COMMAND:
        if (LOWORD(w) == IDOK && (HIWORD(w) == BN_CLICKED || HIWORD(w) == 0)) {
            if (ok) *ok = 1;
            DestroyWindow(h);
            return 0;
        }
        if (LOWORD(w) == IDCANCEL && (HIWORD(w) == BN_CLICKED || HIWORD(w) == 0)) {
            DestroyWindow(h);
            return 0;
        }
        break;
    case WM_CTLCOLORSTATIC: {
        HDC dc = (HDC)w;
        SetBkMode(dc, TRANSPARENT);
        SetTextColor(dc, RGB(31,41,55));
        return (LRESULT)g_panelBrush;
    }
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        RECT rc;
        GetClientRect(h, &rc);
        FillRect(dc, &rc, g_panelBrush);

        RECT band = {0, 0, rc.right, 10};
        HBRUSH accent = CreateSolidBrush(C_PRIMARY);
        FillRect(dc, &band, accent);
        DeleteObject(accent);

        HPEN pen = CreatePen(PS_SOLID, 1, RGB(224,229,232));
        HGDIOBJ oldPen = SelectObject(dc, pen);
        MoveToEx(dc, 40, 242, NULL);
        LineTo(dc, rc.right - 40, 242);
        SelectObject(dc, oldPen);
        DeleteObject(pen);

        EndPaint(h, &ps);
        return 0;
    }
    case WM_CLOSE:
        DestroyWindow(h);
        return 0;
    }
    return DefWindowProcW(h, m, w, l);
}

static int showWelcomeScreen(void) {
    initGuiResources();
    int ok = 0;

    WNDCLASSW wc;
    memset(&wc, 0, sizeof(wc));
    wc.lpfnWndProc = WelcomeProc;
    wc.hInstance = g_hInst;
    wc.lpszClassName = L"BookTradeWelcome";
    wc.hCursor = LoadCursor(NULL, IDC_ARROW);
    wc.hbrBackground = g_panelBrush;
    RegisterClassW(&wc);

    RECT work;
    SystemParametersInfoW(SPI_GETWORKAREA, 0, &work, 0);
    int w = 560, h = 360;
    int x = work.left + (work.right - work.left - w) / 2;
    int y = work.top + (work.bottom - work.top - h) / 2;
    HWND form = CreateWindowExW(WS_EX_WINDOWEDGE | WS_EX_DLGMODALFRAME, L"BookTradeWelcome", L"欢迎",
        WS_CAPTION | WS_SYSMENU | WS_POPUP, x, y, w, h, NULL, NULL, g_hInst, &ok);

    ShowWindow(form, SW_SHOW);
    UpdateWindow(form);
    MSG msg;
    while (IsWindow(form) && GetMessageW(&msg, NULL, 0, 0)) {
        if (!IsDialogMessageW(form, &msg)) {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    }
    return ok;
}

/* ---------- 功能操作 ----------
 * 这里是按钮命令对应的业务层。每个函数只做一件事：
 * 校验登录/选中项/权限 -> 弹窗确认或收集输入 -> 修改内存数据 -> 保存并刷新界面。
 */
static int runLoginFlow(int mandatory, int preserveCurrent) {
    /* mandatory=1 用于程序启动：用户不登录就退出。
     * preserveCurrent=1 用于切换账号：如果取消登录，则恢复原来的账号。
     */
    User oldUser = currentUser;
    int oldLoggedIn = loggedIn;
    if (preserveCurrent) { loggedIn = 0; memset(&currentUser, 0, sizeof(currentUser)); updateHeader(); }
    for (;;) {
        int r = showModalForm(DLG_LOGIN,NULL,430,285,L"登录");
        if (r == 1) { updateHeader(); return 1; }
        if (r == 2) {
            if (showModalForm(DLG_REGISTER,NULL,410,270,L"注册新用户")) msg_info(L"注册成功，请登录。 ");
            continue;
        }
        if (!mandatory) {
            if (oldLoggedIn) { currentUser = oldUser; loggedIn = oldLoggedIn; }
            updateHeader();
            return 0;
        }
        if (msg_confirm(L"必须登录后才能使用系统。是否退出？")) return 0;
    }
}

static int requireLoggedInAction(void) {
    /* 对发布、购买、改价等敏感操作统一加登录门禁。 */
    if (loggedIn) return 1;
    msg_warn(L"请先登录后再使用该功能。 ");
    return runLoginFlow(0, 0);
}

static void doPublish(void) { if(!requireLoggedInAction()) return; if(showModalForm(DLG_PUBLISH,NULL,460,385,L"发布图书")){msg_info(L"图书发布成功。 "); showAllBooks();} }
static void doLogin(void) {
    /* 已登录状态下点击“切换账号”，先确认，再进入登录流程。 */
    if (loggedIn && !msg_confirm(L"是否切换登录账号？")) return;
    if(runLoginFlow(0, 1)){applySearch(); msg_info(L"登录成功。 ");}
}
static void doRegister(void) { if(showModalForm(DLG_REGISTER,NULL,410,270,L"注册新用户")) msg_info(L"注册成功，可通过“切换账号”登录新账号。 "); }
static void doBuy(void) {
    /* 购买成功后会把图书状态改为已售，并记录当前用户为买家。 */
    if(!requireLoggedInAction()) return;
    BookNode* n=selectedBook(); if(!n){msg_warn(L"请先在表格中选择要购买的图书。 ");return;} if(n->data.status!=ST_ON_SALE){msg_warn(L"只有在售图书可以购买。 ");return;}
    /* 买卖双方不能是同一账号，避免自己把自己的书标成已售。 */
    if(strcmp(n->data.sellerId,currentUser.userId)==0){msg_warn(L"不能购买自己发布的图书。 ");return;}
    if(!msg_confirm(L"确认购买选中的图书？")) return;
    if(showModalForm(DLG_BUY,&n->data,360,200,L"购买图书")){saveBooks();msg_info(L"购买成功，交易已记录。 ");applySearch();updateDetail(n);}
}
static void doOffShelf(void) {
    /* 下架不会删除图书，只是把状态改为 ST_OFF_SHELF，方便保留历史。 */
    if(!requireLoggedInAction()) return;
    BookNode* n=selectedBook(); if(!n){msg_warn(L"请先选择要下架的图书。 ");return;} if(n->data.status!=ST_ON_SALE){msg_warn(L"只有在售图书可以下架。 ");return;}
    /* 只有发布人本人能管理自己的图书。 */
    if(strcmp(n->data.sellerId,currentUser.userId)!=0){msg_warn(L"当前登录用户不是该图书卖家，不能下架。 ");return;}
    if(msg_confirm(L"确认下架选中的图书？")){n->data.status=ST_OFF_SHELF;saveBooks();applySearch();updateDetail(n);msg_info(L"下架成功。 ");}
}
static void doModifyPrice(void) {
    /* 只有在售图书才允许改价，已售/下架记录不再修改。 */
    if(!requireLoggedInAction()) return;
    BookNode* n=selectedBook(); if(!n){msg_warn(L"请先选择要修改价格的图书。 ");return;} if(n->data.status!=ST_ON_SALE){msg_warn(L"只有在售图书可以修改价格。 ");return;}
    if(strcmp(n->data.sellerId,currentUser.userId)!=0){msg_warn(L"当前登录用户不是该图书卖家，不能修改。 ");return;}
    if(showModalForm(DLG_PRICE,&n->data,330,190,L"修改价格")){saveBooks();applySearch();updateDetail(n);msg_info(L"价格修改成功。 ");}
}
static void doFavorite(void) {
    /* 同一个按钮实现收藏和取消收藏：已收藏则删除，否则新增。 */
    if(!loggedIn){msg_warn(L"请先登录后再使用收藏功能。 ");return;} BookNode* n=selectedBook(); if(!n){msg_warn(L"请先选择一本图书。 ");return;}
    if(isFavorite(currentUser.userId,n->data.bookId)){removeFavorite(currentUser.userId,n->data.bookId);msg_info(L"已取消收藏。 ");}
    else {addFavorite(currentUser.userId,n->data.bookId);msg_info(L"已加入收藏。 ");}
    saveFavorites();
}
static void showFavorites(void) {
    /* 根据收藏链表筛出当前用户收藏过的图书。 */
    if(!loggedIn){msg_warn(L"请先登录。 ");return;} BookNode* arr[MAX_RESULTS]; int c=0; FavNode* f=favHead;
    while(f && c<MAX_RESULTS){ if(strcmp(f->userId,currentUser.userId)==0){BookNode* n=findBookById(f->bookId); if(n)arr[c++]=n;} f=f->next; }
    refreshList(arr,c);
}
static void showPersonal(void) {
    /* 个人记录包含“我发布的书”和“我买过的书”。 */
    if(!loggedIn){msg_warn(L"请先登录。 ");return;} BookNode* arr[MAX_RESULTS]; int c=0; BookNode* p=bookHead;
    while(p && c<MAX_RESULTS){ if(strcmp(p->data.sellerId,currentUser.userId)==0 || strcmp(p->data.buyerId,currentUser.userId)==0) arr[c++]=p; p=p->next; }
    refreshList(arr,c);
}
static void doStatsReport(void) {
    /* 统计报表使用宽字符 MessageBoxW 显示。
     * 分类名先从 UTF-8 转为 wchar_t，再直接拼入缓冲区。
     * 这里不使用 swprintf 的 %s/%ls 来输出分类名，因为不同 Windows CRT
     * 对宽字符格式符兼容性不完全一致，容易把 wchar_t* 当成 char* 显示成乱码。
     */
    int total,onSale,sold,off; double amount; calcStats(&total,&onSale,&sold,&off,&amount);
    int catCnt[8]={0}, catSold[8]={0}; double catAmt[8]={0}; BookNode* p=bookHead;
    while(p){catCnt[p->data.category]++; if(p->data.status==ST_SOLD){catSold[p->data.category]++;catAmt[p->data.category]+=p->data.price;} p=p->next;}
    wchar_t text[4096]; int pos=0;
    pos+=swprintf(text+pos,4096-pos,L"统计概览\r\n\r\n总图书：%d 本\r\n在售：%d 本\r\n已售：%d 本\r\n已下架：%d 本\r\n总成交额：%.2f 元\r\n\r\n分类明细：\r\n",total,onSale,sold,off,amount);
    for(int i=0;i<8;i++){
        wchar_t cn[64]; utf8_to_wide(CATEGORY_STR[i],cn,64);
        if (pos >= 4094) break;
        text[pos++] = L' '; text[pos++] = L' ';
        int len = (int)wcslen(cn);
        if (pos + len >= 4095) break;
        wcscpy(text + pos, cn); pos += len;
        int n = swprintf(text+pos,4096-pos,L"：上架 %d 本，已售 %d 本，成交 %.2f 元\r\n",catCnt[i],catSold[i],catAmt[i]);
        if (n < 0) break;
        pos += n;
    }
    MessageBoxW(g_hwndMain,text,L"统计报表",MB_OK|MB_ICONINFORMATION);
}
static void doSave(void){ if(saveBooks()&&saveUsers()&&saveFavorites()) msg_info(L"数据已保存。 "); else msg_warn(L"保存失败，请检查文件权限。 "); }
static void doBackup(void){ if(backupData()) msg_info(L"备份成功，文件已生成到 backup 目录。 "); else msg_warn(L"备份失败。 "); }

/* ---------- 主窗口 ----------
 * 主窗口分为左侧导航、顶部搜索/筛选、统计卡片、图书列表和右侧详情区。
 * WM_COMMAND 分发按钮和筛选事件，WM_NOTIFY 处理 ListView 选中变化。
 */
static void layoutMain(HWND h) {
    /* 所有子控件都在这里根据窗口大小重新计算位置，支持拖动调整窗口。 */
    RECT r; GetClientRect(h,&r); int W=r.right, H=r.bottom;
    int sideW = 220, x = sideW + 24, rightPad = 24;
    MoveWindow(g_sidebar,0,0,sideW,H,TRUE);
    MoveWindow(g_title,x,22,520,34,TRUE); MoveWindow(g_userInfo,W-350,28,326,26,TRUE);
    MoveWindow(g_subtitle,x,60,W-x-rightPad,26,TRUE);
    MoveWindow(g_search,x,98,320,32,TRUE); MoveWindow(g_statusFilter,x+334,98,132,220,TRUE); MoveWindow(g_catFilter,x+480,98,160,220,TRUE);
    int contentW = W - x - rightPad;
    int cardW=(contentW-3*14)/4; if(cardW<130)cardW=130;
    MoveWindow(g_stat1,x,148,cardW,76,TRUE); MoveWindow(g_stat2,x+cardW+14,148,cardW,76,TRUE); MoveWindow(g_stat3,x+2*(cardW+14),148,cardW,76,TRUE); MoveWindow(g_stat4,x+3*(cardW+14),148,cardW,76,TRUE);
    int detailW=330; int listW = W - x - detailW - 38; if (listW < 360) listW = 360;
    MoveWindow(g_list,x,242,listW,H-266,TRUE); MoveWindow(g_detail,x+listW+18,242,detailW,H-266,TRUE);
}

static void createSidebar(HWND h) {
    /* 创建左侧深色导航栏。按钮直接挂到主窗口，避免 STATIC 父控件吞掉命令。 */
    g_navButtonCount = 0;
    g_sidebar = ctl(h,L"STATIC",L"",WS_CHILD|WS_VISIBLE,0,0,220,700,0);
    g_logo = ctl(h,L"STATIC",L"BookTrade",WS_CHILD|WS_VISIBLE|SS_CENTER,20,22,180,36,0); SendMessageW(g_logo,WM_SETFONT,(WPARAM)g_fontTitle,TRUE);
    g_sideSub = ctl(h,L"STATIC",L"校园二手书",WS_CHILD|WS_VISIBLE|SS_CENTER,20,56,180,24,0); SendMessageW(g_sideSub,WM_SETFONT,(WPARAM)g_fontSmall,TRUE);
    int y=88, bw=180, bh=32, x=20, gap=6;
    int ids[]={ID_BTN_ALL,ID_BTN_PUBLISH,ID_BTN_BUY,ID_BTN_OFF,ID_BTN_PRICE,ID_BTN_LOGIN,ID_BTN_REGISTER,ID_BTN_PERSONAL,ID_BTN_FAVORITE,ID_BTN_FAVVIEW,ID_BTN_STATS,ID_BTN_BACKUP,ID_BTN_SAVE,ID_BTN_EXIT};
    const wchar_t* names[]={L"全部图书",L"发布图书",L"购买选中",L"下架选中",L"修改价格",L"切换账号",L"注册用户",L"个人记录",L"收藏/取消",L"我的收藏",L"统计报表",L"数据备份",L"保存数据",L"退出系统"};
    for(int i=0;i<14;i++){ navBtn(h,names[i],x,y,bw,bh,ids[i]); y+=bh+gap; }
}

static void drawNavButton(const DRAWITEMSTRUCT* dis) {
    /* 侧边栏按钮自绘：根据 g_activeNav 决定当前页按钮的高亮颜色。 */
    RECT rc = dis->rcItem;
    int active = (dis->CtlID == g_activeNav);
    int pressed = (dis->itemState & ODS_SELECTED) != 0;
    COLORREF bg = active ? C_PRIMARY : (pressed ? RGB(42,62,72) : C_SIDE);
    COLORREF border = active ? C_PRIMARY : RGB(45,61,70);
    HBRUSH side = CreateSolidBrush(C_SIDE);
    FillRect(dis->hDC, &rc, side);
    DeleteObject(side);
    HBRUSH br = CreateSolidBrush(bg);
    HPEN pen = CreatePen(PS_SOLID, 1, border);
    HGDIOBJ oldBr = SelectObject(dis->hDC, br);
    HGDIOBJ oldPen = SelectObject(dis->hDC, pen);
    RoundRect(dis->hDC, rc.left, rc.top, rc.right, rc.bottom, 8, 8);
    SelectObject(dis->hDC, oldBr);
    SelectObject(dis->hDC, oldPen);
    DeleteObject(br);
    DeleteObject(pen);

    wchar_t text[80];
    GetWindowTextW(dis->hwndItem, text, 80);
    rc.left += 16; rc.right -= 12;
    SetBkMode(dis->hDC, TRANSPARENT);
    SetTextColor(dis->hDC, active ? RGB(255,255,255) : RGB(226,232,236));
    DrawTextW(dis->hDC, text, -1, &rc, DT_SINGLELINE|DT_VCENTER|DT_LEFT|DT_END_ELLIPSIS);
    if (dis->itemState & ODS_FOCUS) DrawFocusRect(dis->hDC, &dis->rcItem);
}

static void drawStatCard(const DRAWITEMSTRUCT* dis) {
    /* 统计卡片自绘：白底圆角、左侧色条、上方标题和下方数值。 */
    RECT rc = dis->rcItem;
    COLORREF accent = C_PRIMARY;
    if (dis->CtlID == ID_STAT2) accent = RGB(40,130,105);
    else if (dis->CtlID == ID_STAT3) accent = C_ACCENT;
    else if (dis->CtlID == ID_STAT4) accent = RGB(63,92,168);

    HBRUSH bg = CreateSolidBrush(C_PANEL);
    HPEN pen = CreatePen(PS_SOLID, 1, RGB(225,229,232));
    HGDIOBJ oldBr = SelectObject(dis->hDC, bg);
    HGDIOBJ oldPen = SelectObject(dis->hDC, pen);
    RoundRect(dis->hDC, rc.left, rc.top, rc.right, rc.bottom, 10, 10);
    SelectObject(dis->hDC, oldBr);
    SelectObject(dis->hDC, oldPen);
    DeleteObject(bg);
    DeleteObject(pen);

    RECT bar = { rc.left + 10, rc.top + 12, rc.left + 14, rc.bottom - 12 };
    HBRUSH ab = CreateSolidBrush(accent);
    FillRect(dis->hDC, &bar, ab);
    DeleteObject(ab);

    wchar_t text[128], *value;
    GetWindowTextW(dis->hwndItem, text, 128);
    value = wcsstr(text, L"\r\n");
    if (value) { *value = 0; value += 2; } else value = L"";

    SetBkMode(dis->hDC, TRANSPARENT);
    RECT titleRc = { rc.left + 26, rc.top + 12, rc.right - 12, rc.top + 34 };
    RECT valueRc = { rc.left + 26, rc.top + 34, rc.right - 12, rc.bottom - 8 };
    HGDIOBJ oldFont = SelectObject(dis->hDC, g_fontSmall);
    SetTextColor(dis->hDC, C_MUTED);
    DrawTextW(dis->hDC, text, -1, &titleRc, DT_SINGLELINE|DT_LEFT|DT_VCENTER|DT_END_ELLIPSIS);
    SelectObject(dis->hDC, g_fontTitle);
    SetTextColor(dis->hDC, RGB(17,24,39));
    DrawTextW(dis->hDC, value, -1, &valueRc, DT_SINGLELINE|DT_LEFT|DT_VCENTER|DT_END_ELLIPSIS);
    SelectObject(dis->hDC, oldFont);
}

static LRESULT CALLBACK MainProc(HWND h, UINT m, WPARAM w, LPARAM l) {
    switch(m) {
    case WM_CREATE: {
        /* 主窗口创建后一次性创建所有子控件，然后调用 showAllBooks 填充列表。 */
        g_hwndMain=h;
        initGuiResources();
        createSidebar(h);
        g_title=ctl(h,L"STATIC",L"校园二手图书交易管理系统",WS_CHILD|WS_VISIBLE|SS_LEFT,240,20,500,34,0); SendMessageW(g_title,WM_SETFONT,(WPARAM)g_fontTitle,TRUE);
        g_userInfo=ctl(h,L"STATIC",L"",WS_CHILD|WS_VISIBLE|SS_RIGHT,760,28,300,26,0);
        g_subtitle=ctl(h,L"STATIC",L"",WS_CHILD|WS_VISIBLE|SS_LEFT,240,58,700,28,0); SendMessageW(g_subtitle,WM_SETFONT,(WPARAM)g_fontSmall,TRUE);
        g_search=CreateWindowExW(WS_EX_CLIENTEDGE,L"EDIT",L"",WS_CHILD|WS_VISIBLE|ES_AUTOHSCROLL,240,96,300,32,h,(HMENU)ID_SEARCH,g_hInst,NULL); SendMessageW(g_search,WM_SETFONT,(WPARAM)g_font,TRUE); SendMessageW(g_search,EM_SETCUEBANNER,TRUE,(LPARAM)L"搜索书名 / 作者 / ISBN / 卖家");
        g_statusFilter=combo(h,552,96,135,200,ID_STATUS); SendMessageW(g_statusFilter,CB_ADDSTRING,0,(LPARAM)L"全部状态"); SendMessageW(g_statusFilter,CB_ADDSTRING,0,(LPARAM)L"在售"); SendMessageW(g_statusFilter,CB_ADDSTRING,0,(LPARAM)L"已售"); SendMessageW(g_statusFilter,CB_ADDSTRING,0,(LPARAM)L"已下架"); SendMessageW(g_statusFilter,CB_SETCURSEL,0,0);
        g_catFilter=combo(h,700,96,150,200,ID_CAT); SendMessageW(g_catFilter,CB_ADDSTRING,0,(LPARAM)L"全部类别"); for(int i=0;i<8;i++){wchar_t ww[64];utf8_to_wide(CATEGORY_STR[i],ww,64);SendMessageW(g_catFilter,CB_ADDSTRING,0,(LPARAM)ww);} SendMessageW(g_catFilter,CB_SETCURSEL,0,0);
        g_stat1=statCard(h,240,144,170,72,ID_STAT1); g_stat2=statCard(h,430,144,170,72,ID_STAT2); g_stat3=statCard(h,620,144,170,72,ID_STAT3); g_stat4=statCard(h,810,144,170,72,ID_STAT4);
        g_list=CreateWindowExW(WS_EX_CLIENTEDGE,WC_LISTVIEWW,L"",WS_CHILD|WS_VISIBLE|LVS_REPORT|LVS_SINGLESEL,240,232,600,420,h,(HMENU)ID_LIST,g_hInst,NULL); SendMessageW(g_list,WM_SETFONT,(WPARAM)g_font,TRUE); initListView();
        g_detail=CreateWindowExW(WS_EX_CLIENTEDGE,L"EDIT",L"",WS_CHILD|WS_VISIBLE|ES_MULTILINE|ES_AUTOVSCROLL|ES_READONLY|WS_VSCROLL,870,232,310,420,h,NULL,g_hInst,NULL); SendMessageW(g_detail,WM_SETFONT,(WPARAM)g_font,TRUE);
        layoutMain(h); showAllBooks(); updateDetail(NULL);
        break;
    }
    case WM_GETMINMAXINFO: {
        /* 限制最小窗口尺寸，避免列表和详情区被挤到不可用。 */
        MINMAXINFO* mi = (MINMAXINFO*)l;
        mi->ptMinTrackSize.x = 1020;
        mi->ptMinTrackSize.y = 660;
        break;
    }
    case WM_SIZE: layoutMain(h); break;
    case WM_CTLCOLORSTATIC: {
        /* 静态文本透明背景，侧边栏和主体区域分别返回不同画刷。 */
        HDC dc=(HDC)w; HWND ch=(HWND)l;
        SetBkMode(dc, TRANSPARENT);
        if (ch==g_sidebar || ch==g_logo || ch==g_sideSub) { SetTextColor(dc, RGB(243,244,246)); return (LRESULT)g_sidebarBrush; }
        if (ch==g_subtitle || ch==g_userInfo) SetTextColor(dc, C_MUTED);
        else if (ch==g_title) SetTextColor(dc, C_PRIMARY);
        else SetTextColor(dc, RGB(17,24,39));
        if (ch==g_stat1||ch==g_stat2||ch==g_stat3||ch==g_stat4) { SetTextColor(dc, C_PRIMARY); return (LRESULT)g_panelBrush; }
        return (LRESULT)g_bgBrush;
    }
    case WM_CTLCOLOREDIT: {
        HDC dc=(HDC)w;
        SetTextColor(dc, RGB(17,24,39));
        SetBkColor(dc, RGB(255,255,255));
        return (LRESULT)g_panelBrush;
    }
    case WM_DRAWITEM:
        /* owner-draw 控件统一在这里绘制。 */
        if (w >= ID_BTN_ALL && w <= ID_BTN_EXIT) { drawNavButton((const DRAWITEMSTRUCT*)l); return TRUE; }
        if (w >= ID_STAT1 && w <= ID_STAT4) { drawStatCard((const DRAWITEMSTRUCT*)l); return TRUE; }
        break;
    case WM_COMMAND:
        /* 搜索框和下拉框变化时立即重新筛选。 */
        if (HIWORD(w)==EN_CHANGE && LOWORD(w)==ID_SEARCH) applySearch();
        if (HIWORD(w)==CBN_SELCHANGE && (LOWORD(w)==ID_STATUS || LOWORD(w)==ID_CAT)) applySearch();
        /* 侧边栏按钮命令分发。 */
        switch(LOWORD(w)) {
            case ID_BTN_ALL: setActiveNav(ID_BTN_ALL); SendMessageW(g_statusFilter,CB_SETCURSEL,0,0); SendMessageW(g_catFilter,CB_SETCURSEL,0,0); SetWindowTextW(g_search,L""); showAllBooks(); break;
            case ID_BTN_PUBLISH: doPublish(); break; case ID_BTN_BUY: doBuy(); break; case ID_BTN_OFF: doOffShelf(); break; case ID_BTN_PRICE: doModifyPrice(); break;
            case ID_BTN_LOGIN: doLogin(); break; case ID_BTN_REGISTER: doRegister(); break; case ID_BTN_PERSONAL: setActiveNav(ID_BTN_PERSONAL); showPersonal(); break; case ID_BTN_FAVORITE: doFavorite(); break; case ID_BTN_FAVVIEW: setActiveNav(ID_BTN_FAVVIEW); showFavorites(); break;
            case ID_BTN_STATS: doStatsReport(); break; case ID_BTN_BACKUP: doBackup(); break; case ID_BTN_SAVE: doSave(); break;
            case ID_BTN_EXIT: if(msg_confirm(L"退出前是否保存数据？")){doSave();} PostMessageW(h,WM_CLOSE,0,0); break;
        }
        break;
    case WM_NOTIFY:
        /* ListView 选中行变化时刷新右侧详情。 */
        if (((LPNMHDR)l)->hwndFrom==g_list) {
            if (((LPNMHDR)l)->code==LVN_ITEMCHANGED) {
                NMLISTVIEW* nv=(NMLISTVIEW*)l; if((nv->uNewState & LVIS_SELECTED) && !(nv->uOldState & LVIS_SELECTED)) updateDetail((BookNode*)nv->lParam);
            } else if (((LPNMHDR)l)->code==NM_DBLCLK) {
                BookNode* n=selectedBook(); updateDetail(n);
            }
        }
        break;
    case WM_PAINT: {
        PAINTSTRUCT ps; HDC dc=BeginPaint(h,&ps); RECT r; GetClientRect(h,&r); FillRect(dc,&r,g_bgBrush); EndPaint(h,&ps); break;
    }
    case WM_DESTROY:
        /* 退出前保存数据并释放链表/GDI 资源。 */
        saveBooks(); saveUsers(); saveFavorites(); freeBookList(); freeFavList();
        destroyGuiResources();
        PostQuitMessage(0); break;
    default: return DefWindowProcW(h,m,w,l);
    }
    return 0;
}

int WINAPI wWinMain(HINSTANCE hInst, HINSTANCE hPrev, PWSTR cmd, int show) {
    (void)hPrev; (void)cmd; g_hInst=hInst;
    INITCOMMONCONTROLSEX icc; icc.dwSize=sizeof(icc); icc.dwICC=ICC_LISTVIEW_CLASSES|ICC_STANDARD_CLASSES; InitCommonControlsEx(&icc);
    initSystem();
    if (g_dataDecryptFailed) {
        MessageBoxW(NULL, L"本地数据文件无法解密，可能不是当前 Windows 用户创建的。\r\n为避免覆盖原数据，程序将退出。", APP_TITLE, MB_OK | MB_ICONERROR);
        freeBookList(); freeFavList();
        return 0;
    }
    initGuiResources();
    if (!showWelcomeScreen()) {
        saveUsers(); saveBooks(); saveFavorites();
        freeBookList(); freeFavList(); destroyGuiResources();
        return 0;
    }
    /* 启动门禁：必须先登录，取消登录则直接退出，不创建主窗口。 */
    if (!runLoginFlow(1, 0)) {
        saveUsers(); saveBooks(); saveFavorites();
        freeBookList(); freeFavList(); destroyGuiResources();
        return 0;
    }
    WNDCLASSW wc; memset(&wc,0,sizeof(wc)); wc.lpfnWndProc=MainProc; wc.hInstance=hInst; wc.lpszClassName=L"CampusBookTradeGUI"; wc.hCursor=LoadCursor(NULL,IDC_ARROW); wc.hIcon=LoadIcon(NULL,IDI_APPLICATION); wc.hbrBackground=g_bgBrush;
    RegisterClassW(&wc);
    HWND h=CreateWindowExW(0,L"CampusBookTradeGUI",APP_TITLE,WS_OVERLAPPEDWINDOW|WS_CLIPCHILDREN,CW_USEDEFAULT,CW_USEDEFAULT,1220,760,NULL,NULL,hInst,NULL);
    ShowWindow(h,show); UpdateWindow(h);
    MSG msg; while(GetMessageW(&msg,NULL,0,0)){TranslateMessage(&msg);DispatchMessageW(&msg);} return (int)msg.wParam;
}
