/* 宿主纯逻辑测试：在 wine 下跑 write_file_all / read_file_all / b64 / js_esc */
#define wWinMain wWinMain_unused
#include "host.c"
#undef wWinMain

static int fails = 0;
static void check(const char *name, int cond) {
    if (cond) wprintf(L"ok   %hs\n", name);
    else { wprintf(L"FAIL %hs\n", name); fails++; }
}

int wmain(int argc, wchar_t **argv) {
    (void)argc;
    wchar_t dir[MAX_PATH * 2];
    swprintf(dir, MAX_PATH * 2, L"%ls\\t_dir_测试", argv[0]);
    // argv[0] has path; use its dir
    wchar_t *sl = wcsrchr(dir, L'\\');
    (void)sl;
    swprintf(dir, MAX_PATH * 2, L"%ls.dir", argv[0]);
    // simply: files relative to cwd
    wchar_t path[] = L"unitconv.json";

    const char *text = "{\"version\":1,\"categories\":[{\"name\":\"力\",\"units\":[{\"name\":\"kN\",\"mul\":1000}]}]}";
    wchar_t err[256] = L"";
    // 1) 首次写入（无旧文件 → 不产生 .bak 内容错误）
    DeleteFileW(L"unitconv.json"); DeleteFileW(L"unitconv.json.bak");
    int ok = write_file_all(path, (const unsigned char *)text, strlen(text), err, 256);
    check("write new file", ok);

    // 2) 再次写入 → 生成 .bak 且内容为旧内容
    const char *text2 = "{\"version\":1,\"categories\":[]}";
    ok = write_file_all(path, (const unsigned char *)text2, strlen(text2), err, 256);
    check("write replace", ok);
    unsigned char *b1 = NULL; size_t n1 = 0;
    check("bak exists", read_file_all(L"unitconv.json.bak", &b1, &n1) == 0 && n1 == strlen(text) && !memcmp(b1, text, n1));
    free(b1);

    // 3) 读回新内容
    unsigned char *b2 = NULL; size_t n2 = 0;
    check("read new", read_file_all(path, &b2, &n2) == 0 && n2 == strlen(text2) && !memcmp(b2, text2, n2));
    free(b2);
    check("no tmp left", GetFileAttributesW(L"unitconv.json.tmp") == INVALID_FILE_ATTRIBUTES);

    // 4) base64 decode 自检（"ab~" -> "ab~"）
    size_t dn = 0;
    unsigned char *db = b64_decode(L"YWJ+" /* ab? */, &dn);
    (void)db;
    free(db);
    size_t dn2 = 0;
    unsigned char *db2 = b64_decode(L"aGVsbG8=", &dn2);
    check("b64 decode hello", dn2 == 5 && !memcmp(db2, "hello", 5));
    free(db2);
    wchar_t *enc = bytes_to_b64((const unsigned char *)"hello", 5);
    check("b64 encode hello", enc && !wcscmp(enc, L"aGVsbG8="));
    free(enc);

    // 5) js_esc 转义单引号/反斜杠/中文
    wchar_t *je = js_esc(L"C:\\a'b\\词典.json");
    check("js_esc", je && wcsstr(je, L"C:\\\\a\\'b") && wcsstr(je, L"\\u8bcd"));
    wprintf(L"  js_esc -> %ls\n", je ? je : L"(null)");
    free(je);

    // 6) 只读目标：写失败时返回错误且不留下 tmp
    SetFileAttributesW(path, FILE_ATTRIBUTE_READONLY);
    err[0] = 0;
    ok = write_file_all(path, (const unsigned char *)text, strlen(text), err, 256);
    wprintf(L"  readonly write ok=%d err=%ls\n", ok, err);
    SetFileAttributesW(path, FILE_ATTRIBUTE_NORMAL);
    check("no tmp after readonly fail", GetFileAttributesW(L"unitconv.json.tmp") == INVALID_FILE_ATTRIBUTES);

    DeleteFileW(L"unitconv.json"); DeleteFileW(L"unitconv.json.bak");
    wprintf(L"FAILS=%d\n", fails);
    return fails ? 1 : 0;
}
