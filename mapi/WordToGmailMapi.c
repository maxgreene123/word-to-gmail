/*
 * WordToGmailMapi.dll - the "mail program" Windows hands a document to when
 * Word (or any program) uses "send as attachment".
 *
 * This file runs inside Word, so it does as little as possible:
 *   1. copy the attachments into a private folder under %LOCALAPPDATA%
 *      (the caller deletes its own temporary copy as soon as we return),
 *   2. write the subject, body and recipients next to them as plain text,
 *   3. start WordToGmail.exe, which does everything else.
 *
 * It never touches the network and never parses anything.
 *
 * Folder layout handed to WordToGmail.exe:
 *   outbox\<random>\subject.txt, body.txt, to.txt, cc.txt, bcc.txt   (UTF-8)
 *   outbox\<random>\a0\<file name>, a1\<file name>, ...
 */
#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <mapi.h>
#include <shlobj.h>
#include <bcrypt.h>
#include <strsafe.h>

#define MAX_FILES      100
#define MAX_RECIPIENTS 500
#define MAX_NAME_CHARS 160   /* longest attachment file name we keep */

static HINSTANCE g_module;

BOOL WINAPI DllMain(HINSTANCE module, DWORD reason, LPVOID reserved)
{
    (void)reserved;
    if (reason == DLL_PROCESS_ATTACH) {
        g_module = module;
        DisableThreadLibraryCalls(module);
    }
    return TRUE;
}

/* ---------- small helpers ---------- */

/* Converts a non-Unicode string from the calling program. Word passes UTF-8 here (so that
   accented file names survive), although this old interface officially uses the system's
   own code page. So: read it as UTF-8 if it is strictly valid UTF-8, and in
   the system code page otherwise. Accented text in a system code page is practically
   never valid UTF-8, so the two do not get confused. */
static wchar_t *ToWide(HANDLE heap, const char *text)
{
    UINT codePage = CP_UTF8;
    DWORD flags = MB_ERR_INVALID_CHARS;
    int count;
    wchar_t *wide;
    if (!text) return NULL;
    count = MultiByteToWideChar(codePage, flags, text, -1, NULL, 0);
    if (count <= 0) {
        codePage = CP_ACP;
        flags = 0;
        count = MultiByteToWideChar(codePage, flags, text, -1, NULL, 0);
    }
    if (count <= 0) return NULL;
    wide = (wchar_t *)HeapAlloc(heap, 0, (SIZE_T)count * sizeof(wchar_t));
    if (!wide) return NULL;
    if (!MultiByteToWideChar(codePage, flags, text, -1, wide, count)) return NULL;
    return wide;
}

/* Appends text to dir\name as UTF-8. With singleLine, line breaks become spaces
   and one newline is added, so each call produces exactly one line. */
static BOOL AppendText(const wchar_t *dir, const wchar_t *name, const wchar_t *text, BOOL singleLine)
{
    wchar_t path[MAX_PATH];
    HANDLE file, heap = GetProcessHeap();
    char *utf8;
    int bytes, i;
    DWORD written;
    BOOL ok;

    if (!text) text = L"";
    if (FAILED(StringCchPrintfW(path, ARRAYSIZE(path), L"%s\\%s", dir, name))) return FALSE;

    bytes = WideCharToMultiByte(CP_UTF8, 0, text, -1, NULL, 0, NULL, NULL);
    if (bytes <= 0) return FALSE;
    utf8 = (char *)HeapAlloc(heap, 0, (SIZE_T)bytes + 1);
    if (!utf8) return FALSE;
    WideCharToMultiByte(CP_UTF8, 0, text, -1, utf8, bytes, NULL, NULL);
    bytes--;                                   /* drop the terminating zero */
    if (singleLine) {
        for (i = 0; i < bytes; i++)
            if (utf8[i] == '\r' || utf8[i] == '\n') utf8[i] = ' ';
        utf8[bytes++] = '\n';
    }

    file = CreateFileW(path, FILE_APPEND_DATA, 0, NULL, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    ok = file != INVALID_HANDLE_VALUE;
    if (ok) {
        ok = WriteFile(file, utf8, (DWORD)bytes, &written, NULL) && written == (DWORD)bytes;
        CloseHandle(file);
    }
    HeapFree(heap, 0, utf8);
    return ok;
}

static BOOL IsDeviceName(const wchar_t *name)
{
    static const wchar_t *const reserved[] = { L"CON", L"PRN", L"AUX", L"NUL", L"COM", L"LPT" };
    size_t stem = 0, i;
    while (name[stem] && name[stem] != L'.') stem++;
    while (stem > 0 && name[stem - 1] == L' ') stem--;   /* "NUL .txt" is still the NUL device */
    for (i = 0; i < ARRAYSIZE(reserved); i++) {
        size_t len = i < 4 ? 3 : 4;            /* COM1..COM9, LPT1..LPT9 */
        if (stem != len || CompareStringOrdinal(name, 3, reserved[i], 3, TRUE) != CSTR_EQUAL) continue;
        if (i < 4 || (name[3] >= L'0' && name[3] <= L'9')) return TRUE;
    }
    return FALSE;
}

/* Reduces whatever the caller gave us to a plain, safe file name: no folders,
   no characters Windows forbids, not too long (the extension is kept). */
static void SafeFileName(wchar_t *out, size_t outChars, const wchar_t *in)
{
    const wchar_t *p, *base = in ? in : L"", *ext = NULL;
    size_t length = 0, extLength = 0, limit = MAX_NAME_CHARS;

    for (p = base; *p; p++)
        if (*p == L'\\' || *p == L'/' || *p == L':') base = p + 1;
    for (p = base; *p; p++)
        if (*p == L'.') ext = p;
    if (ext) extLength = (size_t)lstrlenW(ext);
    if (!ext || extLength > 10 || ext == base) { ext = NULL; extLength = 0; }

    if (limit > outChars - 1) limit = outChars - 1;
    for (p = base; *p && (!ext || p < ext) && length + extLength < limit; p++) out[length++] = *p;
    for (p = ext; p && *p && length < limit; p++) out[length++] = *p;
    out[length] = 0;

    for (p = out; *p; p++)
        if (*p < 32 || *p == L'<' || *p == L'>' || *p == L'"' || *p == L'|' || *p == L'?' || *p == L'*')
            out[p - out] = L'_';
    while (length > 0 && (out[length - 1] == L' ' || out[length - 1] == L'.')) out[--length] = 0;

    if (length == 0) StringCchCopyW(out, outChars, L"attachment");
    else if (IsDeviceName(out)) out[0] = L'_';
}

/* Creates %LOCALAPPDATA%\WordToGmail\outbox\<16 random hex digits>. */
static BOOL CreateOutboxFolder(wchar_t *dir, size_t dirChars)
{
    wchar_t *localAppData = NULL;
    unsigned char random[8];
    BOOL ok = FALSE;

    if (FAILED(SHGetKnownFolderPath(&FOLDERID_LocalAppData, 0, NULL, &localAppData))) return FALSE;
    if (SUCCEEDED(StringCchPrintfW(dir, dirChars, L"%s\\WordToGmail", localAppData))) {
        CreateDirectoryW(dir, NULL);
        if (SUCCEEDED(StringCchCatW(dir, dirChars, L"\\outbox"))) {
            CreateDirectoryW(dir, NULL);
            if (BCryptGenRandom(NULL, random, sizeof random, BCRYPT_USE_SYSTEM_PREFERRED_RNG) == 0 &&
                SUCCEEDED(StringCchPrintfW(dir + lstrlenW(dir), dirChars - (size_t)lstrlenW(dir),
                    L"\\%02x%02x%02x%02x%02x%02x%02x%02x", random[0], random[1], random[2], random[3],
                    random[4], random[5], random[6], random[7])))
                ok = CreateDirectoryW(dir, NULL);          /* fails if it already exists */
        }
    }
    CoTaskMemFree(localAppData);
    return ok;
}

/* Starts "<install folder>\WordToGmail.exe --send <dir>". The exe is found from
   this DLL's own location (<install folder>\x64\ or \x86\), never from PATH. */
static BOOL StartHelper(const wchar_t *dir)
{
    wchar_t folder[MAX_PATH], exe[MAX_PATH], command[3 * MAX_PATH];
    STARTUPINFOW startup;
    PROCESS_INFORMATION process;
    wchar_t *slash;
    DWORD length = GetModuleFileNameW(g_module, folder, ARRAYSIZE(folder));
    int i;

    if (length == 0 || length >= ARRAYSIZE(folder)) return FALSE;
    for (i = 0; i < 2; i++) {                  /* drop "\x64\WordToGmailMapi.dll" */
        slash = wcsrchr(folder, L'\\');
        if (!slash) return FALSE;
        *slash = 0;
    }
    if (FAILED(StringCchPrintfW(exe, ARRAYSIZE(exe), L"%s\\WordToGmail.exe", folder))) return FALSE;
    if (FAILED(StringCchPrintfW(command, ARRAYSIZE(command), L"\"%s\" --send \"%s\"", exe, dir))) return FALSE;

    ZeroMemory(&startup, sizeof startup);
    startup.cb = sizeof startup;
    if (!CreateProcessW(exe, command, NULL, NULL, FALSE, 0, NULL, folder, &startup, &process)) return FALSE;
    CloseHandle(process.hThread);
    CloseHandle(process.hProcess);
    return TRUE;
}

static void RemoveOutboxFolder(const wchar_t *dir)
{
    static const wchar_t *const names[] = { L"subject.txt", L"body.txt", L"to.txt", L"cc.txt", L"bcc.txt" };
    wchar_t path[MAX_PATH], pattern[MAX_PATH], file[MAX_PATH];
    WIN32_FIND_DATAW found;
    HANDLE find;
    ULONG i;

    for (i = 0; i < ARRAYSIZE(names); i++)
        if (SUCCEEDED(StringCchPrintfW(path, ARRAYSIZE(path), L"%s\\%s", dir, names[i]))) DeleteFileW(path);
    for (i = 0; i < MAX_FILES; i++) {
        if (FAILED(StringCchPrintfW(path, ARRAYSIZE(path), L"%s\\a%lu", dir, i))) break;
        if (GetFileAttributesW(path) == INVALID_FILE_ATTRIBUTES) break;
        if (SUCCEEDED(StringCchPrintfW(pattern, ARRAYSIZE(pattern), L"%s\\*", path))) {
            find = FindFirstFileW(pattern, &found);
            if (find != INVALID_HANDLE_VALUE) {
                do {
                    if (SUCCEEDED(StringCchPrintfW(file, ARRAYSIZE(file), L"%s\\%s", path, found.cFileName)))
                        DeleteFileW(file);
                } while (FindNextFileW(find, &found));
                FindClose(find);
            }
        }
        RemoveDirectoryW(path);
    }
    RemoveDirectoryW(dir);
}

/* ---------- the one function that does the work ---------- */

static ULONG Submit(const MapiMessageW *message)
{
    wchar_t dir[MAX_PATH], sub[MAX_PATH], target[MAX_PATH], name[MAX_NAME_CHARS + 1];
    ULONG i, result = MAPI_E_FAILURE;

    if (!message) return MAPI_E_FAILURE;
    if (message->nFileCount > MAX_FILES) return MAPI_E_TOO_MANY_FILES;
    if (message->nRecipCount > MAX_RECIPIENTS) return MAPI_E_TOO_MANY_RECIPIENTS;
    if (message->nFileCount && !message->lpFiles) return MAPI_E_FAILURE;
    if (message->nRecipCount && !message->lpRecips) return MAPI_E_FAILURE;
    if (!CreateOutboxFolder(dir, ARRAYSIZE(dir))) return MAPI_E_DISK_FULL;

    if (!AppendText(dir, L"subject.txt", message->lpszSubject, TRUE)) goto fail;
    if (!AppendText(dir, L"body.txt", message->lpszNoteText, FALSE)) goto fail;

    for (i = 0; i < message->nRecipCount; i++) {
        const MapiRecipDescW *recipient = &message->lpRecips[i];
        const wchar_t *address = recipient->lpszAddress && recipient->lpszAddress[0]
            ? recipient->lpszAddress : recipient->lpszName;
        const wchar_t *list = recipient->ulRecipClass == MAPI_CC ? L"cc.txt"
            : recipient->ulRecipClass == MAPI_BCC ? L"bcc.txt" : L"to.txt";
        if (address && address[0] && !AppendText(dir, list, address, TRUE)) goto fail;
    }

    for (i = 0; i < message->nFileCount; i++) {
        const MapiFileDescW *attachment = &message->lpFiles[i];
        if (!attachment->lpszPathName || !attachment->lpszPathName[0]) { result = MAPI_E_ATTACHMENT_NOT_FOUND; goto fail; }
        SafeFileName(name, ARRAYSIZE(name),
            attachment->lpszFileName && attachment->lpszFileName[0] ? attachment->lpszFileName : attachment->lpszPathName);
        if (FAILED(StringCchPrintfW(sub, ARRAYSIZE(sub), L"%s\\a%lu", dir, i)) ||
            FAILED(StringCchPrintfW(target, ARRAYSIZE(target), L"%s\\%s", sub, name)) ||
            !CreateDirectoryW(sub, NULL) ||
            !CopyFileW(attachment->lpszPathName, target, TRUE)) {
            result = MAPI_E_ATTACHMENT_OPEN_FAILURE;
            goto fail;
        }
        SetFileAttributesW(target, FILE_ATTRIBUTE_NORMAL);   /* so it can be deleted later */
    }

    if (!StartHelper(dir)) goto fail;
    return SUCCESS_SUCCESS;

fail:
    RemoveOutboxFolder(dir);
    return result;
}

/* ---------- Simple MAPI entry points ---------- */

ULONG FAR PASCAL MAPISendMailW(LHANDLE session, ULONG_PTR window, lpMapiMessageW message, FLAGS flags, ULONG reserved)
{
    (void)session; (void)window; (void)flags; (void)reserved;
    return Submit(message);
}

/* Older, non-Unicode form of the same call: convert, then share the code above. */
ULONG FAR PASCAL MAPISendMail(LHANDLE session, ULONG_PTR window, lpMapiMessage message, FLAGS flags, ULONG reserved)
{
    MapiMessageW wide;
    HANDLE heap;
    ULONG i, result = MAPI_E_INSUFFICIENT_MEMORY;
    (void)session; (void)window; (void)flags; (void)reserved;

    if (!message) return MAPI_E_FAILURE;
    if (message->nFileCount > MAX_FILES) return MAPI_E_TOO_MANY_FILES;
    if (message->nRecipCount > MAX_RECIPIENTS) return MAPI_E_TOO_MANY_RECIPIENTS;
    if (message->nFileCount && !message->lpFiles) return MAPI_E_FAILURE;
    if (message->nRecipCount && !message->lpRecips) return MAPI_E_FAILURE;

    heap = HeapCreate(0, 0, 0);                /* everything below is freed in one go */
    if (!heap) return MAPI_E_INSUFFICIENT_MEMORY;
    ZeroMemory(&wide, sizeof wide);
    wide.lpszSubject = ToWide(heap, message->lpszSubject);
    wide.lpszNoteText = ToWide(heap, message->lpszNoteText);

    if (message->nRecipCount) {
        wide.lpRecips = (lpMapiRecipDescW)HeapAlloc(heap, HEAP_ZERO_MEMORY, message->nRecipCount * sizeof(MapiRecipDescW));
        if (!wide.lpRecips) goto done;
        for (i = 0; i < message->nRecipCount; i++) {
            wide.lpRecips[i].ulRecipClass = message->lpRecips[i].ulRecipClass;
            wide.lpRecips[i].lpszName = ToWide(heap, message->lpRecips[i].lpszName);
            wide.lpRecips[i].lpszAddress = ToWide(heap, message->lpRecips[i].lpszAddress);
        }
        wide.nRecipCount = message->nRecipCount;
    }
    if (message->nFileCount) {
        wide.lpFiles = (lpMapiFileDescW)HeapAlloc(heap, HEAP_ZERO_MEMORY, message->nFileCount * sizeof(MapiFileDescW));
        if (!wide.lpFiles) goto done;
        for (i = 0; i < message->nFileCount; i++) {
            wide.lpFiles[i].lpszPathName = ToWide(heap, message->lpFiles[i].lpszPathName);
            wide.lpFiles[i].lpszFileName = ToWide(heap, message->lpFiles[i].lpszFileName);
        }
        wide.nFileCount = message->nFileCount;
    }
    result = Submit(&wide);

done:
    HeapDestroy(heap);
    return result;
}

/* "Send these files": a list of paths separated by one character (default ';'). */
ULONG FAR PASCAL MAPISendDocuments(ULONG_PTR window, LPSTR delimiter, LPSTR filePaths, LPSTR fileNames, ULONG reserved)
{
    MapiMessageW wide;
    MapiFileDescW files[MAX_FILES];
    HANDLE heap;
    wchar_t *paths, *names, *p, *n;
    wchar_t separator;
    ULONG result;
    (void)window; (void)reserved;

    if (!filePaths || !filePaths[0]) return MAPI_E_ATTACHMENT_NOT_FOUND;
    heap = HeapCreate(0, 0, 0);
    if (!heap) return MAPI_E_INSUFFICIENT_MEMORY;
    separator = delimiter && delimiter[0] ? (wchar_t)(unsigned char)delimiter[0] : L';';
    paths = ToWide(heap, filePaths);
    names = ToWide(heap, fileNames);
    ZeroMemory(&wide, sizeof wide);
    ZeroMemory(files, sizeof files);
    wide.lpFiles = files;

    for (p = paths, n = names; p && *p; ) {
        wchar_t *nextPath = wcschr(p, separator), *nextName = n ? wcschr(n, separator) : NULL;
        if (nextPath) *nextPath++ = 0;
        if (nextName) *nextName++ = 0;
        if (*p) {
            if (wide.nFileCount == MAX_FILES) { HeapDestroy(heap); return MAPI_E_TOO_MANY_FILES; }
            files[wide.nFileCount].lpszPathName = p;
            files[wide.nFileCount].lpszFileName = n;
            wide.nFileCount++;
        }
        p = nextPath;
        n = nextName;
    }
    result = paths ? Submit(&wide) : MAPI_E_INSUFFICIENT_MEMORY;
    HeapDestroy(heap);
    return result;
}

/* There is nothing to log on to here; the real sign-in happens in WordToGmail.exe. */
ULONG FAR PASCAL MAPILogon(ULONG_PTR window, LPSTR profile, LPSTR password, FLAGS flags, ULONG reserved, LPLHANDLE session)
{
    (void)window; (void)profile; (void)password; (void)flags; (void)reserved;
    if (session) *session = 1;
    return SUCCESS_SUCCESS;
}

ULONG FAR PASCAL MAPILogoff(LHANDLE session, ULONG_PTR window, FLAGS flags, ULONG reserved)
{
    (void)session; (void)window; (void)flags; (void)reserved;
    return SUCCESS_SUCCESS;
}

ULONG FAR PASCAL MAPIFreeBuffer(LPVOID memory)
{
    (void)memory;                              /* we never hand out memory */
    return SUCCESS_SUCCESS;
}

/* Reading mail and address books are deliberately not provided. */

ULONG FAR PASCAL MAPIFindNext(LHANDLE session, ULONG_PTR window, LPSTR type, LPSTR seed, FLAGS flags, ULONG reserved, LPSTR id)
{
    (void)session; (void)window; (void)type; (void)seed; (void)flags; (void)reserved; (void)id;
    return MAPI_E_NOT_SUPPORTED;
}

ULONG FAR PASCAL MAPIReadMail(LHANDLE session, ULONG_PTR window, LPSTR id, FLAGS flags, ULONG reserved, lpMapiMessage *message)
{
    (void)session; (void)window; (void)id; (void)flags; (void)reserved; (void)message;
    return MAPI_E_NOT_SUPPORTED;
}

ULONG FAR PASCAL MAPISaveMail(LHANDLE session, ULONG_PTR window, lpMapiMessage message, FLAGS flags, ULONG reserved, LPSTR id)
{
    (void)session; (void)window; (void)message; (void)flags; (void)reserved; (void)id;
    return MAPI_E_NOT_SUPPORTED;
}

ULONG FAR PASCAL MAPIDeleteMail(LHANDLE session, ULONG_PTR window, LPSTR id, FLAGS flags, ULONG reserved)
{
    (void)session; (void)window; (void)id; (void)flags; (void)reserved;
    return MAPI_E_NOT_SUPPORTED;
}

ULONG FAR PASCAL MAPIAddress(LHANDLE session, ULONG_PTR window, LPSTR caption, ULONG editFields, LPSTR labels,
    ULONG count, lpMapiRecipDesc recipients, FLAGS flags, ULONG reserved, LPULONG newCount, lpMapiRecipDesc *newRecipients)
{
    (void)session; (void)window; (void)caption; (void)editFields; (void)labels; (void)count;
    (void)recipients; (void)flags; (void)reserved; (void)newCount; (void)newRecipients;
    return MAPI_E_NOT_SUPPORTED;
}

ULONG FAR PASCAL MAPIDetails(LHANDLE session, ULONG_PTR window, lpMapiRecipDesc recipient, FLAGS flags, ULONG reserved)
{
    (void)session; (void)window; (void)recipient; (void)flags; (void)reserved;
    return MAPI_E_NOT_SUPPORTED;
}

ULONG FAR PASCAL MAPIResolveName(LHANDLE session, ULONG_PTR window, LPSTR name, FLAGS flags, ULONG reserved, lpMapiRecipDesc *recipient)
{
    (void)session; (void)window; (void)name; (void)flags; (void)reserved; (void)recipient;
    return MAPI_E_NOT_SUPPORTED;
}
