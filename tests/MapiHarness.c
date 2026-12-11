/*
 * Test program: plays the part of Word. It loads WordToGmailMapi.dll directly and calls it
 * the way a program does for "send as attachment". tests\Test-Dll.ps1 then checks what the
 * DLL left in the outbox folder.
 *
 * Usage: MapiHarness.exe <path to WordToGmailMapi.dll> <path to a sample file>
 */
#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <mapi.h>
#include <stdio.h>

static int failures;

static void Expect(const char *what, ULONG expected, ULONG actual)
{
    if (expected != actual) {
        failures++;
        printf("  failed: %s returned %lu, expected %lu\n", what, actual, expected);
    }
}

int wmain(int argc, wchar_t **argv)
{
    HMODULE dll;
    LPMAPISENDMAILW sendW;
    LPMAPISENDMAIL sendA;
    LPMAPISENDDOCUMENTS sendDocuments;
    LPMAPILOGON logon;
    LPMAPILOGOFF logoff;
    LPMAPIREADMAIL readMail;
    MapiMessageW wide;
    MapiRecipDescW wideRecipients[3];
    MapiFileDescW wideFiles[3];
    static MapiFileDescW tooMany[101];
    MapiMessage ansi;
    MapiRecipDesc ansiRecipient;
    MapiFileDesc ansiFile;
    char samplePath[MAX_PATH], twoPaths[2 * MAX_PATH + 2];
    LHANDLE session = 0;

    if (argc != 3) return 2;
    dll = LoadLibraryW(argv[1]);
    if (!dll) { printf("cannot load the DLL (error %lu)\n", GetLastError()); return 2; }
    sendW = (LPMAPISENDMAILW)(void *)GetProcAddress(dll, "MAPISendMailW");
    sendA = (LPMAPISENDMAIL)(void *)GetProcAddress(dll, "MAPISendMail");
    sendDocuments = (LPMAPISENDDOCUMENTS)(void *)GetProcAddress(dll, "MAPISendDocuments");
    logon = (LPMAPILOGON)(void *)GetProcAddress(dll, "MAPILogon");
    logoff = (LPMAPILOGOFF)(void *)GetProcAddress(dll, "MAPILogoff");
    readMail = (LPMAPIREADMAIL)(void *)GetProcAddress(dll, "MAPIReadMail");
    if (!sendW || !sendA || !sendDocuments || !logon || !logoff || !readMail) { printf("a function is missing from the DLL\n"); return 2; }
    WideCharToMultiByte(CP_ACP, 0, argv[2], -1, samplePath, sizeof samplePath, NULL, NULL);

    /* 1. Unicode call with awkward input: line breaks in the subject, a file name that
          tries to climb out of its folder, a missing name and a reserved device name. */
    ZeroMemory(&wide, sizeof wide);
    ZeroMemory(wideRecipients, sizeof wideRecipients);
    ZeroMemory(wideFiles, sizeof wideFiles);
    wide.lpszSubject = L"case-w \x00fc\r\nBcc: injected@example.com";
    wide.lpszNoteText = L"Hello\r\nWorld \x00e9";
    wideRecipients[0].ulRecipClass = MAPI_TO;  wideRecipients[0].lpszName = L"anna@example.com";
    wideRecipients[1].ulRecipClass = MAPI_CC;  wideRecipients[1].lpszName = L"Bob"; wideRecipients[1].lpszAddress = L"SMTP:bob@example.com";
    wideRecipients[2].ulRecipClass = MAPI_BCC; wideRecipients[2].lpszAddress = L"carol@example.com";
    wideFiles[0].lpszPathName = argv[2]; wideFiles[0].lpszFileName = L"..\\..\\evil\\Contrat \x00e9t\x00e9 \"final\"?.docx";
    wideFiles[1].lpszPathName = argv[2];
    wideFiles[2].lpszPathName = argv[2]; wideFiles[2].lpszFileName = L"NUL .txt";
    wide.nRecipCount = 3; wide.lpRecips = wideRecipients;
    wide.nFileCount = 3;  wide.lpFiles = wideFiles;
    Expect("MAPISendMailW", SUCCESS_SUCCESS, sendW(0, 0, &wide, MAPI_DIALOG, 0));

    /* 2. The older non-Unicode call. */
    ZeroMemory(&ansi, sizeof ansi);
    ZeroMemory(&ansiRecipient, sizeof ansiRecipient);
    ZeroMemory(&ansiFile, sizeof ansiFile);
    ansi.lpszSubject = "case-a";
    ansi.lpszNoteText = "ansi body";
    ansiRecipient.ulRecipClass = MAPI_TO; ansiRecipient.lpszAddress = "dave@example.com";
    ansiFile.lpszPathName = samplePath; ansiFile.lpszFileName = "ansi name.pdf";
    ansi.nRecipCount = 1; ansi.lpRecips = &ansiRecipient;
    ansi.nFileCount = 1;  ansi.lpFiles = &ansiFile;
    Expect("MAPISendMail", SUCCESS_SUCCESS, sendA(0, 0, &ansi, MAPI_DIALOG, 0));

    /* 2b. What Word really does: the non-Unicode call, but with the text in UTF-8. */
    ansi.lpszSubject = "case-u M\xC3\xA9moire \xE2\x80\x93 x";
    ansiFile.lpszFileName = "M\xC3\xA9moire \xE2\x80\x93 final.docx";
    Expect("MAPISendMail with UTF-8 text", SUCCESS_SUCCESS, sendA(0, 0, &ansi, MAPI_DIALOG, 0));

    /* 2c. What older programs do: the same call with text in the system code page
           (here e-acute as the single byte E9, which is not valid UTF-8). */
    ansi.lpszSubject = "case-l caf\xE9";
    ansiFile.lpszFileName = "caf\xE9.docx";
    Expect("MAPISendMail with code-page text", SUCCESS_SUCCESS, sendA(0, 0, &ansi, MAPI_DIALOG, 0));

    /* 3. "Send these documents": two paths and two names separated by ';'. */
    sprintf_s(twoPaths, sizeof twoPaths, "%s;%s", samplePath, samplePath);
    Expect("MAPISendDocuments", SUCCESS_SUCCESS, sendDocuments(0, ";", twoPaths, "one.docx;two.docx", 0));

    /* 4. Failures must be reported to the caller and leave nothing behind. */
    ZeroMemory(&wide, sizeof wide);
    ZeroMemory(wideFiles, sizeof wideFiles);
    wide.lpszSubject = L"case-missing";
    wideFiles[0].lpszPathName = L"C:\\this\\file\\does\\not\\exist.docx";
    wide.nFileCount = 1; wide.lpFiles = wideFiles;
    Expect("MAPISendMailW with a missing file", MAPI_E_ATTACHMENT_OPEN_FAILURE, sendW(0, 0, &wide, 0, 0));

    wide.nFileCount = 101; wide.lpFiles = tooMany;
    Expect("MAPISendMailW with 101 files", MAPI_E_TOO_MANY_FILES, sendW(0, 0, &wide, 0, 0));
    Expect("MAPISendMailW with no message", MAPI_E_FAILURE, sendW(0, 0, NULL, 0, 0));

    /* 5. The rest of the interface. */
    Expect("MAPILogon", SUCCESS_SUCCESS, logon(0, NULL, NULL, 0, 0, &session));
    Expect("MAPILogoff", SUCCESS_SUCCESS, logoff(session, 0, 0, 0));
    Expect("MAPIReadMail", MAPI_E_NOT_SUPPORTED, readMail(0, 0, NULL, 0, 0, NULL));

    return failures ? 1 : 0;
}
