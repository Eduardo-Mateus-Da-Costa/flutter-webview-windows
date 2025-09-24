#pragma once

#include <windows.h>
#include <wincrypt.h>
#include <vector>
#include <string>
#include <cryptuiapi.h>
#pragma comment(lib, "Cryptui.lib")


namespace util {

    bool ReadFileAll(const std::wstring& path, std::string& out);
    bool PemToDer(const std::string& pem, std::vector<BYTE>& der);
    bool LoadCertDer(const std::wstring& path, std::vector<BYTE>& der);
    bool GetCertThumbprint(PCCERT_CONTEXT ctx, std::vector<BYTE>& sha1);
    std::wstring Hex(const std::vector<BYTE>& v);
    bool FindInStore(HCERTSTORE store, const std::vector<BYTE>& sha1);
    bool IsRootCAInstalledByThumbprint(const std::vector<BYTE>& sha1);
    PCCERT_CONTEXT CreateCertContextFromDer(const std::vector<BYTE>& der);
    void ShowInstallDialog(PCCERT_CONTEXT ctx, HWND parent);
    std::vector<BYTE> HexToBytes(std::string hex);
    PCCERT_CONTEXT LoadCertFromFile(const std::wstring& path);
    bool InstallCertificateToRoot(PCCERT_CONTEXT certContext);

} // namespace util
