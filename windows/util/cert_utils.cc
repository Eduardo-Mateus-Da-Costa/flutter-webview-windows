//
// Created by eduar on 23/09/2025.
//

#include "cert_utils.h"


namespace util {
    bool ReadFileAll(const std::wstring &path, std::string &out) {
        HANDLE h = CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING,
                               FILE_ATTRIBUTE_NORMAL, nullptr);
        if (h == INVALID_HANDLE_VALUE) return false;
        LARGE_INTEGER sz{};
        if (!GetFileSizeEx(h, &sz) || sz.QuadPart > 50 * 1024 * 1024) {
            CloseHandle(h);
            return false;
        }
        std::string buf;
        buf.resize((size_t) sz.QuadPart);
        DWORD read = 0;
        BOOL ok = ReadFile(h, buf.data(), (DWORD) buf.size(), &read, nullptr);
        CloseHandle(h);
        if (!ok || read != buf.size()) return false;
        out = std::move(buf);
        return true;
    }

    bool PemToDer(const std::string &pem, std::vector<BYTE> &der) {
        auto begin = pem.find("-----BEGIN CERTIFICATE-----");
        auto end = pem.find("-----END CERTIFICATE-----");
        if (begin == std::string::npos || end == std::string::npos) return false;
        begin += strlen("-----BEGIN CERTIFICATE-----");
        std::string b64;
        b64.reserve(end - begin);
        for (size_t i = begin; i < end; ++i) {
            char c = pem[i];
            if (c != '\r' && c != '\n' && c != ' ') b64.push_back(c);
        }
        DWORD needed = 0;
        if (!CryptStringToBinaryA(b64.c_str(), (DWORD) b64.size(), CRYPT_STRING_BASE64, nullptr, &needed, nullptr,
                                  nullptr))
            return false;
        der.resize(needed);
        return CryptStringToBinaryA(b64.c_str(), (DWORD) b64.size(), CRYPT_STRING_BASE64, der.data(), &needed, nullptr,
                                    nullptr) == TRUE;
    }

    bool LoadCertDer(const std::wstring &path, std::vector<BYTE> &der) {
        std::string raw;
        if (!ReadFileAll(path, raw)) return false;
        // Tenta DER direto (binário)
        if (raw.size() > 4 && (unsigned char) raw[0] == 0x30) {
            // SEQUENCE
            der.assign(raw.begin(), raw.end());
            return true;
        }
        // Tenta PEM
        return PemToDer(raw, der);
    }

    bool GetCertThumbprint(PCCERT_CONTEXT ctx, std::vector<BYTE> &sha1) {
        DWORD cb = 0;
        if (!CertGetCertificateContextProperty(ctx, CERT_HASH_PROP_ID, nullptr, &cb)) return false;
        sha1.resize(cb);
        return CertGetCertificateContextProperty(ctx, CERT_HASH_PROP_ID, sha1.data(), &cb) == TRUE;
    }

    std::wstring Hex(const std::vector<BYTE> &v) {
        wchar_t buf[3];
        std::wstring s;
        for (BYTE b: v) {
            swprintf(buf, 3, L"%02X", b);
            s += buf;
        }
        return s;
    }


    bool FindInStore(HCERTSTORE store, const std::vector<BYTE> &sha1) {
        CRYPT_HASH_BLOB blob{};
        blob.cbData = static_cast<DWORD>(sha1.size());
        blob.pbData = const_cast<BYTE *>(sha1.data());

        PCCERT_CONTEXT found = CertFindCertificateInStore(
            store,
            X509_ASN_ENCODING | PKCS_7_ASN_ENCODING,
            0,
            CERT_FIND_HASH, // ou CERT_FIND_SHA1_HASH
            &blob,
            nullptr
        );
        if (found) {
            CertFreeCertificateContext(found);
            return true;
        }
        return false;
    }

    bool IsRootCAInstalledByThumbprint(const std::vector<BYTE> &sha1) {
        // Precisa ser no ROOT

        static const wchar_t *STORES[] = {
            L"Root", // CurrentUser - Raiz
        };
        for (auto name: STORES) {
            if (HCERTSTORE s = CertOpenStore(CERT_STORE_PROV_SYSTEM, 0, 0,
                                             CERT_SYSTEM_STORE_CURRENT_USER | CERT_STORE_READONLY_FLAG, name)) {
                bool ok = FindInStore(s, sha1);
                CertCloseStore(s, 0);
                if (ok) return true;
            }
        }
        // Opcional: procurar também em LocalMachine
        static const wchar_t *LM_STORES[] = {L"Root",};
        for (auto name: LM_STORES) {
            if (HCERTSTORE s = CertOpenStore(CERT_STORE_PROV_SYSTEM, 0, 0,
                                             CERT_SYSTEM_STORE_LOCAL_MACHINE | CERT_STORE_READONLY_FLAG, name)) {
                bool ok = FindInStore(s, sha1);
                CertCloseStore(s, 0);
                if (ok) return true;
            }
        }
        return false;
    }


    PCCERT_CONTEXT CreateCertContextFromDer(const std::vector<BYTE> &der) {
        return CertCreateCertificateContext(X509_ASN_ENCODING | PKCS_7_ASN_ENCODING,
                                            der.data(), (DWORD) der.size());
    }

    void ShowInstallDialog(PCCERT_CONTEXT ctx, HWND parent) {
        CRYPTUI_VIEWCERTIFICATE_STRUCTW s{};
        s.dwSize = sizeof(s);
        s.hwndParent = parent;
        s.pCertContext = ctx;
        s.szTitle = L"Certificado de Navega\u00E7\u00E3o Segura";
        BOOL properties_changed = FALSE;
        CryptUIDlgViewCertificateW(&s, &properties_changed);
    }

    std::vector<BYTE> HexToBytes(std::string hex) {
        // remove espaços e dois-pontos, se existirem
        hex.erase(std::remove_if(hex.begin(), hex.end(),
                                 [](unsigned char c) { return c == ' ' || c == ':'; }), hex.end());
        if (hex.size() % 2) return {};
        std::vector<BYTE> out;
        out.reserve(hex.size() / 2);
        for (size_t i = 0; i < hex.size(); i += 2)
            out.push_back(static_cast<BYTE>(strtoul(hex.substr(i, 2).c_str(), nullptr, 16)));
        return out;
    }

    bool InstallCertificateToRoot(PCCERT_CONTEXT certContext) {
        HCERTSTORE hStore = CertOpenStore(
            CERT_STORE_PROV_SYSTEM,
            0,
            NULL,
            CERT_SYSTEM_STORE_CURRENT_USER, // ou CERT_SYSTEM_STORE_LOCAL_MACHINE
            L"ROOT"
        );

        if (!hStore) {
            return false;
        }

        BOOL result = CertAddCertificateContextToStore(
            hStore,
            certContext,
            CERT_STORE_ADD_REPLACE_EXISTING, // Substitui se já existir
            nullptr
        );

        CertCloseStore(hStore, 0);
        return result == TRUE;
    }

    PCCERT_CONTEXT LoadCertFromFile(const std::wstring& path) {
        HANDLE hFile = CreateFileW(
            path.c_str(),
            GENERIC_READ,
            FILE_SHARE_READ,
            NULL,
            OPEN_EXISTING,
            FILE_ATTRIBUTE_NORMAL,
            NULL
        );

        if (hFile == INVALID_HANDLE_VALUE) {
            printf("Erro: Não conseguiu abrir o certificado em %ls\n", path.c_str());
            fflush(stdout);
            return nullptr;
        }

        DWORD size = GetFileSize(hFile, NULL);
        if (size == INVALID_FILE_SIZE || size == 0) {
            printf("Erro: Certificado vazio ou tamanho inválido em %ls\n", path.c_str());
            fflush(stdout);
            CloseHandle(hFile);
            return nullptr;
        }

        std::vector<BYTE> buffer(size);
        DWORD bytesRead = 0;
        if (!ReadFile(hFile, buffer.data(), size, &bytesRead, NULL) || bytesRead != size) {
            printf("Erro: Falha ao ler o conteúdo do certificado em %ls\n", path.c_str());
            fflush(stdout);
            CloseHandle(hFile);
            return nullptr;
        }
        CloseHandle(hFile);

        // Detecta se é PEM ou DER
        std::string fileContent(reinterpret_cast<char*>(buffer.data()), buffer.size());
        PCCERT_CONTEXT ctx = nullptr;

        if (fileContent.find("-----BEGIN CERTIFICATE-----") != std::string::npos) {
            // ===== É PEM, converter para DER =====
            printf("Certificado está em formato PEM, convertendo para DER...\n");
            fflush(stdout);

            DWORD derSize = 0;
            if (!CryptStringToBinaryA(fileContent.c_str(), (DWORD)fileContent.size(),
                                      CRYPT_STRING_BASE64HEADER, NULL, &derSize, NULL, NULL)) {
                printf("Erro: Falha ao calcular tamanho do DER a partir do PEM em %ls\n", path.c_str());
                fflush(stdout);
                return nullptr;
                                      }

            std::vector<BYTE> derBuffer(derSize);
            if (!CryptStringToBinaryA(fileContent.c_str(), (DWORD)fileContent.size(),
                                      CRYPT_STRING_BASE64HEADER, derBuffer.data(), &derSize, NULL, NULL)) {
                printf("Erro: Falha ao converter PEM para DER em %ls\n", path.c_str());
                fflush(stdout);
                return nullptr;
                                      }

            ctx = CertCreateCertificateContext(X509_ASN_ENCODING | PKCS_7_ASN_ENCODING,
                                               derBuffer.data(), derSize);
        } else {
            // ===== É DER direto =====
            printf("Certificado está em formato DER, usando diretamente...\n");
            fflush(stdout);
            ctx = CertCreateCertificateContext(X509_ASN_ENCODING | PKCS_7_ASN_ENCODING,
                                               buffer.data(), size);
        }

        if (!ctx) {
            printf("Erro: Certificado inválido ou formato não suportado em %ls\n", path.c_str());
            fflush(stdout);
        }

        return ctx;
    }
} // namespace util
