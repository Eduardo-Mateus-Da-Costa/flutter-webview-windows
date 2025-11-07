#include "include/webview_windows/webview_windows_plugin.h"

#include <flutter/method_channel.h>
#include <flutter/plugin_registrar_windows.h>
#include <flutter/standard_method_codec.h>
#include <windows.h>
#include <cstdio>
#include <memory>
#include <string>
#include <unordered_map>

#include "webview_bridge.h"
#include "webview_host.h"
#include "webview_platform.h"
#include "util/string_converter.h"
#include "util/cert_utils.h"
#include "memory/ipc_manager.h"
#include "memory/webview_message_data.h"

#pragma comment(lib, "dxgi.lib")
#pragma comment(lib, "d3d11.lib")

namespace {
    constexpr auto kMethodInitialize = "initialize";
    constexpr auto kMethodDispose = "dispose";
    constexpr auto kMethodInitializeEnvironment = "initializeEnvironment";
    constexpr auto kMethodReinitializeEnvironment = "reinitializeEnvironment";
    constexpr auto kMethodGetWebViewVersion = "getWebViewVersion";
    constexpr auto kMethodCheckRootCAInstalled = "checkRootCAInstalled";
    constexpr auto kMethodPromptInstallRootCA = "promptInstallRootCA";

    constexpr auto kErrorCodeInvalidId = "invalid_id";
    constexpr auto kErrorCodeEnvironmentCreationFailed =
            "environment_creation_failed";
    constexpr auto kErrorCodeEnvironmentAlreadyInitialized =
            "environment_already_initialized";
    constexpr auto kErrorCodeWebviewCreationFailed = "webview_creation_failed";
    constexpr auto kErrorUnsupportedPlatform = "unsupported_platform";

    template<typename T>
    std::optional<T> GetOptionalValue(const flutter::EncodableMap &map,
                                      const std::string &key) {
        const auto it = map.find(flutter::EncodableValue(key));
        if (it != map.end()) {
            const auto val = std::get_if<T>(&it->second);
            if (val) {
                return *val;
            }
        }
        return std::nullopt;
    }

    class WebviewWindowsPlugin : public flutter::Plugin {
    public:
        static void RegisterWithRegistrar(flutter::PluginRegistrarWindows *registrar);

        WebviewWindowsPlugin(flutter::TextureRegistrar *textures,
                             flutter::BinaryMessenger *messenger);

        virtual ~WebviewWindowsPlugin();

    private:
        std::unique_ptr<WebviewPlatform> platform_;
        std::unique_ptr<WebviewHost> webview_host_;
        std::unordered_map<int64_t, std::unique_ptr<WebviewBridge> > instances_;
        flutter::PluginRegistrarWindows *registrar_;
        bool log = false;

        WNDCLASS window_class_ = {};
        flutter::TextureRegistrar *textures_;
        flutter::BinaryMessenger *messenger_;

        bool InitPlatform();

        void Log(const std::string &message) const {
            if (log) {
                printf("[webview_windows_plugin] %s\n", message.c_str());
                fflush(stdout);
            }
        }

        void DisposeAllInstances() {
            // Fecha todas as webviews abertas (se houver) e limpa o mapa
            Log("Disposing all webview instances.");
            for (auto it = instances_.begin(); it != instances_.end();) {
                auto *bridge = it->second.get();
                IpcManager::Instance().UnregisterEndpoint(it->first, bridge);
                bridge->webview_->Close();
                it = instances_.erase(it);
            }
        }

        void CreateWebviewInstance(
            std::unique_ptr<flutter::MethodResult<flutter::EncodableValue> > result,
            const flutter::EncodableValue *arguments
        );

        // Called when a method is called on this plugin's channel from Dart.
        void HandleMethodCall(
            const flutter::MethodCall<flutter::EncodableValue> &method_call,
            std::unique_ptr<flutter::MethodResult<flutter::EncodableValue> > result);

        void DisposeWebviewInstance(int64_t texture_id,
                                    std::unique_ptr<flutter::MethodResult<flutter::EncodableValue> > result);
    };

    // static
    void WebviewWindowsPlugin::RegisterWithRegistrar(
        flutter::PluginRegistrarWindows *registrar) {
        auto channel =
                std::make_unique<flutter::MethodChannel<flutter::EncodableValue> >(
                    registrar->messenger(), "io.jns.webview.win",
                    &flutter::StandardMethodCodec::GetInstance());

        auto plugin = std::make_unique<WebviewWindowsPlugin>(
            registrar->texture_registrar(), registrar->messenger());
        plugin->registrar_ = registrar;

        channel->SetMethodCallHandler(
            [plugin_pointer = plugin.get()](const auto &call, auto result) {
                plugin_pointer->HandleMethodCall(call, std::move(result));
            });

        registrar->AddPlugin(std::move(plugin));
    }

    WebviewWindowsPlugin::WebviewWindowsPlugin(flutter::TextureRegistrar *textures,
                                               flutter::BinaryMessenger *messenger)
        : textures_(textures), messenger_(messenger) {
        window_class_.lpszClassName = L"FlutterWebviewMessage";
        window_class_.lpfnWndProc = &DefWindowProc;
        RegisterClass(&window_class_);
    }

    WebviewWindowsPlugin::~WebviewWindowsPlugin() {
        instances_.clear();
        UnregisterClass(window_class_.lpszClassName, nullptr);
    }

    void WebviewWindowsPlugin::HandleMethodCall(
        const flutter::MethodCall<flutter::EncodableValue> &method_call,
        std::unique_ptr<flutter::MethodResult<flutter::EncodableValue> > result) {
        Log("HandleMethodCall: " + method_call.method_name());
        auto args_ptr = method_call.arguments();
        Log("MethodCall arguments ptr: " + std::to_string(
                reinterpret_cast<std::uintptr_t>(args_ptr)
            ));

        if (method_call.method_name().compare(kMethodInitializeEnvironment) == 0) {
            if (webview_host_) {
                return result->Error(kErrorCodeEnvironmentAlreadyInitialized,
                                     "The webview environment is already initialized");
            }

            if (!InitPlatform()) {
                return result->Error(kErrorUnsupportedPlatform,
                                     "The platform is not supported");
            }

            const auto &map = std::get<flutter::EncodableMap>(*method_call.arguments());

            std::optional<std::wstring> browser_exe_wpath = std::nullopt;
            std::optional<std::string> browser_exe_path =
                    GetOptionalValue<std::string>(map, "browserExePath");
            if (browser_exe_path) {
                browser_exe_wpath = util::Utf16FromUtf8(*browser_exe_path);
            }

            std::optional<std::wstring> user_data_wpath = std::nullopt;
            std::optional<std::string> user_data_path =
                    GetOptionalValue<std::string>(map, "userDataPath");
            if (user_data_path) {
                user_data_wpath = util::Utf16FromUtf8(*user_data_path);
            } else {
                user_data_wpath = platform_->GetDefaultDataDirectory();
            }

            std::optional<std::string> additional_args =
                    GetOptionalValue<std::string>(map, "additionalArguments");


            std::vector<std::string> issuer_allow_list = {};
            std::optional<std::string> proxy_username;
            std::optional<std::string> proxy_password;
            std::optional<std::string> proxy_auth_url;
            if (const auto it = map.find(flutter::EncodableValue("proxyConfig"));
                it != map.end() && std::holds_alternative<flutter::EncodableMap>(it->second)) {
                const auto &proxy_map = std::get<flutter::EncodableMap>(it->second);


                if (auto p = proxy_map.find(flutter::EncodableValue("issuerAllowList"));
                    p != proxy_map.end() && std::holds_alternative<flutter::EncodableList>(p->second)) {
                    const auto &list = std::get<flutter::EncodableList>(p->second);
                    for (const auto &item: list) {
                        if (std::holds_alternative<std::string>(item)) {
                            issuer_allow_list.push_back(std::get<std::string>(item));
                        }
                    }
                }

                if (auto p = proxy_map.find(flutter::EncodableValue("proxyUsername"));
                    p != proxy_map.end() && std::holds_alternative<std::string>(p->second)) {
                    proxy_username = std::get<std::string>(p->second);
                }

                if (auto p = proxy_map.find(flutter::EncodableValue("proxyPassword"));
                    p != proxy_map.end() && std::holds_alternative<std::string>(p->second)) {
                    proxy_password = std::get<std::string>(p->second);
                }

                if (auto p = proxy_map.find(flutter::EncodableValue("proxyAuthURL"));
                    p != proxy_map.end() && std::holds_alternative<std::string>(p->second)) {
                    proxy_auth_url = std::get<std::string>(p->second);
                }
            }

            webview_host_ = std::move(WebviewHost::Create(
                platform_.get(), user_data_wpath, browser_exe_wpath, additional_args, issuer_allow_list, proxy_username,
                proxy_password, proxy_auth_url));
            if (!webview_host_) {
                return result->Error(kErrorCodeEnvironmentCreationFailed);
            }

            return result->Success();
        }

        if (method_call.method_name().compare(kMethodReinitializeEnvironment) == 0) {
            if (!InitPlatform()) {
                return result->Error(kErrorUnsupportedPlatform, "The platform is not supported");
            }

            DisposeAllInstances();
            webview_host_.reset();

            const auto &map = std::get<flutter::EncodableMap>(*method_call.arguments());

            std::optional<std::wstring> browser_exe_wpath = std::nullopt;
            if (auto browser_exe_path = GetOptionalValue<std::string>(map, "browserExePath")) {
                browser_exe_wpath = util::Utf16FromUtf8(*browser_exe_path);
            }

            std::optional<std::wstring> user_data_wpath = std::nullopt;
            if (auto user_data_path = GetOptionalValue<std::string>(map, "userDataPath")) {
                user_data_wpath = util::Utf16FromUtf8(*user_data_path);
            } else {
                user_data_wpath = platform_->GetDefaultDataDirectory();
            }

            std::optional<std::string> additional_args = GetOptionalValue<std::string>(map, "additionalArguments");

            std::string proxy_flags;
            std::vector<std::string> issuer_allow_list = {};
            if (const auto it = map.find(flutter::EncodableValue("proxyConfig"));
                it != map.end() && std::holds_alternative<flutter::EncodableMap>(it->second)) {
                const auto &proxy_map = std::get<flutter::EncodableMap>(it->second);
                auto get_str = [&](const char *key) -> std::optional<std::string> {
                    auto p = proxy_map.find(flutter::EncodableValue(key));
                    if (p != proxy_map.end() && std::holds_alternative<std::string>(p->second)) {
                        auto s = std::get<std::string>(p->second);
                        if (!s.empty()) return s;
                    }
                    return std::nullopt;
                };
                auto get_bool = [&](const char *key) -> bool {
                    auto p = proxy_map.find(flutter::EncodableValue(key));
                    return (p != proxy_map.end() && std::holds_alternative<bool>(p->second))
                               ? std::get<bool>(p->second)
                               : false;
                };

                const auto proxy_url = get_str("proxyUrl");
                const auto pac_url = get_str("pacUrl");
                const auto bypass_list = get_str("bypassList");
                const bool ignore_sys = get_bool("ignoreSystemProxy");
                const bool ignore_cert_errors = get_bool("ignoreCertificateErrors");

                if (auto p = proxy_map.find(flutter::EncodableValue("issuerAllowList"));
                    p != proxy_map.end() && std::holds_alternative<flutter::EncodableList>(p->second)) {
                    const auto &list = std::get<flutter::EncodableList>(p->second);
                    for (const auto &item: list) {
                        if (std::holds_alternative<std::string>(item)) {
                            issuer_allow_list.push_back(std::get<std::string>(item));
                        }
                    }
                }

                auto add_bypass = [&](std::string &s) {
                    if (bypass_list && !bypass_list->empty()) {
                        s += " --proxy-bypass-list=\"";
                        s += *bypass_list;
                        s += "\"";
                    }
                };

                if (pac_url) {
                    proxy_flags = "--proxy-pac-url=" + *pac_url;
                    add_bypass(proxy_flags);
                } else if (proxy_url) {
                    proxy_flags = "--proxy-server=" + *proxy_url;
                    add_bypass(proxy_flags);
                } else if (ignore_sys) {
                    proxy_flags = "--no-proxy-server";
                }

                if (ignore_cert_errors) {
                    if (!proxy_flags.empty()) proxy_flags += " ";
                    proxy_flags += "--ignore-certificate-errors";
                }
            }

            std::optional<std::string> merged_args = additional_args;
            if (!proxy_flags.empty()) {
                if (merged_args && !merged_args->empty()) {
                    *merged_args += " " + proxy_flags;
                } else {
                    merged_args = proxy_flags;
                }
            }

            // 5) Criar novo environment com os novos argumentos
            webview_host_ = std::move(WebviewHost::Create(
                platform_.get(), user_data_wpath, browser_exe_wpath, merged_args, issuer_allow_list));
            if (!webview_host_) {
                return result->Error(kErrorCodeEnvironmentCreationFailed);
            }
            return result->Success();
        }

        if (method_call.method_name().compare(kMethodCheckRootCAInstalled) == 0) {
            const auto &m = std::get<flutter::EncodableMap>(*method_call.arguments());
            auto it = m.find(flutter::EncodableValue("thumbPrint"));
            if (it == m.end() || !std::holds_alternative<std::string>(it->second))
                return result->Error("bad_args", "thumbprint required (HEX)");

            auto sha1 = util::HexToBytes(std::get<std::string>(it->second));
            bool ok = !sha1.empty() && util::IsRootCAInstalledByThumbprint(sha1);
            result->Success(flutter::EncodableValue(ok));
            return;
        }

        if (method_call.method_name().compare(kMethodPromptInstallRootCA) == 0) {
            const auto &m = std::get<flutter::EncodableMap>(*method_call.arguments());
            std::wstring cert_path;
            bool prefer_machine = false;

            if (auto it = m.find(flutter::EncodableValue("certPath"));
                it != m.end() && std::holds_alternative<std::string>(it->second)) {
                cert_path = util::Utf16FromUtf8(std::get<std::string>(it->second));
            } else {
                return result->Error("bad_args", "certPath required");
            }
            if (auto it = m.find(flutter::EncodableValue("preferMachineStore"));
                it != m.end() && std::holds_alternative<bool>(it->second)) {
                prefer_machine = std::get<bool>(it->second);
            }
            printf("Installing cert from: %ls\n", cert_path.c_str());
            fflush(stdout);
            PCCERT_CONTEXT cert = util::LoadCertFromFile(cert_path);
            if (!cert) {
                return result->Error("cert_load_failed", "Cannot read certificate file.");
            }
            if (!util::InstallCertificateToRoot(cert)) {
                return result->Error("cert_parse_failed", "Invalid certificate.");
            }
            CertFreeCertificateContext(cert);
            result->Success();
            return;
        }

        if (method_call.method_name().compare(kMethodGetWebViewVersion) == 0) {
            LPWSTR version_info = nullptr;
            auto hr = GetAvailableCoreWebView2BrowserVersionString(nullptr, &version_info);
            if (SUCCEEDED(hr) && version_info != nullptr) {
                return result->Success(flutter::EncodableValue(util::Utf8FromUtf16(version_info)));
            } else {
                return result->Success();
            }
        }

        if (method_call.method_name().compare(kMethodInitialize) == 0) {
            return CreateWebviewInstance(std::move(result), method_call.arguments());
        }

        if (method_call.method_name().compare(kMethodDispose) == 0) {
            if (const auto texture_id = std::get_if<int64_t>(method_call.arguments())) {
                return DisposeWebviewInstance(*texture_id, std::move(result));
            } else {
                return result->Error(kErrorCodeInvalidId);
            }
        } else {
            result->NotImplemented();
        }
    }

    void WebviewWindowsPlugin::DisposeWebviewInstance(int64_t texture_id,
                                                      std::unique_ptr<flutter::MethodResult<flutter::EncodableValue> >
                                                      result) {
        Log("Disposing webview instance: " + std::to_string(texture_id));
        const auto it = instances_.find(texture_id);
        if (it != instances_.end()) {
            auto *bridge = it->second.get();

            // remove o endpoint IPC
            IpcManager::Instance().UnregisterEndpoint(texture_id, bridge);

            // fecha webview
            bridge->webview_->Close();
            // remove do mapa
            instances_.erase(it);

            return result->Success();
        } else {
            return result->Error(kErrorCodeInvalidId);
        }
    }

    void WebviewWindowsPlugin::CreateWebviewInstance(
        std::unique_ptr<flutter::MethodResult<flutter::EncodableValue> > result,
        const flutter::EncodableValue *arguments) {
        Log("Creating webview instance.");
        if (!InitPlatform()) {
            return result->Error(kErrorUnsupportedPlatform,
                                 "The platform is not supported");
        }

        if (!webview_host_) {
            webview_host_ = std::move(WebviewHost::Create(
                platform_.get(), platform_->GetDefaultDataDirectory()));
            if (!webview_host_) {
                return result->Error(kErrorCodeEnvironmentCreationFailed);
            }
        }


        uint32_t pollIntervalMs = 5;
        if (arguments) {
            if (const auto *map = std::get_if<flutter::EncodableMap>(arguments)) {
                auto it = map->find(flutter::EncodableValue("pollIntervalMs"));
                if (it != map->end()) {
                    if (auto p = std::get_if<int64_t>(&it->second)) {
                        if (*p > 0 && *p < 1000) {
                            pollIntervalMs = static_cast<uint32_t>(*p);
                        }
                    }
                }
            }
        }

        bool logNative = false;
        if (arguments) {
            if (const auto *map = std::get_if<flutter::EncodableMap>(arguments)) {
                auto it = map->find(flutter::EncodableValue("logNative"));
                if (it != map->end()) {
                    if (auto p = std::get_if<bool>(&it->second)) {
                        logNative = *p;
                    }
                }
            }
        }

        log = logNative;

        auto hwnd = CreateWindowEx(0, window_class_.lpszClassName, L"", 0, CW_DEFAULT,
                                   CW_DEFAULT, 0, 0, HWND_MESSAGE, nullptr,
                                   window_class_.hInstance, nullptr);

        std::shared_ptr<flutter::MethodResult<flutter::EncodableValue> >
                shared_result = std::move(result);
        webview_host_->CreateWebview(
            hwnd, true, true,
            [shared_result, this, pollIntervalMs, logNative](std::unique_ptr<Webview> webview,
                                                             std::unique_ptr<WebviewCreationError> error) {
                if (!webview) {
                    if (error) {
                        return shared_result->Error(
                            kErrorCodeWebviewCreationFailed,
                            std::string(
                                "Creating the webview failed") + (
                                error->message.empty() ? "." : (": " + error->message)) + (
                                "HRRESULT" + std::to_string(error->hr))
                        );
                    }
                    return shared_result->Error(kErrorCodeWebviewCreationFailed,
                                                "Creating the webview failed.");
                }

                auto bridge = std::make_unique<WebviewBridge>(textures_, platform_->graphics_context(),
                                                              std::move(webview), logNative);
                auto texture_id = bridge->texture_id();

                // bridge->webview_->SetSurfaceSize(1280, 720, 1.0f);
                // bridge->texture_bridge()->Start();
                // bridge->webview_->LoadUrl("https://www.google.com");


                std::wstring toDartName =
                        L"Local\\io.jns.webview.win.toDart_" +
                        std::to_wstring(GetCurrentProcessId()) + L"_" +
                        std::to_wstring(texture_id);

                std::wstring toNativeName =
                        L"Local\\io.jns.webview.win.toNative_" +
                        std::to_wstring(GetCurrentProcessId()) + L"_" +
                        std::to_wstring(texture_id);

                const uint64_t capacityBytes = 4ull * 1024ull * 1024ull; // 4MB
                IpcManager::Instance().RegisterEndpoint(
                    texture_id,
                    toDartName,
                    toNativeName,
                    capacityBytes,
                    pollIntervalMs,
                    bridge.get() // WebviewBridge
                );
                instances_[texture_id] = std::move(bridge);

                auto response = flutter::EncodableValue(flutter::EncodableMap{
                    {
                        flutter::EncodableValue("textureId"),
                        flutter::EncodableValue(texture_id)
                    },
                    {
                        flutter::EncodableValue("toDartName"),
                        flutter::EncodableValue(util::Utf8FromUtf16(toDartName))
                    },
                    {
                        flutter::EncodableValue("toNativeName"),
                        flutter::EncodableValue(util::Utf8FromUtf16(toNativeName))
                    },
                    {
                        flutter::EncodableValue("pollIntervalMs"),
                        flutter::EncodableValue(static_cast<int64_t>(pollIntervalMs))
                    },
                });

                shared_result->Success(response);
                return;
            });
    }

    bool WebviewWindowsPlugin::InitPlatform() {
        HRESULT hr = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
        if (hr == RPC_E_CHANGED_MODE) {
            printf("COM já inicializado em modo diferente.\n");
            fflush(stdout);
        }

        if (!platform_) {
            platform_ = std::make_unique<WebviewPlatform>();
        }
        return platform_->IsSupported();
    }
} // namespace

void WebviewWindowsPluginRegisterWithRegistrar(
    FlutterDesktopPluginRegistrarRef registrar) {
    WebviewWindowsPlugin::RegisterWithRegistrar(
        flutter::PluginRegistrarManager::GetInstance()
        ->GetRegistrar<flutter::PluginRegistrarWindows>(registrar));
}
