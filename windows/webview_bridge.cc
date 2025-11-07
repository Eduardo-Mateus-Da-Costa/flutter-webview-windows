#pragma warning(disable:4100 4189 4458 4456 4457)
#include "webview_bridge.h"
#include <atomic>
#include <chrono>
#include <mutex>
#include <memory>
#include "texture_bridge_gpu.h"
#include <optional>

namespace {
    const std::string &GetCursorName(const HCURSOR cursor) {
        // The cursor names correspond to the Flutter Engine names:
        // in shell/platform/windows/flutter_window_win32.cc
        static const std::string kDefaultCursorName = "basic";
        static const std::pair<std::string, const wchar_t *> mappings[] = {
            {"allScroll", IDC_SIZEALL},
            {kDefaultCursorName, IDC_ARROW},
            {"click", IDC_HAND},
            {"forbidden", IDC_NO},
            {"help", IDC_HELP},
            {"move", IDC_SIZEALL},
            {"none", nullptr},
            {"noDrop", IDC_NO},
            {"precise", IDC_CROSS},
            {"progress", IDC_APPSTARTING},
            {"text", IDC_IBEAM},
            {"resizeColumn", IDC_SIZEWE},
            {"resizeDown", IDC_SIZENS},
            {"resizeDownLeft", IDC_SIZENESW},
            {"resizeDownRight", IDC_SIZENWSE},
            {"resizeLeft", IDC_SIZEWE},
            {"resizeLeftRight", IDC_SIZEWE},
            {"resizeRight", IDC_SIZEWE},
            {"resizeRow", IDC_SIZENS},
            {"resizeUp", IDC_SIZENS},
            {"resizeUpDown", IDC_SIZENS},
            {"resizeUpLeft", IDC_SIZENWSE},
            {"resizeUpRight", IDC_SIZENESW},
            {"resizeUpLeftDownRight", IDC_SIZENWSE},
            {"resizeUpRightDownLeft", IDC_SIZENESW},
            {"wait", IDC_WAIT},
        };

        static std::map<HCURSOR, std::string> cursors;
        static bool initialized = false;

        if (!initialized) {
            initialized = true;
            for (const auto &pair: mappings) {
                HCURSOR cursor_handle = LoadCursor(nullptr, pair.second);
                if (cursor_handle) {
                    cursors[cursor_handle] = pair.first;
                }
            }
        }

        const auto it = cursors.find(cursor);
        if (it != cursors.end()) {
            return it->second;
        }
        return kDefaultCursorName;
    }
} // namespace


constexpr UINT kWmTextureReady = WM_APP + 0x100;
auto wnd_class_atom_ = ATOM{0};
auto kWndClassName = L"WebviewBridgeMessageWindowClass";
UINT WebviewBridge::kPresentMsgId_ = 0;

UINT WebviewBridge::kCommandMsgId_ = 0;


WebviewBridge::WebviewBridge(flutter::TextureRegistrar *texture_registrar,
                             GraphicsContext *graphics_context,
                             std::unique_ptr<Webview> webview,
                             bool log_native
)
    : webview_(std::move(webview)),
      texture_registrar_(texture_registrar),
      msg_hwnd_(nullptr),
      disposed_(false),
      log_native_(log_native) {
    webview_->SetLogCallback(
        [this](const std::string &message) {
            Log("[Webview] " + message);
        });
    InitMessageWindow();
    texture_bridge_ =
            std::make_unique<TextureBridgeGpu>(graphics_context, webview_->surface());

    texture_bridge_->SetLogCallback(
        [this](const std::string &message) {
            Log("[TextureBridge] " + message);
        });

    flutter_texture_ =
            std::make_unique<flutter::TextureVariant>(flutter::GpuSurfaceTexture(
                kFlutterDesktopGpuSurfaceTypeDxgiSharedHandle,
                [bridge = static_cast<TextureBridgeGpu *>(texture_bridge_.get())](
            size_t width,
            size_t height) -> const FlutterDesktopGpuSurfaceDescriptor * {
                    return bridge->GetSurfaceDescriptor(width, height);
                }));

    texture_id_ = texture_registrar_->RegisterTexture(flutter_texture_.get());

    texture_bridge_->SetOnFrameAvailable(
        [this]() {
            if (!present_pending_.load(std::memory_order_acquire)) {
              NotifyFrameReady();
            }
        });
    texture_bridge_->SetFpsLimit(60); // Default to 60 FPS
    // texture_bridge_->SetOnSurfaceSizeChanged([this](Size size) {
    //  webview_->SetSurfaceSize(size.width, size.height);
    //});
    RegisterEventHandlers();
    Log("WebviewBridge created with texture ID: " + std::to_string(texture_id_));
}

WebviewBridge::~WebviewBridge() {
    Log("WebviewBridge destructor called for texture ID: " + std::to_string(texture_id_));
    Dispose();
}


void WebviewBridge::Dispose() {
    if (disposed_.exchange(true)) {
        return;
    }
    Log("Disposing WebviewBridge for texture ID: " + std::to_string(texture_id_));

    if (texture_registrar_ && texture_id_ != 0) {
        texture_registrar_->UnregisterTexture(texture_id_);
        texture_id_ = 0;
    }

    {
        std::lock_guard<std::mutex> lock(command_mutex_);
        std::queue<std::function<void()>> empty;
        std::swap(command_queue_, empty);
    }

    CancelAllPendingRequests();

    present_pending_.store(false, std::memory_order_release);
    command_pending_.store(false, std::memory_order_release);

    DestroyMessageWindow();

    disposed_ = true;
}

void WebviewBridge::RegisterEventHandlers() {
    webview_->OnUrlChanged([this](const std::string &url) {
        nlohmann::json d;
        d["url"] = url;
        WebviewMessageData msg =
                WebviewMessageData::Receive(WebviewReceiveMessageType::urlChanged, d);
        IpcManager::Instance().Send(texture_id_, msg);
    });

    webview_->OnDownloadCompleted([this](const std::string &download_path) {
        nlohmann::json d;
        d["downloadPath"] = download_path;
        WebviewMessageData msg =
                WebviewMessageData::Receive(WebviewReceiveMessageType::downloadCompleted, d);
        IpcManager::Instance().Send(texture_id_, msg);
    });

    webview_->OnPopupWindowRequested([this](bool is_user_initiated) {
        nlohmann::json d;
        d["isUserInitiated"] = is_user_initiated;
        WebviewMessageData msg =
                WebviewMessageData::Receive(WebviewReceiveMessageType::popupRequest, d);
        IpcManager::Instance().Send(texture_id_, msg);
    });

    webview_->SetOnWebRequest([this](const std::string &json) {
        nlohmann::json d = nlohmann::json::parse(json);
        WebviewMessageData msg =
                WebviewMessageData::Receive(WebviewReceiveMessageType::webRequest, d);
        IpcManager::Instance().Send(texture_id_, msg);
    });

    webview_->OnLoadError([this](COREWEBVIEW2_WEB_ERROR_STATUS web_status) {
        nlohmann::json d;
        d["webErrorStatus"] = static_cast<int>(web_status);
        WebviewMessageData msg =
                WebviewMessageData::Receive(WebviewReceiveMessageType::onLoadError, d);
        IpcManager::Instance().Send(texture_id_, msg);
    });

    webview_->OnLoadingStateChanged([this](WebviewLoadingState state) {
        nlohmann::json d;
        d["loadingState"] = static_cast<int>(state);
        WebviewMessageData msg =
                WebviewMessageData::Receive(WebviewReceiveMessageType::loadingStateChanged, d);
        IpcManager::Instance().Send(texture_id_, msg);
    });

    webview_->OnHistoryChanged([this](WebviewHistoryChanged historyChanged) {
        nlohmann::json d;
        d["canGoBack"] = historyChanged.can_go_back;
        d["canGoForward"] = historyChanged.can_go_forward;
        WebviewMessageData msg =
                WebviewMessageData::Receive(WebviewReceiveMessageType::historyChanged, d);
        IpcManager::Instance().Send(texture_id_, msg);
    });

    webview_->OnDevtoolsProtocolEvent([this](const std::string &json) {
        nlohmann::json d = nlohmann::json::parse(json);
        WebviewMessageData msg =
                WebviewMessageData::Receive(WebviewReceiveMessageType::securityStateChanged, d);
        IpcManager::Instance().Send(texture_id_, msg);
    });

    webview_->OnDocumentTitleChanged([this](const std::string &title) {
        nlohmann::json d;
        d["title"] = title;
        WebviewMessageData msg =
                WebviewMessageData::Receive(WebviewReceiveMessageType::titleChanged, d);
        IpcManager::Instance().Send(texture_id_, msg);
    });

    webview_->OnSurfaceSizeChanged([this](size_t width, size_t height) {
        static_cast<void>(width);
        static_cast<void>(height);
        texture_bridge_->NotifySurfaceSizeChanged();
        Log("Surface size changed: " + std::to_string(width) + "x" +
            std::to_string(height));
    });

    webview_->OnCursorChanged([this](const HCURSOR cursor) {
        nlohmann::json d;
        d["cursor"] = GetCursorName(cursor);
        WebviewMessageData msg =
                WebviewMessageData::Receive(WebviewReceiveMessageType::cursorChanged, d);
        IpcManager::Instance().Send(texture_id_, msg);
    });

    webview_->OnFocusChanged([this](bool is_focused) {
        nlohmann::json d;
        d["isFocused"] = is_focused;
        WebviewMessageData msg =
                WebviewMessageData::Receive(WebviewReceiveMessageType::onFocusChanged, d);
        IpcManager::Instance().Send(texture_id_, msg);
    });

    webview_->OnWebMessageReceived([this](const std::string &message) {
        nlohmann::json d;
        d["message"] = message;
        WebviewMessageData msg =
                WebviewMessageData::Receive(WebviewReceiveMessageType::webMessageReceived, d);
        IpcManager::Instance().Send(texture_id_, msg);
    });

    webview_->OnPermissionRequested(
        [this](const std::string &url, WebviewPermissionKind kind,
               bool is_user_initiated,
               const Webview::WebviewPermissionRequestedCompleter &completer) {
            OnPermissionRequested(url, kind, is_user_initiated, completer);
        });

    webview_->OnContainsFullScreenElementChanged(
        [this](bool contains_fullscreen_element) {
            nlohmann::json d;
            d["containsFullScreenElement"] = contains_fullscreen_element;
            WebviewMessageData msg =
                    WebviewMessageData::Receive(
                        WebviewReceiveMessageType::containsFullScreenElementChanged, d);
            IpcManager::Instance().Send(texture_id_, msg);
        });

    Log("Event handlers registered.");

    // TODO: implement httpRequest method in webview to handle http request outside webview
}

void WebviewBridge::OnPermissionRequested(
    const std::string &url,
    WebviewPermissionKind permissionKind,
    bool is_user_initiated,
    const Webview::WebviewPermissionRequestedCompleter &completer) {

    Log("OnPermissionRequested: " + url);
    const uint64_t req_id = NextRequestId();

    PendingRequest req;
    req.resolve = [completer](const nlohmann::json &data) {
        std::string decision = data.value("decision", "default");
        auto state = WebviewPermissionState::Default;

        if (decision == "allow") {
            state = WebviewPermissionState::Allow;
        } else if (decision == "deny") {
            state = WebviewPermissionState::Deny;
        } else {
            state = WebviewPermissionState::Default;
        }

        completer(state);
    };

    req.cancel = [completer]() {
        // erro
        completer(WebviewPermissionState::Default);
    };

    AddPendingRequest(req_id, std::move(req));

    nlohmann::json data;
    data["requestId"] = req_id;
    data["url"] = url;
    data["isUserInitiated"] = is_user_initiated;
    data["permissionKind"] = static_cast<int>(permissionKind);

    WebviewMessageData msg =
            WebviewMessageData::Receive(WebviewReceiveMessageType::permissionRequested,
                                        data);
    IpcManager::Instance().Send(texture_id_, msg);
}


/// EVENT MESSAGE FUNCTIONS
LRESULT CALLBACK WebviewBridge::WndProcStatic(HWND hwnd, UINT msg, WPARAM w, LPARAM l) {
    WebviewBridge *self = reinterpret_cast<WebviewBridge *>(
        GetWindowLongPtr(hwnd, GWLP_USERDATA));

    if (msg == WM_NCCREATE) {
        auto cs = reinterpret_cast<CREATESTRUCT *>(l);
        SetWindowLongPtr(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(cs->lpCreateParams));
        return DefWindowProc(hwnd, msg, w, l);
    }

    if (self) {
        return self->WndProc(hwnd, msg, w, l);
    }
    return DefWindowProc(hwnd, msg, w, l);
}


LRESULT WebviewBridge::WndProc(HWND hwnd, UINT message, WPARAM wparam,
                               LPARAM lparam) {
    if (message == kPresentMsgId_) {
        if (!disposed_.load() && texture_registrar_ && texture_id_ >= 0) {
            frame_wake_ups_--;
            Log("Presenting frame. Remaining wake ups: " + std::to_string(frame_wake_ups_));
            texture_registrar_->MarkTextureFrameAvailable(texture_id_);
        }
        present_pending_.store(false, std::memory_order_release);
        return 0;
    }
    if (message == kCommandMsgId_) {
        ProcessPendingCommands();
        command_pending_.store(false, std::memory_order_release);
        return 0;
    }
    return DefWindowProc(hwnd, message, wparam, lparam);
}


void WebviewBridge::InitMessageWindow() {
    Log("InitMessageWindow called.");
    if (kPresentMsgId_ == 0) {
        kPresentMsgId_ = RegisterWindowMessage(L"WEBVIEW_BRIDGE_PRESENT_MESSAGE");
    }

    if (kCommandMsgId_ == 0) {  // 👈 NOVO
        kCommandMsgId_ = RegisterWindowMessage(L"WEBVIEW_BRIDGE_COMMAND_MESSAGE");
    }

    if (wnd_class_atom_ == 0) {
        WNDCLASS wc = {};
        wc.lpfnWndProc = &WebviewBridge::WndProcStatic;
        wc.hInstance = GetModuleHandle(nullptr);
        wc.lpszClassName = kWndClassName;
        wnd_class_atom_ = RegisterClass(&wc);
    }

    msg_hwnd_ = CreateWindowEx(0, kWndClassName, L"",
                               0, 0, 0, 0, 0,
                               HWND_MESSAGE, nullptr,
                               GetModuleHandle(nullptr), this);
    Log("Message window created.");
}

void WebviewBridge::DestroyMessageWindow() {
    if (msg_hwnd_) {
        DestroyWindow(msg_hwnd_);
        msg_hwnd_ = nullptr;
    }
}

void WebviewBridge::NotifyFrameReady() {
    if (disposed_.load() || !msg_hwnd_) return;
    bool expected = false;
    if (present_pending_.compare_exchange_strong(expected, true)) {
        frame_wake_ups_++;
        Log("Frames wake ups: " + std::to_string(frame_wake_ups_));
        PostMessage(msg_hwnd_, kPresentMsgId_, 0, 0);
    }
}

void WebviewBridge::RunOnUiThread(std::function<void()> fn) {
    if (disposed_.load()) {
        return;
    }

    {
        std::lock_guard<std::mutex> lock(command_mutex_);
        command_queue_.push(std::move(fn));
    }

    if (msg_hwnd_ != nullptr) {
        bool expected = false;
        if (command_pending_.compare_exchange_strong(expected, true,
                                                     std::memory_order_acq_rel)) {
            PostMessage(msg_hwnd_, kCommandMsgId_, 0, 0);}
    }
}

void WebviewBridge::ProcessPendingCommands() {
    constexpr int kMaxPerTick = 20;
    int processed = 0;

    for (;;) {
        std::function<void()> fn;
        {
            std::lock_guard<std::mutex> lock(command_mutex_);
            if (command_queue_.empty()) break;
            fn = std::move(command_queue_.front());
            command_queue_.pop();
        }

        if (fn) fn();
        if (++processed >= kMaxPerTick) {
            {
                std::lock_guard<std::mutex> lock(command_mutex_);
                if (!command_queue_.empty()) {
                    PostMessage(msg_hwnd_, kCommandMsgId_, 0, 0);
                    return;
                }
            }
            break;
        }
    }

    // esvaziou
    command_pending_.store(false, std::memory_order_release);
}



void WebviewBridge::OnIpcMessage(const WebviewMessageData &msg) {
    if (!msg.IsSend()) {
        return;
    }

    // No log for cursors updates, to avoid flooding the logs
    if (msg.sendType != WebviewSendMessageType::setCursorPos &&
        msg.sendType != WebviewSendMessageType::setPointerUpdate &&
        msg.sendType != WebviewSendMessageType::setPointerButtonState) {
        Log("OnIpcMessage: " + msg.ToJsonString());
    }


    using SendType = WebviewSendMessageType;
    const auto &d = msg.data;

    switch (*msg.sendType) {
        // ---------------------------------------------------------------------
        // Navegação / conteúdo
        // ---------------------------------------------------------------------
        case SendType::loadUrl: {
            std::string url = d.value("url", "");
            if (!url.empty()) {
                RunOnUiThread([this, url]() {
                    if (webview_) {
                        webview_->LoadUrl(url);
                    }
                });
            }
            break;
        }

        case SendType::loadStringContent: {
            std::string html = d.value("content", "");
            if (!html.empty()) {
                webview_->LoadStringContent(html);
            }
            break;
        }

        case SendType::reload: {
            RunOnUiThread([this]() {
                if (webview_) {
                    webview_->Reload();
                }
            });
            break;
        }

        case SendType::stop: {
            RunOnUiThread([this]() {
                if (webview_) {
                    webview_->Stop();
                }
            });
            break;
        }

        case SendType::goBack: {
            RunOnUiThread([this]() {
                if (webview_) {
                    webview_->GoBack();
                }
            });
            break;
        }

        case SendType::goForward: {
            RunOnUiThread([this]() {
                if (webview_) {
                    webview_->GoForward();
                }
            });
            break;
        }

        case SendType::backFromPopup: {
            RunOnUiThread([this]() {
                if (webview_) {
                    webview_->BackFromPopup();
                }
            });
            break;
        }

        // ---------------------------------------------------------------------
        // Tamanho / layout
        // ---------------------------------------------------------------------
        case SendType::setSize: {
            double w = d.value("width", 0.0);
            double h = d.value("height", 0.0);
            double s = d.value("scaleFactor", 1.0);

            RunOnUiThread([this, w, h, s]() {
                if (!webview_ || w <= 0.0 || h <= 0.0) {
                    return;
                }

                webview_->SetSurfaceSize(
                    static_cast<size_t>(w),
                    static_cast<size_t>(h),
                    static_cast<float>(s));

                if (texture_bridge_) {
                  texture_bridge_->Start();
                }
              });
            break;
        }

        // ---------------------------------------------------------------------
        // Input: mouse / toque
        // ---------------------------------------------------------------------
        case SendType::setCursorPos: {
            double x = d.value("position_dx", 0.0);
            double y = d.value("position_dy", 0.0);
            RunOnUiThread([this, x, y]() {
                if (webview_) {
                    webview_->SetCursorPos(x, y);
                }
            });
            break;
        }

        case SendType::setPointerUpdate: {
            int pointer = d.value("pointer", 0);
            int event = d.value("event", 0);
            double x = d.value("position_dx", 0.0);
            double y = d.value("position_dy", 0.0);
            double size = d.value("size", 0.0);
            double pres = d.value("pressure", 0.0);

            RunOnUiThread([this, pointer, event, x, y, size, pres]() {
                if (webview_) {
                    webview_->SetPointerUpdate(
                        pointer,
                        static_cast<WebviewPointerEventKind>(event),
                        x, y, size, pres);
                }
            });
            break;
        }

        case SendType::setScrollDelta: {
            double dx = d.value("delta_dx", 0.0);
            double dy = d.value("delta_dy", 0.0);
            RunOnUiThread([this, dx, dy]() {
                webview_->SetScrollDelta(dx, dy);
            });
            break;
        }

        case SendType::setPointerButtonState: {
            int button = d.value("button", 0);
            bool isDown = d.value("isDown", false);
            RunOnUiThread([this, button, isDown]() {
                webview_->SetPointerButtonState(
                 static_cast<WebviewPointerButton>(button),
                 isDown);
            });
            break;
        }

        // ---------------------------------------------------------------------
        // Ciclo de vida / fps
        // ---------------------------------------------------------------------
        case SendType::suspend: {
            RunOnUiThread([this]() {
                texture_bridge_->Stop();
                webview_->Suspend();
            });
            break;
        }

        case SendType::resume: {
            RunOnUiThread([this]() {
                webview_->Resume();
                texture_bridge_->Start();
            });
            break;
        }

        case SendType::setFpsLimit: {
            int fps = d.value("maxFps", 0);
            std::optional<int> limit;
            if (fps != 0) {
                limit = fps;
            }
            texture_bridge_->SetFpsLimit(limit);
            break;
        }

        // ---------------------------------------------------------------------
        // Virtual host mapping
        // ---------------------------------------------------------------------
        case SendType::addVirtualHostNameMapping: {
            std::string hostName = d.value("hostName", "");
            std::string path = d.value("folderPath", "");
            int accessKind = d.value("accessKind", 0);
            if (!hostName.empty() && !path.empty()) {
                RunOnUiThread([this, hostName, path, accessKind]() {
                    webview_->SetVirtualHostNameMapping(
                        hostName, path,
                        static_cast<WebviewHostResourceAccessKind>(accessKind));
                });
            }
            break;
        }

        case SendType::removeVirtualHostNameMapping: {
            std::string hostName = d.value("hostName", "");
            if (!hostName.empty()) {
                RunOnUiThread([this, hostName]() {
                    webview_->ClearVirtualHostNameMapping(hostName);
                });
            }
            break;
        }

        // ---------------------------------------------------------------------
        // Mensagens para JS
        // ---------------------------------------------------------------------
        case SendType::postWebMessage: {
            std::string message = d.value("message", "");
            if (!message.empty()) {
                RunOnUiThread([this, message]() {
                    webview_->PostWebMessage(message);
                });
            }
            break;
        }

        // ---------------------------------------------------------------------
        // Configuração de user agent / dev tools / cache
        // ---------------------------------------------------------------------
        case SendType::setUserAgent: {
            std::string ua = d.value("userAgent", "");
            if (!ua.empty()) {
                RunOnUiThread([this, ua]() {
                    webview_->SetUserAgent(ua);
                });
            }
            break;
        }

        case SendType::setAreDevToolsEnabled: {
            bool enabled = d.value("areDevToolsEnabled", false);
            RunOnUiThread([this, enabled]() {
                webview_->SetAreDevToolsEnabled(enabled);
            });
            break;
        }

        case SendType::setPopupWindowPolicy: {
            int policy = d.value("popupPolicy", 0);
            RunOnUiThread([this, policy]() {
                webview_->SetPopupWindowPolicy(
                    static_cast<WebviewPopupWindowPolicy>(policy));
            });
            break;
        }

        case SendType::openDevTools: {
            RunOnUiThread([this]() {
                webview_->OpenDevTools();
            });
            break;
        }

        case SendType::clearCookies: {
            RunOnUiThread([this]() {
                webview_->ClearCookies();
            });
            break;
        }

        case SendType::clearCache: {
            RunOnUiThread([this]() {
                webview_->ClearCache();
            });
            break;
        }

        case SendType::setCacheDisabled: {
            bool disabled = d.value("cacheDisabled", false);
            RunOnUiThread([this, disabled]() {
                webview_->SetCacheDisabled(disabled);
            });
            break;
        }

        // ---------------------------------------------------------------------
        // Aparência
        // ---------------------------------------------------------------------
        case SendType::setBackgroundColor: {
            int color = d.value("color", 0xff000000);
            RunOnUiThread([this, color]() {
                webview_->SetBackgroundColor(color);
            });
            break;
        }

        case SendType::setZoomFactor: {
            double factor = d.value("zoomFactor", 1.0);
            RunOnUiThread([this, factor]() {
                webview_->SetZoomFactor(factor);
            });
            break;
        }

        // ---------------------------------------------------------------------
        // Scripts / devtools / operações com retorno
        // ---------------------------------------------------------------------
        case SendType::addScriptToExecuteOnDocumentCreated: {
            std::string script = d.value("script", std::string());
            if (script.empty()) {
                nlohmann::json d;
                d["script_id"] = "";
                d["success"] = false;
                WebviewMessageData msg =
                        WebviewMessageData::Receive(
                            WebviewReceiveMessageType::scriptToExecuteOnDocumentCreated, d);
                IpcManager::Instance().Send(texture_id_, msg);
                break;
            }

            RunOnUiThread([this, script]() {
                webview_->AddScriptToExecuteOnDocumentCreated(
                    script,
                    [this](bool done, const std::string &script_id) {
                        nlohmann::json d;
                        d["script_id"] = script_id;
                        d["success"] = done;
                        WebviewMessageData msg =
                                WebviewMessageData::Receive(
                                    WebviewReceiveMessageType::scriptToExecuteOnDocumentCreated, d);
                        IpcManager::Instance().Send(texture_id_, msg);
                    });
            });
            break;
        }

        case SendType::removeScriptToExecuteOnDocumentCreated: {
            std::string script_id = d.value("scriptId", std::string());
            if (script_id.empty()) {
                break;
            }
            RunOnUiThread([this, script_id]() {
                webview_->RemoveScriptToExecuteOnDocumentCreated(script_id);
            });

            break;
        }
        case SendType::executeScript: {
            std::string script = d.value("script", std::string());
            if (script.empty()) {
                nlohmann::json d;
                d["result"] = "";
                d["success"] = false;
                WebviewMessageData msg =
                        WebviewMessageData::Receive(
                            WebviewReceiveMessageType::scriptExecutionResult, d);
                IpcManager::Instance().Send(texture_id_, msg);
                break;
            }

            RunOnUiThread([this, script]() {
                webview_->ExecuteScript(
                    script,
                    [this](bool done, const std::string &result_json) {
                        nlohmann::json d;
                        d["result"] = result_json;
                        d["success"] = done;
                        WebviewMessageData msg =
                                WebviewMessageData::Receive(
                                    WebviewReceiveMessageType::scriptExecutionResult, d);
                        IpcManager::Instance().Send(texture_id_, msg);
                    });
            });
            break;
        }
        case SendType::httpResponse: {
            // TODO: implement this in webview
            break;
        }
        case SendType::permissionResponse: {
            uint64_t req_id = d.value("requestId", 0ull);
            if (req_id == 0) {
                break;
            }

            auto pending = TakePendingRequest(req_id);
            if (!pending.has_value()) {
                // resolvido/expirou
                break;
            }

            if (pending->resolve) {
                pending->resolve(d);
            }
            break;
        }

        default:
            break;
    }
}

uint64_t WebviewBridge::NextRequestId() {
    return next_request_id_.fetch_add(1, std::memory_order_relaxed);
}

void WebviewBridge::AddPendingRequest(uint64_t id, PendingRequest req) {
    std::lock_guard<std::mutex> lock(pending_mutex_);
    pending_requests_[id] = std::move(req);
}

std::optional<WebviewBridge::PendingRequest> WebviewBridge::TakePendingRequest(uint64_t id) {
    std::lock_guard<std::mutex> lock(pending_mutex_);
    auto it = pending_requests_.find(id);
    if (it == pending_requests_.end()) {
        return std::nullopt;
    }
    auto req = std::move(it->second);
    pending_requests_.erase(it);
    return req;
}

void WebviewBridge::CancelAllPendingRequests() {
    Log("Canceling all pending requests.");
    std::unordered_map<uint64_t, PendingRequest> tmp; {
        std::lock_guard<std::mutex> lock(pending_mutex_);
        tmp.swap(pending_requests_);
    }
    for (auto &[id, req]: tmp) {
        if (req.cancel) {
            req.cancel();
        }
    }
}
