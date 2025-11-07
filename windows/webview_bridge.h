#pragma once
#include <windows.h>
#include <flutter/plugin_registrar_windows.h>
#include <flutter/standard_method_codec.h>
#include <flutter/texture_registrar.h>
#include <atomic>
#include <memory>
#include <mutex>
#include "memory/ipc_manager.h"
#include "memory/webview_message_data.h"
#include <unordered_map>
#include <optional>
#include "graphics_context.h"
#include "texture_bridge.h"
#include "webview.h"
#include <functional>
#include <queue>

class WebviewBridge final : public IpcListener {
public:
    WebviewBridge(flutter::TextureRegistrar *texture_registrar,
                  GraphicsContext *graphics_context,
                  std::unique_ptr<Webview> webview,
                  bool log_native = false);

    ~WebviewBridge() override;

    [[nodiscard]] TextureBridge *texture_bridge() const { return texture_bridge_.get(); }

    [[nodiscard]] int64_t texture_id() const { return texture_id_; }
    std::unique_ptr<Webview> webview_;

    void OnIpcMessage(const WebviewMessageData& msg) override;

    void NotifyFrameReady();

private:
    std::unique_ptr<flutter::TextureVariant> flutter_texture_{};
    std::unique_ptr<TextureBridge> texture_bridge_;
    std::atomic<bool> present_pending_{false};
    std::atomic<bool> command_pending_{false};
    std::atomic<bool> disposed_;
    bool log_native_{false};

    int64_t frame_wake_ups_{0};

    flutter::TextureRegistrar *texture_registrar_{};
    int64_t texture_id_;

    void RegisterEventHandlers();
    void OnPermissionRequested(
      const std::string& url, WebviewPermissionKind permissionKind,
      bool is_user_initiated,
      const Webview::WebviewPermissionRequestedCompleter& completer);

    void InitMessageWindow();
    void DestroyMessageWindow();

    static LRESULT CALLBACK WndProcStatic(HWND hwnd, UINT message,
                                        WPARAM wparam, LPARAM lparam);
    LRESULT WndProc(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam);

    HWND msg_hwnd_;
    static UINT kPresentMsgId_;

    static UINT kCommandMsgId_;

    std::mutex command_mutex_;
    std::queue<std::function<void()>> command_queue_;

    void RunOnUiThread(std::function<void()> fn);
    void ProcessPendingCommands();

    void Dispose();


    struct PendingRequest {
        // callback JSON de resposta
        std::function<void(const nlohmann::json&)> resolve;
        // callback timeout/erro/cancel
        std::function<void()> cancel;
    };

    std::mutex pending_mutex_;
    std::unordered_map<uint64_t, PendingRequest> pending_requests_;
    std::atomic<uint64_t> next_request_id_{1};
    uint64_t NextRequestId();
    void AddPendingRequest(uint64_t id, PendingRequest req);
    std::optional<PendingRequest> TakePendingRequest(uint64_t id);
    void CancelAllPendingRequests();

    void Log(const std::string& message) const {
        if (log_native_) {
            printf("[webview_bridge] %s\n", message.c_str());

            // nlohmann::json d;
            // d["log"] = message;
            // WebviewMessageData msg = WebviewMessageData::Receive(WebviewReceiveMessageType::log, d);
            // IpcManager::Instance().Send(texture_id_, msg);

            fflush(stdout);
        }
    }
};
