#pragma warning(disable:4100)

#include "webview.h"

#include <wrl.h>
#include <iostream>
#include <winuser.h>
#include <WebView2.h>

#include "util/composition.desktop.interop.h"
#include "util/string_converter.h"
#include "webview_host.h"
#include <nlohmann/json.hpp>
#include <functional>

using namespace Microsoft::WRL;

namespace {
    inline void ConvertColor(COREWEBVIEW2_COLOR &webview_color, int32_t color) {
        webview_color.B = color & 0xFF;
        webview_color.G = (color >> 8) & 0xFF;
        webview_color.R = (color >> 16) & 0xFF;
        webview_color.A = (color >> 24) & 0xFF;
    }

    inline WebviewPermissionKind CW2PermissionKindToPermissionKind(
        COREWEBVIEW2_PERMISSION_KIND kind) {
        using k = COREWEBVIEW2_PERMISSION_KIND;
        switch (kind) {
            case k::COREWEBVIEW2_PERMISSION_KIND_MICROPHONE:
                return WebviewPermissionKind::Microphone;
            case k::COREWEBVIEW2_PERMISSION_KIND_CAMERA:
                return WebviewPermissionKind::Camera;
            case k::COREWEBVIEW2_PERMISSION_KIND_GEOLOCATION:
                return WebviewPermissionKind::GeoLocation;
            case k::COREWEBVIEW2_PERMISSION_KIND_NOTIFICATIONS:
                return WebviewPermissionKind::Notifications;
            case k::COREWEBVIEW2_PERMISSION_KIND_OTHER_SENSORS:
                return WebviewPermissionKind::OtherSensors;
            case k::COREWEBVIEW2_PERMISSION_KIND_CLIPBOARD_READ:
                return WebviewPermissionKind::ClipboardRead;
            default:
                return WebviewPermissionKind::Unknown;
        }
    }

    inline COREWEBVIEW2_PERMISSION_STATE WebViewPermissionStateToCW2PermissionState(
        WebviewPermissionState state) {
        using s = COREWEBVIEW2_PERMISSION_STATE;
        switch (state) {
            case WebviewPermissionState::Allow:
                return s::COREWEBVIEW2_PERMISSION_STATE_ALLOW;
            case WebviewPermissionState::Deny:
                return s::COREWEBVIEW2_PERMISSION_STATE_DENY;
            default:
                return s::COREWEBVIEW2_PERMISSION_STATE_DEFAULT;
        }
    }
} // namespace

Webview::Webview(
    wil::com_ptr<ICoreWebView2CompositionController> composition_controller,
    WebviewHost *host, HWND hwnd, bool owns_window, bool offscreen_only,
    std::vector<std::string> issuer_allow_list,
    std::optional<std::string> proxy_username,
    std::optional<std::string> proxy_password,
    std::optional<std::string> proxy_auth_url
)
    : composition_controller_(std::move(composition_controller)), issuer_allow_list_(std::move(issuer_allow_list)),
      proxy_username_(std::move(proxy_username)), proxy_password_(std::move(proxy_password)),
      proxy_auth_url_(std::move(proxy_auth_url)),
      host_(host),
      hwnd_(hwnd),
      owns_window_(owns_window) {
    webview_controller_ =
            composition_controller_.try_query<ICoreWebView2Controller3>();

    if (!webview_controller_ ||
        FAILED(webview_controller_->get_CoreWebView2(webview_.put()))) {
        return;
    }

    webview_controller_->put_BoundsMode(COREWEBVIEW2_BOUNDS_MODE_USE_RAW_PIXELS);
    webview_controller_->put_ShouldDetectMonitorScaleChanges(FALSE);
    webview_controller_->put_RasterizationScale(1.0);

    if (SUCCEEDED(webview_->get_Settings(settings_.put()))) {
        settings2_ = settings_.try_query<ICoreWebView2Settings2>();

        settings_->put_IsStatusBarEnabled(FALSE);
        settings_->put_AreDefaultContextMenusEnabled(FALSE);
    }

    EnableSecurityUpdates();
    RegisterEventHandlers();

    is_valid_ = CreateSurface(host->compositor(), hwnd, offscreen_only);
}

Webview::~Webview() {
    if (owns_window_) {
        DestroyWindow(hwnd_);
    }
}

bool Webview::CreateSurface(
    winrt::com_ptr<ABI::Windows::UI::Composition::ICompositor> compositor,
    HWND hwnd, bool offscreen_only) {
    winrt::com_ptr<ABI::Windows::UI::Composition::IContainerVisual> root;
    if (FAILED(compositor->CreateContainerVisual(root.put()))) {
        return false;
    }

    surface_ = root.try_as<ABI::Windows::UI::Composition::IVisual>();
    assert(surface_);

    // initial size. doesn't matter as we resize the surface anyway.
    surface_->put_Size({1280, 720});
    surface_->put_IsVisible(true);

    // Create on-screen window for debugging purposes
    if (!offscreen_only) {
        window_target_ = util::TryCreateDesktopWindowTarget(compositor, hwnd);
        auto composition_target =
                window_target_
                .try_as<ABI::Windows::UI::Composition::ICompositionTarget>();
        if (composition_target) {
            composition_target->put_Root(surface_.get());
        }
    }

    winrt::com_ptr<ABI::Windows::UI::Composition::IVisual> webview_visual;
    compositor->CreateContainerVisual(
        reinterpret_cast<ABI::Windows::UI::Composition::IContainerVisual **>(
            webview_visual.put()));

    auto webview_visual2 =
            webview_visual.try_as<ABI::Windows::UI::Composition::IVisual2>();
    if (webview_visual2) {
        webview_visual2->put_RelativeSizeAdjustment({1.0f, 1.0f});
    }

    winrt::com_ptr<ABI::Windows::UI::Composition::IVisualCollection> children;
    root->get_Children(children.put());
    children->InsertAtTop(webview_visual.get());
    composition_controller_->put_RootVisualTarget(webview_visual2.get());

    webview_controller_->put_IsVisible(true);

    return true;
}

void Webview::EnableSecurityUpdates() {
    if (SUCCEEDED(webview_->CallDevToolsProtocolMethod(L"Security.enable", L"{}",
        nullptr)) &&
        SUCCEEDED(webview_->GetDevToolsProtocolEventReceiver(
            L"Security.securityStateChanged",
            &devtools_protocol_event_receiver_))) {
        devtools_protocol_event_receiver_->add_DevToolsProtocolEventReceived(
            Callback<ICoreWebView2DevToolsProtocolEventReceivedEventHandler>(
                [this](ICoreWebView2 *sender,
                       ICoreWebView2DevToolsProtocolEventReceivedEventArgs *args)
            -> HRESULT {
                    static_cast<void>(sender);
                    if (devtools_protocol_event_callback_) {
                        wil::unique_cotaskmem_string json_args;
                        if (args->get_ParameterObjectAsJson(&json_args) == S_OK) {
                            std::string json = util::Utf8FromUtf16(json_args.get());
                            devtools_protocol_event_callback_(json.c_str());
                        }
                    }

                    return S_OK;
                })
            .Get(),
            &event_registrations_.devtools_protocol_event_token_);
    }
}

void Webview::RegisterEventHandlers() {
    if (!webview_) {
        return;
    }

    webview_->CallDevToolsProtocolMethod(
        L"Network.enable",
        L"{\"maxTotalBufferSize\":52428800,\"maxResourceBufferSize\":10485760,\"enableReportingApi\":false}",
        nullptr);

    webview_->CallDevToolsProtocolMethod(L"Page.enable", L"{}", nullptr);

    webview_->GetDevToolsProtocolEventReceiver(
        L"Network.requestWillBeSent",
        &devtools_network_receiver_
    );

    const auto addDevtools = [this](const wchar_t *event_name) {
        wil::com_ptr<ICoreWebView2DevToolsProtocolEventReceiver> receiver;
        if (SUCCEEDED(webview_->GetDevToolsProtocolEventReceiver(
            event_name, &receiver)) &&
            receiver) {
            receiver->add_DevToolsProtocolEventReceived(
                Callback<ICoreWebView2DevToolsProtocolEventReceivedEventHandler>(
                    [this, event_name](ICoreWebView2 *sender,
                                       ICoreWebView2DevToolsProtocolEventReceivedEventArgs *args)
                -> HRESULT {
                        static_cast<void>(sender);
                        if (set_on_web_request_callback_) {
                            wil::unique_cotaskmem_string json_args;
                            if (SUCCEEDED(args->get_ParameterObjectAsJson(&json_args)) &&
                                json_args) {
                                std::string json = util::Utf8FromUtf16(json_args.get());
                                if (!json.empty() && json.front() == '{') {
                                    json.insert(1, "\"event\":\"" + util::Utf8FromUtf16(event_name) + "\",");
                                    json.insert(1, "\"receiver\":\"DevTools\",");
                                }
                                set_on_web_request_callback_(json);
                            }
                        }
                        return S_OK;
                    })
                .Get(),
                nullptr);
        }
    };

    addDevtools(L"Network.requestWillBeSent");
    addDevtools(L"Network.responseReceived");
    addDevtools(L"Network.responseReceivedExtraInfo");
    addDevtools(L"Network.loadingFinished");
    addDevtools(L"Security.securityStateChanged");
    addDevtools(L"Network.loadingFailed");

    #if defined(__ICoreWebView2_15_INTERFACE_DEFINED__) || defined(ICoreWebView2_15)
    {
        wil::com_ptr<ICoreWebView2_15> wv15;
        if (SUCCEEDED(webview_->QueryInterface(IID_PPV_ARGS(&wv15))) && wv15) {
            wv15->add_ServerCertificateErrorDetected(
                Microsoft::WRL::Callback<ICoreWebView2ServerCertificateErrorDetectedEventHandler>(
                    [this](ICoreWebView2 *sender,
                           ICoreWebView2ServerCertificateErrorDetectedEventArgs *args) -> HRESULT {
                        static_cast<void>(sender);

                        wil::com_ptr<ICoreWebView2Deferral> deferral;
                        args->GetDeferral(&deferral);

                        nlohmann::json j;
                        j["receiver"] = "ServerCertificateErrorDetected";

                        // URL da requisição
                        wil::unique_cotaskmem_string requestUri;
                        if (SUCCEEDED(args->get_RequestUri(&requestUri)) && requestUri) {
                            j["url"] = util::Utf8FromUtf16(requestUri.get());
                        }

                        // Certificado: pelo menos subject/issuer (presentes em versões antigas e novas)
                        wil::com_ptr<ICoreWebView2Certificate> cert;
                        std::wstring issuerName;
                        if (SUCCEEDED(args->get_ServerCertificate(&cert)) && cert) {
                            wil::unique_cotaskmem_string subject;
                            if (SUCCEEDED(cert->get_Subject(&subject)) && subject) {
                                j["certificate"]["subject"] = util::Utf8FromUtf16(subject.get());
                            }
                            wil::unique_cotaskmem_string issuer;
                            if (SUCCEEDED(cert->get_Issuer(&issuer)) && issuer) {
                                issuerName = issuer.get();
                                j["certificate"]["issuer"] = util::Utf8FromUtf16(issuer.get());
                            }
                        }

                        // kind (enum) – só se o SDK expõe o símbolo
                        #ifdef COREWEBVIEW2_SERVER_CERTIFICATE_ERROR_KIND
                        {
                            COREWEBVIEW2_SERVER_CERTIFICATE_ERROR_KIND kind;
                            if (SUCCEEDED(args->get_ErrorKind(&kind))) {
                                j["errorKind"] = static_cast<int>(kind);
                            }
                        }
                        #endif

                        // Emite para o Dart
                        if (set_on_web_request_callback_) {
                            set_on_web_request_callback_(j.dump());
                        }

                        // --- DECISÃO DE POLÍTICA ---
                        // Se o emissor for mitmproxy, permite a navegação
                        bool allowIssuer = false;
                        for (const auto &issuer: issuer_allow_list_) {
                            if (!issuer.empty() && issuerName.find(util::Utf16FromUtf8(issuer).c_str()) !=
                                std::wstring::npos) {
                                allowIssuer = true;
                                break;
                            }
                        }

                        if (allowIssuer) {
                            #ifdef COREWEBVIEW2_SERVER_CERTIFICATE_ERROR_ACTION_ALWAYS_ALLOW
                            args->put_Action(COREWEBVIEW2_SERVER_CERTIFICATE_ERROR_ACTION_ALWAYS_ALLOW);
                            #else
                            args->put_Action((COREWEBVIEW2_SERVER_CERTIFICATE_ERROR_ACTION) 0);
                            #endif
                        } else {
                            #ifdef COREWEBVIEW2_SERVER_CERTIFICATE_ERROR_ACTION_CANCEL
                            args->put_Action(COREWEBVIEW2_SERVER_CERTIFICATE_ERROR_ACTION_CANCEL);
                            #else
                            args->put_Action((COREWEBVIEW2_SERVER_CERTIFICATE_ERROR_ACTION) 1);
                            #endif
                        }

                        if (deferral) deferral->Complete();
                        return S_OK;
                    }
                ).Get(),
                nullptr);
        }
    }
    #endif


    // === Proxy/Server Basic Authentication (WebView2_10+) ===
    #if defined(__ICoreWebView2_10_INTERFACE_DEFINED__) || defined(ICoreWebView2_10)
    {
        wil::com_ptr<ICoreWebView2_10> wv10;
        if (SUCCEEDED(webview_->QueryInterface(IID_PPV_ARGS(&wv10))) && wv10) {
            EventRegistrationToken basic_auth_token{};
            wv10->add_BasicAuthenticationRequested(
                Microsoft::WRL::Callback<ICoreWebView2BasicAuthenticationRequestedEventHandler>(
                    [this](ICoreWebView2 * /*sender*/,
                           ICoreWebView2BasicAuthenticationRequestedEventArgs* args) -> HRESULT {
                        wil::com_ptr<ICoreWebView2Deferral> deferral;
                        args->GetDeferral(&deferral);

                        // Coleta infos da challenge
                        wil::unique_cotaskmem_string wuri, wchallenge;
                        std::string uri, challenge;
                        if (SUCCEEDED(args->get_Uri(&wuri)) && wuri) {
                            uri = util::Utf8FromUtf16(wuri.get());
                        }
                        if (SUCCEEDED(args->get_Challenge(&wchallenge)) && wchallenge) {
                            challenge = util::Utf8FromUtf16(wchallenge.get());
                        }

                        auto has_nonempty = [](const std::optional<std::string>& s) -> bool {
                            return s.has_value() && !s->empty();
                        };

                        const bool have_proxy_target = has_nonempty(proxy_auth_url_);
                        const bool have_credentials  = has_nonempty(proxy_username_) && has_nonempty(proxy_password_);

                        bool should_handle = false;
                        if (have_proxy_target && have_credentials) {
                            // Só responde quando a URL do evento "bate" com a URL configurada do proxy
                            if (!uri.empty() && uri.find(*proxy_auth_url_) != std::string::npos) {
                                should_handle = true;
                            }
                        }

                        // Se você já tem membros: proxy_username_, proxy_password_ e proxy_auth_url_
                        // vamos responder automaticamente apenas quando a URI do desafio for do seu proxy.
                        bool handled = false;
                        if (should_handle) {
                            wil::com_ptr<ICoreWebView2BasicAuthenticationResponse> resp;
                            if (SUCCEEDED(args->get_Response(&resp)) && resp) {
                                // util::Utf16FromUtf8 espera string/string_view; extraia do optional:
                                const std::wstring wUser = util::Utf16FromUtf8(proxy_username_.value());
                                const std::wstring wPass = util::Utf16FromUtf8(proxy_password_.value());
                                resp->put_UserName(wUser.c_str());
                                resp->put_Password(wPass.c_str());
                                args->put_Cancel(FALSE);
                                handled = true;
                            }
                        }

                        if (set_on_web_request_callback_) {
                            nlohmann::json j;
                            j["receiver"]  = "BasicAuthenticationRequested";
                            j["event"]     = "proxy-auth";
                            j["url"]       = uri;
                            j["challenge"] = challenge;
                            j["handled"]   = handled;
                            set_on_web_request_callback_(j.dump());
                        }

                        if (deferral) deferral->Complete();
                        return S_OK;
                    }
                ).Get(),
                &basic_auth_token
            );
        }
    }
    #endif


    webview_->AddWebResourceRequestedFilter(L"*", COREWEBVIEW2_WEB_RESOURCE_CONTEXT_ALL);

    webview_->add_WebResourceRequested(
        Microsoft::WRL::Callback<ICoreWebView2WebResourceRequestedEventHandler>(
            [this](ICoreWebView2 *sender, ICoreWebView2WebResourceRequestedEventArgs *args) -> HRESULT {
                wil::com_ptr<ICoreWebView2WebResourceRequest> request;
                if (SUCCEEDED(args->get_Request(&request))) {
                    wil::unique_cotaskmem_string uri;
                    wil::unique_cotaskmem_string method;

                    if (SUCCEEDED(request->get_Uri(&uri)) && SUCCEEDED(request->get_Method(&method))) {
                        // Monta JSON com dados do request
                        std::wstring wsUri(uri.get());
                        std::wstring wsMethod(method.get());
                        std::string utf8Uri = util::Utf8FromUtf16(wsUri);
                        std::string utf8Method = util::Utf8FromUtf16(wsMethod);

                        nlohmann::json requestJson;
                        requestJson["receiver"] = "WebResourceRequested";
                        requestJson["url"] = utf8Uri;
                        requestJson["method"] = utf8Method;

                        // Cabeçalhos
                        wil::com_ptr<ICoreWebView2HttpRequestHeaders> headers;
                        if (SUCCEEDED(request->get_Headers(&headers))) {
                            wil::unique_cotaskmem_string headerName;
                            wil::unique_cotaskmem_string headerValue;
                            wil::com_ptr<ICoreWebView2HttpHeadersCollectionIterator> iterator;
                            headers->GetIterator(&iterator);

                            while (TRUE) {
                                BOOL hasCurrent = FALSE;
                                iterator->get_HasCurrentHeader(&hasCurrent);
                                if (!hasCurrent) break;
                                iterator->GetCurrentHeader(&headerName, &headerValue);
                                requestJson["headers"][util::Utf8FromUtf16(headerName.get())] =
                                        util::Utf8FromUtf16(headerValue.get());
                                BOOL hasNext = FALSE;
                                iterator->MoveNext(&hasNext);
                            }
                        }

                        // Emite para Flutter
                        if (set_on_web_request_callback_) {
                            set_on_web_request_callback_(requestJson.dump());
                        }
                    }
                }
                return S_OK;
            })
        .Get(),
        nullptr);

    webview_->add_ContentLoading(
        Callback<ICoreWebView2ContentLoadingEventHandler>(
            [this](ICoreWebView2 *sender, IUnknown *args) -> HRESULT {
                if (loading_state_changed_callback_) {
                    loading_state_changed_callback_(WebviewLoadingState::Loading);
                }

                return S_OK;
            })
        .Get(),
        &event_registrations_.content_loading_token_);

    webview_->add_NavigationCompleted(
        Callback<ICoreWebView2NavigationCompletedEventHandler>(
            [this](ICoreWebView2 *sender,
                   ICoreWebView2NavigationCompletedEventArgs *args) -> HRESULT {
                BOOL is_success;
                args->get_IsSuccess(&is_success);
                if (!is_success && on_load_error_callback_) {
                    COREWEBVIEW2_WEB_ERROR_STATUS web_error_status;
                    args->get_WebErrorStatus(&web_error_status);
                    on_load_error_callback_(web_error_status);
                }

                if (loading_state_changed_callback_) {
                    loading_state_changed_callback_(
                        WebviewLoadingState::NavigationCompleted);
                }

                return S_OK;
            })
        .Get(),
        &event_registrations_.navigation_completed_token_);

    webview_->add_HistoryChanged(
        Callback<ICoreWebView2HistoryChangedEventHandler>(
            [this](ICoreWebView2 *sender, IUnknown *args) -> HRESULT {
                if (history_changed_callback_) {
                    BOOL can_go_back;
                    BOOL can_go_forward;
                    sender->get_CanGoBack(&can_go_back);
                    sender->get_CanGoForward(&can_go_forward);
                    history_changed_callback_({can_go_back, can_go_forward});
                }

                return S_OK;
            })
        .Get(),
        &event_registrations_.history_changed_token_);

    webview_->add_SourceChanged(
        Callback<ICoreWebView2SourceChangedEventHandler>(
            [this](ICoreWebView2 *sender, IUnknown *args) -> HRESULT {
                LPWSTR wurl;
                if (url_changed_callback_ && webview_->get_Source(&wurl) == S_OK) {
                    std::string url = util::Utf8FromUtf16(wurl);
                    url_changed_callback_(url);
                }

                return S_OK;
            })
        .Get(),
        &event_registrations_.source_changed_token_);

    webview_->add_DocumentTitleChanged(
        Callback<ICoreWebView2DocumentTitleChangedEventHandler>(
            [this](ICoreWebView2 *sender, IUnknown *args) -> HRESULT {
                LPWSTR wtitle;
                if (document_title_changed_callback_ &&
                    webview_->get_DocumentTitle(&wtitle) == S_OK) {
                    std::string title = util::Utf8FromUtf16(wtitle);
                    document_title_changed_callback_(title);
                }

                return S_OK;
            })
        .Get(),
        &event_registrations_.document_title_changed_token_);

    composition_controller_->add_CursorChanged(
        Callback<ICoreWebView2CursorChangedEventHandler>(
            [this](ICoreWebView2CompositionController *sender,
                   IUnknown *args) -> HRESULT {
                HCURSOR cursor;
                if (cursor_changed_callback_ &&
                    sender->get_Cursor(&cursor) == S_OK) {
                    cursor_changed_callback_(cursor);
                }
                return S_OK;
            })
        .Get(),
        &event_registrations_.cursor_changed_token_);

    webview_controller_->add_GotFocus(
        Callback<ICoreWebView2FocusChangedEventHandler>(
            [this](ICoreWebView2Controller *sender, IUnknown *args) -> HRESULT {
                if (focus_changed_callback_) {
                    focus_changed_callback_(true);
                }
                return S_OK;
            })
        .Get(),
        &event_registrations_.got_focus_token_);

    webview_controller_->add_LostFocus(
        Callback<ICoreWebView2FocusChangedEventHandler>(
            [this](ICoreWebView2Controller *sender, IUnknown *args) -> HRESULT {
                if (focus_changed_callback_) {
                    focus_changed_callback_(false);
                }
                return S_OK;
            })
        .Get(),
        &event_registrations_.lost_focus_token_);

    webview_->add_WebMessageReceived(
        Callback<ICoreWebView2WebMessageReceivedEventHandler>(
            [this](ICoreWebView2 *sender,
                   ICoreWebView2WebMessageReceivedEventArgs *args) -> HRESULT {
                wil::unique_cotaskmem_string wmessage;
                if (web_message_received_callback_ &&
                    args->get_WebMessageAsJson(&wmessage) == S_OK) {
                    const std::string message = util::Utf8FromUtf16(wmessage.get());
                    web_message_received_callback_(message);
                }

                return S_OK;
            })
        .Get(),
        &event_registrations_.web_message_received_token_);

    webview_->add_PermissionRequested(
        Callback<ICoreWebView2PermissionRequestedEventHandler>(
            [this](ICoreWebView2 *sender,
                   ICoreWebView2PermissionRequestedEventArgs *args) -> HRESULT {
                if (!permission_requested_callback_) {
                    return S_OK;
                }

                wil::unique_cotaskmem_string wuri;
                COREWEBVIEW2_PERMISSION_KIND kind =
                        COREWEBVIEW2_PERMISSION_KIND_UNKNOWN_PERMISSION;
                BOOL is_user_initiated = false;

                if (args->get_Uri(&wuri) == S_OK &&
                    args->get_PermissionKind(&kind) == S_OK &&
                    args->get_IsUserInitiated(&is_user_initiated) == S_OK) {
                    wil::com_ptr<ICoreWebView2Deferral> deferral;
                    args->GetDeferral(deferral.put());

                    const std::string uri = util::Utf8FromUtf16(wuri.get());
                    permission_requested_callback_(
                        uri, CW2PermissionKindToPermissionKind(kind),
                        is_user_initiated == TRUE,
                        [deferral = std::move(deferral),
                            args = std::move(args)](WebviewPermissionState state) {
                            args->put_State(
                                WebViewPermissionStateToCW2PermissionState(state));
                            deferral->Complete();
                        });
                }

                return S_OK;
            })
        .Get(),
        &event_registrations_.permission_requested_token_);

    webview_->add_NewWindowRequested(
        Callback<ICoreWebView2NewWindowRequestedEventHandler>(
            [this](ICoreWebView2 *sender, ICoreWebView2NewWindowRequestedEventArgs *args) -> HRESULT {
                switch (popup_window_policy_) {
                    case WebviewPopupWindowPolicy::Deny:
                        args->put_Handled(TRUE);
                        if (popup_window_requested_callback_) {
                            popup_window_requested_callback_(TRUE);
                        }
                        break;
                    case WebviewPopupWindowPolicy::ShowInSameWindow:
                        wil::unique_cotaskmem_string popup_url;
                        args->get_Uri(&popup_url);
                        args->put_Handled(TRUE);

                        // Navigate to the popup URL in the same window.
                        webview_->Navigate(popup_url.get());

                        if (popup_window_requested_callback_) {
                            popup_window_requested_callback_(TRUE);
                        }
                        break;
                }

                return S_OK;
            })
        .Get(),
        &event_registrations_.new_windows_requested_token_);

    webview_->add_ContainsFullScreenElementChanged(
        Callback<ICoreWebView2ContainsFullScreenElementChangedEventHandler>(
            [this](ICoreWebView2 *sender, IUnknown *args) -> HRESULT {
                BOOL flag = FALSE;
                if (contains_fullscreen_element_changed_callback_ &&
                    SUCCEEDED(sender->get_ContainsFullScreenElement(&flag))) {
                    contains_fullscreen_element_changed_callback_(flag);
                }
                return S_OK;
            })
        .Get(),
        &event_registrations_.contains_fullscreen_element_changed_token_);

    webview4_ = webview_.try_query<ICoreWebView2_4>();
    if (webview4_) {
        webview4_->add_DownloadStarting(
            Callback<ICoreWebView2DownloadStartingEventHandler>(
                [this](
            ICoreWebView2 *sender,
            ICoreWebView2DownloadStartingEventArgs *args) -> HRESULT {
                    Log("Download starting event received.");
                    // Show alert dialog for download
                    ExecuteScript(
                        "var alertBox = document.createElement('div');"
                        "alertBox.textContent = 'Download iniciando, por favor aguarde a conclusão';"
                        "alertBox.style.position = 'fixed';"
                        "alertBox.style.top = '20px';"
                        "alertBox.style.left = '50%';"
                        "alertBox.style.transform = 'translateX(-50%)';"
                        "alertBox.style.backgroundColor = '#2a38c9';"
                        "alertBox.style.color = 'white';"
                        "alertBox.style.padding = '15px';"
                        "alertBox.style.borderRadius = '5px';"
                        "alertBox.style.zIndex = '1000';"
                        "document.body.appendChild(alertBox);"
                        "setTimeout(function() { alertBox.style.display = 'none'; document.body.removeChild(alertBox); }, 5000);",
                        [](bool success, const std::string &result) {
                        });

                    // Use default dialog to handle download. But when download completes, handle callback with the result file path.
                    wil::com_ptr<ICoreWebView2DownloadOperation> download;

                    if (SUCCEEDED(args->get_DownloadOperation(&download))) {
                        download->add_StateChanged(
                            Callback<ICoreWebView2StateChangedEventHandler>(
                                [this](ICoreWebView2DownloadOperation *download,
                                       IUnknown *args) -> HRESULT {
                                    COREWEBVIEW2_DOWNLOAD_STATE downloadState;
                                    if (SUCCEEDED(download->get_State(&downloadState))) {
                                        switch (downloadState) {
                                            case COREWEBVIEW2_DOWNLOAD_STATE_IN_PROGRESS:
                                                break;
                                            case COREWEBVIEW2_DOWNLOAD_STATE_INTERRUPTED:
                                                ExecuteScript(
                                                    "var alertBox = document.createElement('div');"
                                                    "alertBox.textContent = 'Download interrompido, erro de rede';"
                                                    "alertBox.style.position = 'fixed';"
                                                    "alertBox.style.top = '20px';"
                                                    "alertBox.style.left = '50%';"
                                                    "alertBox.style.transform = 'translateX(-50%)';"
                                                    "alertBox.style.backgroundColor = '#2a38c9';"
                                                    "alertBox.style.color = 'white';"
                                                    "alertBox.style.padding = '15px';"
                                                    "alertBox.style.borderRadius = '5px';"
                                                    "alertBox.style.zIndex = '1000';"
                                                    "document.body.appendChild(alertBox);"
                                                    "setTimeout(function() { alertBox.style.display = 'none'; document.body.removeChild(alertBox); }, 5000);",
                                                    [](bool success, const std::string &result) {
                                                    });
                                                break;
                                            case COREWEBVIEW2_DOWNLOAD_STATE_COMPLETED:
                                                wil::unique_cotaskmem_string wpath;
                                                if (download_completed_callback_ && SUCCEEDED(
                                                        download->get_ResultFilePath(&wpath))) {
                                                    const std::string path = util::Utf8FromUtf16(wpath.get());
                                                    download_completed_callback_(path);
                                                }
                                                break;
                                        }
                                    }
                                    return S_OK;
                                })
                            .Get(),
                            &event_registrations_.download_state_changed_token_);
                    }
                    return S_OK;
                })
            .Get(),
            &event_registrations_.download_starting_token_);
    }
}

void Webview::SetSurfaceSize(size_t width, size_t height, float scale_factor) {
    if (!IsValid()) {
        return;
    }

    if (surface_ && width > 0 && height > 0) {
        scale_factor_ = scale_factor;
        auto scaled_width = width * scale_factor;
        auto scaled_height = height * scale_factor;

        RECT bounds;
        bounds.left = 0;
        bounds.top = 0;
        bounds.right = static_cast<LONG>(scaled_width);
        bounds.bottom = static_cast<LONG>(scaled_height);

        surface_->put_Size({scaled_width, scaled_height});
        webview_controller_->put_RasterizationScale(scale_factor);
        if (webview_controller_->put_Bounds(bounds) != S_OK) {
            Log("Setting webview bounds failed.");
            std::cerr << "Setting webview bounds failed." << std::endl;
        }

        if (surface_size_changed_callback_) {
            surface_size_changed_callback_(width, height);
        }
    }
}

bool Webview::OpenDevTools() {
    if (!IsValid()) {
        return false;
    }
    webview_->OpenDevToolsWindow();
    return true;
}

bool Webview::BackFromPopup() {
    if (!IsValid()) {
        return false;
    }
    return webview_controller_->MoveFocus(COREWEBVIEW2_MOVE_FOCUS_REASON_NEXT) == S_OK;
}

bool Webview::ClearCookies() {
    if (!IsValid()) {
        return false;
    }
    return webview_->CallDevToolsProtocolMethod(L"Network.clearBrowserCookies",
                                                L"{}", nullptr) == S_OK;
}

bool Webview::ClearCache() {
    if (!IsValid()) {
        return false;
    }
    return webview_->CallDevToolsProtocolMethod(L"Network.clearBrowserCache",
                                                L"{}", nullptr) == S_OK;
}

bool Webview::SetCacheDisabled(bool disabled) {
    if (!IsValid()) {
        return false;
    }
    std::string json = std::string("{\"disableCache\":") + (disabled ? "true" : "false") + "}";
    return webview_->CallDevToolsProtocolMethod(L"Network.setCacheDisabled",
                                                util::Utf16FromUtf8(json).c_str(),
                                                nullptr) == S_OK;
}

void Webview::SetPopupWindowPolicy(WebviewPopupWindowPolicy policy) {
    popup_window_policy_ = policy;
}

bool Webview::SetUserAgent(const std::string &user_agent) {
    if (settings2_) {
        return settings2_->put_UserAgent(util::Utf16FromUtf8(user_agent).c_str()) ==
               S_OK;
    }
    return false;
}

bool Webview::SetAreDevToolsEnabled(bool areDevToolsEnabled) {
    if (settings_) {
        return settings_->put_AreDevToolsEnabled(areDevToolsEnabled) ==
               S_OK;
    }
    return false;
}

bool Webview::SetBackgroundColor(int32_t color) {
    if (!IsValid()) {
        return false;
    }

    COREWEBVIEW2_COLOR webview_color;
    ConvertColor(webview_color, color);

    // Semi-transparent backgrounds are not supported.
    // Valid alpha values are 0 or 255.
    if (webview_color.A > 0) {
        webview_color.A = 0xFF;
    }

    return webview_controller_->put_DefaultBackgroundColor(webview_color) == S_OK;
}

bool Webview::SetZoomFactor(double factor) {
    if (!IsValid()) {
        return false;
    }
    return webview_controller_->put_ZoomFactor(factor) == S_OK;
}

void Webview::SetCursorPos(double x, double y) {
    if (!IsValid()) {
        return;
    }

    POINT point;
    point.x = static_cast<LONG>(x * scale_factor_);
    point.y = static_cast<LONG>(y * scale_factor_);
    last_cursor_pos_ = point;

    // https://docs.microsoft.com/en-us/microsoft-edge/webview2/reference/win32/icorewebview2?view=webview2-1.0.774.44
    composition_controller_->SendMouseInput(
        COREWEBVIEW2_MOUSE_EVENT_KIND::COREWEBVIEW2_MOUSE_EVENT_KIND_MOVE,
        virtual_keys_.state(), 0, point);
}

void Webview::SetPointerUpdate(int32_t pointer,
                               WebviewPointerEventKind eventKind, double x,
                               double y, double size, double pressure) {
    if (!IsValid()) {
        return;
    }

    COREWEBVIEW2_POINTER_EVENT_KIND event =
            COREWEBVIEW2_POINTER_EVENT_KIND_UPDATE;
    UINT32 pointerFlags = POINTER_FLAG_NONE;
    switch (eventKind) {
        case WebviewPointerEventKind::Activate:
            event = COREWEBVIEW2_POINTER_EVENT_KIND_ACTIVATE;
            break;
        case WebviewPointerEventKind::Down:
            event = COREWEBVIEW2_POINTER_EVENT_KIND_DOWN;
            pointerFlags =
                    POINTER_FLAG_DOWN | POINTER_FLAG_INRANGE | POINTER_FLAG_INCONTACT;
            break;
        case WebviewPointerEventKind::Enter:
            event = COREWEBVIEW2_POINTER_EVENT_KIND_ENTER;
            break;
        case WebviewPointerEventKind::Leave:
            event = COREWEBVIEW2_POINTER_EVENT_KIND_LEAVE;
            break;
        case WebviewPointerEventKind::Up:
            event = COREWEBVIEW2_POINTER_EVENT_KIND_UP;
            pointerFlags = POINTER_FLAG_UP;
            break;
        case WebviewPointerEventKind::Update:
            event = COREWEBVIEW2_POINTER_EVENT_KIND_UPDATE;
            pointerFlags =
                    POINTER_FLAG_UPDATE | POINTER_FLAG_INRANGE | POINTER_FLAG_INCONTACT;
            break;
    }

    POINT point;
    point.x = static_cast<LONG>(x * scale_factor_);
    point.y = static_cast<LONG>(y * scale_factor_);

    RECT rect;
    rect.left = point.x - 2;
    rect.right = point.x + 2;
    rect.top = point.y - 2;
    rect.bottom = point.y + 2;

    host_->CreateWebViewPointerInfo(
        [this, pointer, event, pointerFlags, point, rect, pressure](
    wil::com_ptr<ICoreWebView2PointerInfo> pointerInfo,
    std::unique_ptr<WebviewCreationError> error) {
            if (pointerInfo) {
                ICoreWebView2PointerInfo *pInfo = pointerInfo.get();
                pInfo->put_PointerId(pointer);
                pInfo->put_PointerKind(PT_TOUCH);
                pInfo->put_PointerFlags(pointerFlags);
                pInfo->put_TouchFlags(TOUCH_FLAG_NONE);
                pInfo->put_TouchMask(TOUCH_MASK_CONTACTAREA | TOUCH_MASK_PRESSURE);
                pInfo->put_TouchPressure(
                    std::clamp((UINT32) (pressure == 0.0 ? 1024 : 1024 * pressure),
                               (UINT32) 0, (UINT32) 1024));
                pInfo->put_PixelLocationRaw(point);
                pInfo->put_TouchContactRaw(rect);
                composition_controller_->SendPointerInput(event, pInfo);
            }
        });
}

void Webview::SetPointerButtonState(WebviewPointerButton button, bool is_down) {
    if (!IsValid()) {
        return;
    }

    COREWEBVIEW2_MOUSE_EVENT_KIND kind;
    switch (button) {
        case WebviewPointerButton::Primary:
            virtual_keys_.set_isLeftButtonDown(is_down);
            kind = is_down
                       ? COREWEBVIEW2_MOUSE_EVENT_KIND_LEFT_BUTTON_DOWN
                       : COREWEBVIEW2_MOUSE_EVENT_KIND_LEFT_BUTTON_UP;
            break;
        case WebviewPointerButton::Secondary:
            virtual_keys_.set_isRightButtonDown(is_down);
            kind = is_down
                       ? COREWEBVIEW2_MOUSE_EVENT_KIND_RIGHT_BUTTON_DOWN
                       : COREWEBVIEW2_MOUSE_EVENT_KIND_RIGHT_BUTTON_UP;
            break;
        case WebviewPointerButton::Tertiary:
            virtual_keys_.set_isMiddleButtonDown(is_down);
            kind = is_down
                       ? COREWEBVIEW2_MOUSE_EVENT_KIND_MIDDLE_BUTTON_DOWN
                       : COREWEBVIEW2_MOUSE_EVENT_KIND_MIDDLE_BUTTON_UP;
            break;
        default:
            kind = static_cast<COREWEBVIEW2_MOUSE_EVENT_KIND>(0);
    }

    composition_controller_->SendMouseInput(kind, virtual_keys_.state(), 0,
                                            last_cursor_pos_);
}

void Webview::SendScroll(double delta, bool horizontal) {
    // delta * 6 gives me a multiple of WHEEL_DELTA (120)
    constexpr auto kScrollMultiplier = 6;

    auto offset = static_cast<short>(delta * kScrollMultiplier);

    POINT point;
    point.x = 0;
    point.y = 0;

    if (horizontal) {
        composition_controller_->SendMouseInput(
            COREWEBVIEW2_MOUSE_EVENT_KIND_HORIZONTAL_WHEEL, virtual_keys_.state(),
            offset, point);
    } else {
        composition_controller_->SendMouseInput(COREWEBVIEW2_MOUSE_EVENT_KIND_WHEEL,
                                                virtual_keys_.state(), offset,
                                                point);
    }
}

void Webview::SetScrollDelta(double delta_x, double delta_y) {
    if (!IsValid()) {
        return;
    }

    if (delta_x != 0.0) {
        SendScroll(delta_x, true);
    }
    if (delta_y != 0.0) {
        SendScroll(delta_y, false);
    }
}

void Webview::LoadUrl(const std::string &url) {
    if (IsValid()) {
        webview_->Navigate(util::Utf16FromUtf8(url).c_str());
    }
}

void Webview::LoadStringContent(const std::string &content) {
    if (IsValid()) {
        webview_->NavigateToString(util::Utf16FromUtf8(content).c_str());
    }
}

bool Webview::Stop() {
    if (!IsValid()) {
        return false;
    }
    return SUCCEEDED(webview_->CallDevToolsProtocolMethod(L"Page.stopLoading",
        L"{}", nullptr));
}

bool Webview::Reload() {
    if (!IsValid()) {
        return false;
    }
    return SUCCEEDED(webview_->Reload());
}

bool Webview::GoBack() {
    if (!IsValid()) {
        return false;
    }
    return SUCCEEDED(webview_->GoBack());
}

bool Webview::GoForward() {
    if (!IsValid()) {
        return false;
    }
    return SUCCEEDED(webview_->GoForward());
}

void Webview::AddScriptToExecuteOnDocumentCreated(
    const std::string &script,
    AddScriptToExecuteOnDocumentCreatedCallback callback) {
    if (IsValid()) {
        if (SUCCEEDED(webview_->AddScriptToExecuteOnDocumentCreated(
            util::Utf16FromUtf8(script).c_str(),
            Callback<ICoreWebView2AddScriptToExecuteOnDocumentCreatedCompletedHandler>(
                [callback](HRESULT result, LPCWSTR wsid) -> HRESULT {
                std::string sid = util::Utf8FromUtf16(wsid);
                callback(SUCCEEDED(result), sid);
                return S_OK;
                })
            .Get()))) {
            return;
        }
    }

    callback(false, std::string());
}

void Webview::RemoveScriptToExecuteOnDocumentCreated(
    const std::string &script_id) {
    if (IsValid()) {
        webview_->RemoveScriptToExecuteOnDocumentCreated(
            util::Utf16FromUtf8(script_id).c_str());
    }
}

void Webview::ExecuteScript(const std::string &script,
                            ScriptExecutedCallback callback) {
    if (IsValid()) {
        if (SUCCEEDED(webview_->ExecuteScript(
            util::Utf16FromUtf8(script).c_str(),
            Callback<ICoreWebView2ExecuteScriptCompletedHandler>(
                [callback](HRESULT result, LPCWSTR json_result_object) {
                callback(SUCCEEDED(result),
                    util::Utf8FromUtf16(json_result_object));
                return S_OK;
                })
            .Get()))) {
            return;
        }
    }

    callback(false, std::string());
}

bool Webview::PostWebMessage(const std::string &json) {
    if (!IsValid()) {
        return false;
    }
    return webview_->PostWebMessageAsJson(util::Utf16FromUtf8(json).c_str()) ==
           S_OK;
}

bool Webview::Suspend() {
    if (!IsValid()) {
        return false;
    }

    wil::com_ptr<ICoreWebView2_3> webview;
    webview = webview_.query<ICoreWebView2_3>();
    if (!webview) {
        return false;
    }

    webview_controller_->put_IsVisible(false);
    return webview->TrySuspend(
               Callback<ICoreWebView2TrySuspendCompletedHandler>(
                   [](HRESULT error_code, BOOL is_successful) -> HRESULT {
                       return S_OK;
                   })
               .Get()) == S_OK;
}

bool Webview::Resume() {
    if (!IsValid()) {
        return false;
    }

    wil::com_ptr<ICoreWebView2_3> webview;
    webview = webview_.query<ICoreWebView2_3>();
    if (!webview) {
        return false;
    }
    return webview->Resume() == S_OK &&
           webview_controller_->put_IsVisible(true) == S_OK;
}

bool Webview::SetVirtualHostNameMapping(
    const std::string &hostName, const std::string &path,
    WebviewHostResourceAccessKind accessKind) {
    if (!IsValid()) {
        return false;
    }

    wil::com_ptr<ICoreWebView2_3> webview;
    webview = webview_.query<ICoreWebView2_3>();
    if (!webview) {
        return false;
    }

    COREWEBVIEW2_HOST_RESOURCE_ACCESS_KIND accessKindIntValue =
            COREWEBVIEW2_HOST_RESOURCE_ACCESS_KIND_DENY;
    switch (accessKind) {
        case WebviewHostResourceAccessKind::Allow:
            accessKindIntValue = COREWEBVIEW2_HOST_RESOURCE_ACCESS_KIND_ALLOW;
            break;
        case WebviewHostResourceAccessKind::DenyCors:
            accessKindIntValue = COREWEBVIEW2_HOST_RESOURCE_ACCESS_KIND_DENY_CORS;
            break;
        case WebviewHostResourceAccessKind::Deny:
            accessKindIntValue = COREWEBVIEW2_HOST_RESOURCE_ACCESS_KIND_DENY;
            break;
    }

    return webview->SetVirtualHostNameToFolderMapping(
        util::Utf16FromUtf8(hostName).c_str(), util::Utf16FromUtf8(path).c_str(),
        accessKindIntValue);
}

bool Webview::ClearVirtualHostNameMapping(const std::string &hostName) {
    if (!IsValid()) {
        return false;
    }

    wil::com_ptr<ICoreWebView2_3> webview;
    webview = webview_.query<ICoreWebView2_3>();
    if (!webview) {
        return false;
    }

    return webview->ClearVirtualHostNameToFolderMapping(
        util::Utf16FromUtf8(hostName).c_str());
}

void Webview::Close() {
    if (IsValid()) {
        webview_controller_->Close();
    }
}
