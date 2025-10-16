#include "webview_host.h"

#include <wrl.h>
#include <cstdio>
#include <future>
#include <iostream>
#include <utility>

#include "util/rohelper.h"

using namespace Microsoft::WRL;

// static
std::unique_ptr<WebviewHost> WebviewHost::Create(
    WebviewPlatform* platform, std::optional<std::wstring> user_data_directory,
    std::optional<std::wstring> browser_exe_path,
    std::optional<std::string> arguments,
    std::optional<std::vector<std::string>> issuer_allow_list,
    std::optional<std::string> proxy_username,
    std::optional<std::string> proxy_password,
    std::optional<std::string> proxy_auth_url
    ) {
    wil::com_ptr<CoreWebView2EnvironmentOptions> opts = Microsoft::WRL::Make<CoreWebView2EnvironmentOptions>();

    // Ativa renderização Skia + otimizações
    std::wstring defaultArgs = L"--enable-features=UseSkiaRenderer --disable-features=CalculateNativeWinOcclusion";

    // Se já veio argumento externo, concatena
    if (arguments.has_value()) {
        std::wstring warguments(arguments.value().begin(), arguments.value().end());
        defaultArgs += L" ";
        defaultArgs += warguments;
    }

  // Aqui você pode condicionar fallback CPU se necessário
  // Exemplo: se detectar driver ruim -> defaultArgs += L" --disable-gpu";

  opts->put_AdditionalBrowserArguments(defaultArgs.c_str());

  std::promise<HRESULT> result_promise;
  wil::com_ptr<ICoreWebView2Environment> env;
  auto result = CreateCoreWebView2EnvironmentWithOptions(
      browser_exe_path.has_value() ? browser_exe_path->c_str() : nullptr,
      user_data_directory.has_value() ? user_data_directory->c_str() : nullptr,
      opts.get(),
      Callback<ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler>(
          [&promise = result_promise, &ptr = env](
              HRESULT r, ICoreWebView2Environment* env) -> HRESULT {
            promise.set_value(r);
            ptr.swap(env);
            return S_OK;
          })
          .Get());

    printf("CreateCoreWebView2EnvironmentWithOptions called with args: %ls\n", defaultArgs.c_str());
    fflush(stdout);
    printf("CreateCoreWebView2EnvironmentWithOptions called with issuers: %zu\n", issuer_allow_list.has_value() ? issuer_allow_list->size() : 0);
    fflush(stdout);

  if (SUCCEEDED(result)) {
    result = result_promise.get_future().get();
    if ((SUCCEEDED(result) || result == RPC_E_CHANGED_MODE) && env) {
      auto webview_env3 = env.try_query<ICoreWebView2Environment3>();
      if (webview_env3) {
        return std::unique_ptr<WebviewHost>(
            new WebviewHost(platform, std::move(webview_env3), std::move(issuer_allow_list), std::move(proxy_username), std::move(proxy_password), std::move(proxy_auth_url)));
      }
    }
  }

  return {};
}

WebviewHost::WebviewHost(WebviewPlatform* platform,
                         wil::com_ptr<ICoreWebView2Environment3> webview_env, std::optional<std::vector<std::string>> issuer_allow_list, std::optional<std::string> proxy_username, std::optional<std::string> proxy_password, std::optional<std::string> proxy_auth_url)
    : webview_env_(std::move(webview_env)), issuer_allow_list_(std::move(issuer_allow_list)), proxy_username_(std::move(proxy_username)), proxy_password_(std::move(proxy_password)), proxy_auth_url_(std::move(proxy_auth_url)) {
  compositor_ = platform->graphics_context()->CreateCompositor();
}

void WebviewHost::CreateWebview(HWND hwnd, bool offscreen_only,
                                bool owns_window,
                                WebviewCreationCallback callback) {
  CreateWebViewCompositionController(
      hwnd, [=, self = this](
                wil::com_ptr<ICoreWebView2CompositionController> controller,
                std::unique_ptr<WebviewCreationError> error) {
        if (controller) {
          std::unique_ptr<Webview> webview(new Webview(
              std::move(controller), self, hwnd, owns_window, offscreen_only, issuer_allow_list_.value_or(std::vector<std::string>{}), proxy_username_, proxy_password_, proxy_auth_url_));
          callback(std::move(webview), nullptr);
        } else {
          callback(nullptr, std::move(error));
        }
      });
}

void WebviewHost::CreateWebViewPointerInfo(PointerInfoCreationCallback callback) {

  ICoreWebView2PointerInfo *pointer;
  auto hr = webview_env_->CreateCoreWebView2PointerInfo(&pointer);

  if (FAILED(hr)) {
    callback(nullptr, WebviewCreationError::create(hr, "CreateWebViewPointerInfo failed."));
  } else if (SUCCEEDED(hr)) {
    callback(std::move(wil::com_ptr<ICoreWebView2PointerInfo>(pointer)), nullptr);
  }
}

void WebviewHost::CreateWebViewCompositionController(
    HWND hwnd, CompositionControllerCreationCallback callback) {
  auto hr = webview_env_->CreateCoreWebView2CompositionController(
      hwnd,
      Callback<
          ICoreWebView2CreateCoreWebView2CompositionControllerCompletedHandler>(
          [callback](HRESULT hr,
                     ICoreWebView2CompositionController* compositionController)
              -> HRESULT {
            if (SUCCEEDED(hr)) {
              callback(
                  std::move(wil::com_ptr<ICoreWebView2CompositionController>(
                      compositionController)),
                  nullptr);
            } else {
              callback(nullptr, WebviewCreationError::create(
                                    hr,
                                    "CreateCoreWebView2CompositionController "
                                    "completion handler failed."));
            }

            return S_OK;
          })
          .Get());

  if (FAILED(hr)) {
    callback(nullptr,
             WebviewCreationError::create(
                 hr, "CreateCoreWebView2CompositionController failed."));
  }
}
