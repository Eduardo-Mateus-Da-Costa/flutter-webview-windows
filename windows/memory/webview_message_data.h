#pragma once

#include <string>
#include <optional>
#include <stdexcept>

#include <nlohmann/json.hpp>

// enum de message_data.dart
enum class WebviewReceiveMessageType {
  log,
  urlChanged,
  onLoadError,
  loadingStateChanged,
  historyChanged,
  securityStateChanged,
  titleChanged,
  cursorChanged,
  webMessageReceived,
  containsFullScreenElementChanged,
  downloadCompleted,
  popupRequest,
  webRequest,
  permissionRequested,
  scriptToExecuteOnDocumentCreated,
  scriptExecutionResult,
  httpRequest,
  texture,
  onFocusChanged,
};

enum class WebviewSendMessageType {
  loadUrl,
  loadStringContent,
  backFromPopup,
  reload,
  stop,
  goBack,
  goForward,
  addScriptToExecuteOnDocumentCreated,
  removeScriptToExecuteOnDocumentCreated,
  executeScript,
  postWebMessage,
  setUserAgent,
  setAreDevToolsEnabled,
  clearCookies,
  clearCache,
  setCacheDisabled,
  openDevTools,
  setBackgroundColor,
  setZoomFactor,
  setPopupWindowPolicy,
  suspend,
  resume,
  addVirtualHostNameMapping,
  removeVirtualHostNameMapping,
  setFpsLimit,
  setPointerUpdate,
  setCursorPos,
  setPointerButtonState,
  setScrollDelta,
  setSize,
  permissionResponse,
  httpResponse
};

// converter enum

inline std::string ToString(WebviewReceiveMessageType t) {
  switch (t) {
    case WebviewReceiveMessageType::log:  return "log";
    case WebviewReceiveMessageType::urlChanged: return "urlChanged";
    case WebviewReceiveMessageType::onLoadError: return "onLoadError";
    case WebviewReceiveMessageType::loadingStateChanged: return "loadingStateChanged";
    case WebviewReceiveMessageType::historyChanged: return "historyChanged";
    case WebviewReceiveMessageType::securityStateChanged: return "securityStateChanged";
    case WebviewReceiveMessageType::titleChanged: return "titleChanged";
    case WebviewReceiveMessageType::cursorChanged: return "cursorChanged";
    case WebviewReceiveMessageType::webMessageReceived: return "webMessageReceived";
    case WebviewReceiveMessageType::containsFullScreenElementChanged: return "containsFullScreenElementChanged";
    case WebviewReceiveMessageType::downloadCompleted: return "downloadCompleted";
    case WebviewReceiveMessageType::popupRequest: return "popupRequest";
    case WebviewReceiveMessageType::webRequest: return "webRequest";
    case WebviewReceiveMessageType::httpRequest: return "httpRequest";
    case WebviewReceiveMessageType::texture: return "texture";
    case WebviewReceiveMessageType::permissionRequested: return "permissionRequested";
    case WebviewReceiveMessageType::scriptToExecuteOnDocumentCreated: return "scriptToExecuteOnDocumentCreated";
    case WebviewReceiveMessageType::scriptExecutionResult: return "scriptExecutionResult";
    case WebviewReceiveMessageType::onFocusChanged: return "onFocusChanged";
  }
  throw std::runtime_error("Unknown WebviewReceiveMessageType");
}

inline WebviewReceiveMessageType WebviewReceiveTypeFromString(const std::string& s) {
  if (s == "log") return WebviewReceiveMessageType::log;
  if (s == "urlChanged") return WebviewReceiveMessageType::urlChanged;
  if (s == "onLoadError") return WebviewReceiveMessageType::onLoadError;
  if (s == "loadingStateChanged") return WebviewReceiveMessageType::loadingStateChanged;
  if (s == "historyChanged") return WebviewReceiveMessageType::historyChanged;
  if (s == "securityStateChanged") return WebviewReceiveMessageType::securityStateChanged;
  if (s == "titleChanged") return WebviewReceiveMessageType::titleChanged;
  if (s == "cursorChanged") return WebviewReceiveMessageType::cursorChanged;
  if (s == "webMessageReceived") return WebviewReceiveMessageType::webMessageReceived;
  if (s == "containsFullScreenElementChanged") return WebviewReceiveMessageType::containsFullScreenElementChanged;
  if (s == "downloadCompleted") return WebviewReceiveMessageType::downloadCompleted;
  if (s == "popupRequest") return WebviewReceiveMessageType::popupRequest;
  if (s == "webRequest") return WebviewReceiveMessageType::webRequest;
  if (s == "httpRequest") return WebviewReceiveMessageType::httpRequest;
  if (s == "texture") return WebviewReceiveMessageType::texture;
  if (s == "permissionRequested") return WebviewReceiveMessageType::permissionRequested;
  if (s == "scriptToExecuteOnDocumentCreated") return WebviewReceiveMessageType::scriptToExecuteOnDocumentCreated;
  if (s == "scriptExecutionResult") return WebviewReceiveMessageType::scriptExecutionResult;
  if (s == "onFocusChanged") return WebviewReceiveMessageType::onFocusChanged;
  throw std::runtime_error("Unknown WebviewReceiveMessageType: " + s);
}

inline std::string ToString(WebviewSendMessageType t) {
  switch (t) {
    case WebviewSendMessageType::loadUrl: return "loadUrl";
    case WebviewSendMessageType::loadStringContent: return "loadStringContent";
    case WebviewSendMessageType::backFromPopup: return "backFromPopup";
    case WebviewSendMessageType::reload: return "reload";
    case WebviewSendMessageType::stop: return "stop";
    case WebviewSendMessageType::goBack: return "goBack";
    case WebviewSendMessageType::goForward: return "goForward";
    case WebviewSendMessageType::addScriptToExecuteOnDocumentCreated: return "addScriptToExecuteOnDocumentCreated";
    case WebviewSendMessageType::removeScriptToExecuteOnDocumentCreated: return "removeScriptToExecuteOnDocumentCreated";
    case WebviewSendMessageType::executeScript: return "executeScript";
    case WebviewSendMessageType::postWebMessage: return "postWebMessage";
    case WebviewSendMessageType::setUserAgent: return "setUserAgent";
    case WebviewSendMessageType::setAreDevToolsEnabled: return "setAreDevToolsEnabled";
    case WebviewSendMessageType::clearCookies: return "clearCookies";
    case WebviewSendMessageType::clearCache: return "clearCache";
    case WebviewSendMessageType::setCacheDisabled: return "setCacheDisabled";
    case WebviewSendMessageType::openDevTools: return "openDevTools";
    case WebviewSendMessageType::setBackgroundColor: return "setBackgroundColor";
    case WebviewSendMessageType::setZoomFactor: return "setZoomFactor";
    case WebviewSendMessageType::setPopupWindowPolicy: return "setPopupWindowPolicy";
    case WebviewSendMessageType::suspend: return "suspend";
    case WebviewSendMessageType::resume: return "resume";
    case WebviewSendMessageType::addVirtualHostNameMapping: return "addVirtualHostNameMapping";
    case WebviewSendMessageType::removeVirtualHostNameMapping: return "removeVirtualHostNameMapping";
    case WebviewSendMessageType::setFpsLimit: return "setFpsLimit";
    case WebviewSendMessageType::setPointerUpdate: return "setPointerUpdate";
    case WebviewSendMessageType::setCursorPos: return "setCursorPos";
    case WebviewSendMessageType::setPointerButtonState: return "setPointerButtonState";
    case WebviewSendMessageType::setScrollDelta: return "setScrollDelta";
    case WebviewSendMessageType::setSize: return "setSize";
    case WebviewSendMessageType::httpResponse: return "httpResponse";
    case WebviewSendMessageType::permissionResponse: return "permissionResponse";
  }
  throw std::runtime_error("Unknown WebviewSendMessageType");
}

inline WebviewSendMessageType WebviewSendTypeFromString(const std::string& s) {
  if (s == "loadUrl") return WebviewSendMessageType::loadUrl;
  if (s == "loadStringContent") return WebviewSendMessageType::loadStringContent;
  if (s == "backFromPopup") return WebviewSendMessageType::backFromPopup;
  if (s == "reload") return WebviewSendMessageType::reload;
  if (s == "stop") return WebviewSendMessageType::stop;
  if (s == "goBack") return WebviewSendMessageType::goBack;
  if (s == "goForward") return WebviewSendMessageType::goForward;
  if (s == "addScriptToExecuteOnDocumentCreated") return WebviewSendMessageType::addScriptToExecuteOnDocumentCreated;
  if (s == "removeScriptToExecuteOnDocumentCreated") return WebviewSendMessageType::removeScriptToExecuteOnDocumentCreated;
  if (s == "executeScript") return WebviewSendMessageType::executeScript;
  if (s == "postWebMessage") return WebviewSendMessageType::postWebMessage;
  if (s == "setUserAgent") return WebviewSendMessageType::setUserAgent;
  if (s == "setAreDevToolsEnabled") return WebviewSendMessageType::setAreDevToolsEnabled;
  if (s == "clearCookies") return WebviewSendMessageType::clearCookies;
  if (s == "clearCache") return WebviewSendMessageType::clearCache;
  if (s == "setCacheDisabled") return WebviewSendMessageType::setCacheDisabled;
  if (s == "openDevTools") return WebviewSendMessageType::openDevTools;
  if (s == "setBackgroundColor") return WebviewSendMessageType::setBackgroundColor;
  if (s == "setZoomFactor") return WebviewSendMessageType::setZoomFactor;
  if (s == "setPopupWindowPolicy") return WebviewSendMessageType::setPopupWindowPolicy;
  if (s == "suspend") return WebviewSendMessageType::suspend;
  if (s == "resume") return WebviewSendMessageType::resume;
  if (s == "addVirtualHostNameMapping") return WebviewSendMessageType::addVirtualHostNameMapping;
  if (s == "removeVirtualHostNameMapping") return WebviewSendMessageType::removeVirtualHostNameMapping;
  if (s == "setFpsLimit") return WebviewSendMessageType::setFpsLimit;
  if (s == "setPointerUpdate") return WebviewSendMessageType::setPointerUpdate;
  if (s == "setCursorPos") return WebviewSendMessageType::setCursorPos;
  if (s == "setPointerButtonState") return WebviewSendMessageType::setPointerButtonState;
  if (s == "setScrollDelta") return WebviewSendMessageType::setScrollDelta;
  if (s == "setSize") return WebviewSendMessageType::setSize;
  if (s == "httpResponse") return WebviewSendMessageType::httpResponse;
  if (s == "permissionResponse") return WebviewSendMessageType::permissionResponse;
  throw std::runtime_error("Unknown WebviewSendMessageType: " + s);
}

// classe WebviewMessageData em Dart
struct WebviewMessageData {
  std::optional<WebviewReceiveMessageType> type;
  std::optional<WebviewSendMessageType>   sendType;
  nlohmann::json data;

  [[nodiscard]] bool IsReceive() const { return type.has_value(); }
  [[nodiscard]] bool IsSend()    const { return sendType.has_value(); }

  static WebviewMessageData Receive(WebviewReceiveMessageType t,
                                    const nlohmann::json& d) {
    WebviewMessageData m;
    m.type = t;
    m.data = d;
    return m;
  }

  static WebviewMessageData Send(WebviewSendMessageType t,
                                 const nlohmann::json& d) {
    WebviewMessageData m;
    m.sendType = t;
    m.data     = d;
    return m;
  }

  [[nodiscard]] std::string ToJsonString() const {
    nlohmann::json j;
    if (IsReceive()) {
      j["type"] = ToString(*type);
    }
    if (IsSend()) {
      j["sendType"] = ToString(*sendType);
    }
    j["data"] = data;
    return j.dump();
  }

  static WebviewMessageData FromJsonString(const std::string& jsonStr) {
    auto j = nlohmann::json::parse(jsonStr);

    WebviewMessageData m;
    if (j.contains("type")) {
      auto s = j.at("type").get<std::string>();
      m.type = WebviewReceiveTypeFromString(s);
    }
    if (j.contains("sendType")) {
      auto s = j.at("sendType").get<std::string>();
      m.sendType = WebviewSendTypeFromString(s);
    }
    if (!m.type && !m.sendType) {
      throw std::runtime_error("Invalid WebviewMessageData JSON (missing type/sendType)");
    }
    if (!j.contains("data")) {
      m.data = nlohmann::json::object();
    } else {
      m.data = j.at("data");
    }
    return m;
  }
};
