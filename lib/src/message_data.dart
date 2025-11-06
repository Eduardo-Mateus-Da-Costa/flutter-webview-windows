import 'dart:convert';

import 'package:webview_windows/src/IPC.dart';


enum WebviewReceiveMessageType {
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
  onFocusChanged,
  httpRequest, // Usar futuramente para interceptar todas as requisições HTTP feitas pelo webview
  texture // Usar futuramente para passar a imagem do webview via shared memory
}

enum WebviewSendMessageType {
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
  httpResponse, // Usar futuramente para responder requisições HTTP interceptadas
}


class WebviewMessageData extends TDataJson {
  final WebviewReceiveMessageType? type;
  final WebviewSendMessageType? sendType;

  final Map<String, dynamic> data;

  bool get isReceiveMessage => type != null;
  bool get isSendMessage => sendType != null;

  WebviewMessageData.receive({
    required this.type,
    required this.data,
  }) : sendType = null;

  WebviewMessageData.send({
    required this.sendType,
    required this.data,
  }) : type = null;

  @override
  String toJsonString() {
    final jsonMap = <String, dynamic>{
      if (isReceiveMessage) 'type': type.toString().split('.').last,
      if (isSendMessage) 'sendType': sendType.toString().split('.').last,
      'data': data,
    };
    return jsonEncode(jsonMap);
  }

  factory WebviewMessageData.fromJsonString(String jsonString) {
    final Map<String, dynamic> jsonMap = jsonDecode(jsonString);

    if (jsonMap.containsKey('type')) {
      final typeString = jsonMap['type'] as String;
      final type = WebviewReceiveMessageType.values.firstWhere(
        (e) => e.toString().split('.').last == typeString,
        orElse: () => throw Exception('Unknown WebviewReceiveMessageType: $typeString'),
      );
      return WebviewMessageData.receive(
        type: type,
        data: Map<String, dynamic>.from(jsonMap['data'] as Map),
      );
    } else if (jsonMap.containsKey('sendType')) {
      final sendTypeString = jsonMap['sendType'] as String;
      final sendType = WebviewSendMessageType.values.firstWhere(
        (e) => e.toString().split('.').last == sendTypeString,
        orElse: () => throw Exception('Unknown WebviewSendMessageType: $sendTypeString'),
      );
      return WebviewMessageData.send(
        sendType: sendType,
        data: Map<String, dynamic>.from(jsonMap['data'] as Map),
      );
    } else {
      throw Exception('Invalid JSON for WebviewMessageData: $jsonString');
    }
  }
}