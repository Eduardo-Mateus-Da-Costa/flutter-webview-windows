import 'dart:async';
import 'dart:ui';
import 'package:flutter/foundation.dart';
import 'package:flutter/gestures.dart';
import 'package:flutter/material.dart';
import 'package:flutter/services.dart';
import 'package:flutter/widgets.dart';
import 'IPC.dart';
import 'message_data.dart';
import 'static.dart';
import 'utils.dart';
import 'cursor.dart';

class WebviewController extends StaticWebviewController {
  late Completer<void> _creatingCompleter;
  int _textureId = 0;
  bool _isDisposed = false;
  bool log = false;
  late String toDartName;
  late String toNativeName;
  IpcController? ipcController;
  Future<void> get ready => _creatingCompleter.future;
  PermissionRequestedDelegate? permissionRequested;
  StreamSubscription? _eventStreamSubscription;

  WebviewController();

  Function(WebviewMessageData? data)? dataReceivedCallback;

  Function(dynamic requestData, Function responder)? webRequester;

  WebviewMessageData? lastMessageData;

  void messageDataReceived(WebviewMessageData data) {
    lastMessageData = data;
    dataReceivedCallback?.call(data);
    parseData(data);
  }

  Completer<String> scriptCompleter = Completer<String>();
  Completer<dynamic> scriptExecutionCompleter = Completer<dynamic>();

  void parseData(WebviewMessageData event) {
    if (!event.isReceiveMessage) {
      if (log){
        debugPrint('Ignoring non-receive message in parseData');
      }
      return;
    }
    var type = event.type!;
    var data = event.data;

    switch (type) {
      case WebviewReceiveMessageType.urlChanged:
        urlStreamController.add(data['url'] as String? ?? '');
        break;

      case WebviewReceiveMessageType.onLoadError:
        try {
          final value = data['errorindex'];
          final idx = (value is int) ? value : int.tryParse('$value') ?? 0;
          onLoadErrorStreamController.add(WebErrorStatus.values[idx]);
        } catch (e) {
          onLoadErrorStreamController.addError(e);
        }
        break;

      case WebviewReceiveMessageType.loadingStateChanged:
        try {
          final value = data['stateindex'];
          final idx = (value is int) ? value : int.tryParse('$value') ?? 0;
          loadingStateStreamController.add(LoadingState.values[idx]);
        } catch (e) {
          loadingStateStreamController.addError(e);
        }
        break;

      case WebviewReceiveMessageType.historyChanged:
        try {
          final canGoBack = (data['canGoBack'] == true);
          final canGoForward = (data['canGoForward'] == true);
          historyChangedStreamController.add(HistoryChanged(canGoBack, canGoForward));
        } catch (e) {
          historyChangedStreamController.addError(e);
        }
        break;

      case WebviewReceiveMessageType.securityStateChanged:
        securityStateChangedStreamController.add(data['state'] as String? ?? '');
        break;

      case WebviewReceiveMessageType.titleChanged:
        titleStreamController.add(data['title'] as String? ?? '');
        break;

      case WebviewReceiveMessageType.cursorChanged:
        cursorStreamController.add(getCursorByName(data['cursor'] as String? ?? 'basic'));
        break;

      case WebviewReceiveMessageType.webMessageReceived:
        try {
            webMessageStreamController.add(data['message']);
        } catch (ex) {
          webMessageStreamController.addError(ex);
        }
        break;

      case WebviewReceiveMessageType.containsFullScreenElementChanged:
        containsFullScreenElementChangedStreamController.add(data['containsFullScreen'] == true);
        break;

      case WebviewReceiveMessageType.downloadCompleted:
        onDownloadStreamController.add(data['filePath'] as String?);
        break;

      case WebviewReceiveMessageType.popupRequest:
        onPopupRequestStreamController.add(data);
        break;

      case WebviewReceiveMessageType.webRequest: {
        try {
          onRequestStreamController.add(data);
        } catch (e) {
          onRequestStreamController.addError(e);
        }
        break;
      }

      case WebviewReceiveMessageType.log:
        if (log) {
          debugPrint('Webview log: $data');
        }
        break;

      case WebviewReceiveMessageType.permissionRequested:
        onPermissionRequested(data);
        break;
      case WebviewReceiveMessageType.scriptToExecuteOnDocumentCreated:
        try {
          final result = data['script_id'] as String? ?? '';
          if (!scriptCompleter.isCompleted) {
            scriptCompleter.complete(result);
          }
        } catch (e) {
          if (!scriptCompleter.isCompleted) {
            scriptCompleter.completeError(e);
          }
        }
        break;
      case WebviewReceiveMessageType.scriptExecutionResult:
        try {
          final result = data['result'];
          if (!scriptExecutionCompleter.isCompleted) {
            scriptExecutionCompleter.complete(result);
          }
        } catch (e) {
          if (!scriptExecutionCompleter.isCompleted) {
            scriptExecutionCompleter.completeError(e);
          }
        }
        break;
      case WebviewReceiveMessageType.httpRequest:
        try {
            webRequester?.call(data, responder);
        } catch (e) {
          if (log) {
            debugPrint('Error in httpRequest handler: $e');
          }
        }
      case WebviewReceiveMessageType.onFocusChanged:
        // N tem nada ainda
        break;
      default:
        if (log) {
          debugPrint('Unhandled WebviewReceiveMessageType: $type');
        }
        break;
    }
  }


  Future<void> responder(Map<String, dynamic> responseData) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.httpResponse,
      data: responseData,
    ));
  }

  void ipcListener() {
    if (_isDisposed) {
      return;
    }
    if (ipcController == null) {
      return;
    }
    try{
      dynamic currentIpcData = ipcController!.dataReceived;
      if (currentIpcData != null) {
        final messageData = WebviewMessageData.fromJsonString(currentIpcData);
        if (messageData == lastMessageData){
          return; // já processado
        }
        messageDataReceived(messageData);
      }
    }catch(e, s){
      if (log) {
        debugPrint('Error processing IPC data: $e\n$s');
      }
    }
  }


  Future<void> sendMessageData(WebviewMessageData data) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    assert(ipcController != null);
    if (log){
      // No log cursor updates to avoid flooding the log
      if (data.sendType != WebviewSendMessageType.setCursorPos &&
          data.sendType != WebviewSendMessageType.setPointerUpdate &&
          data.sendType != WebviewSendMessageType.setPointerButtonState){
        debugPrint('Sending message data: ${data.toJsonString()}');
      }
    }
    ipcController!.sendJson(data);
  }


  /// Initializes the underlying platform view.
  Future<void> initialize({
    Function(WebviewMessageData? data)? onDataReceived,
    Duration communicationReadInterval = const Duration(milliseconds: 20),
    int maxIpcReceivedHistory = 200,
    Function(dynamic requestData, Function responder)? webRequester,
    bool log = false,
  }) async {
    if (_isDisposed) {
      return Future<void>.value();
    }
    this.log = log;
    _creatingCompleter = Completer<void>();
    dataReceivedCallback = onDataReceived;
    this.webRequester = webRequester;
    try {
      final reply = await iMethodChannel.invokeMethod('initialize', {
        'communicationReadInterval': communicationReadInterval.inMilliseconds,
        'logNative': log,
      });

      _textureId = reply!['textureId'];
      toDartName = reply!['toDartName'];
      toNativeName = reply!['toNativeName'];
      if (log){
        debugPrint('Webview initialized with textureId: $_textureId \ntoDartName: $toDartName \ntoNativeName: $toNativeName');
      }

      ipcController = IpcController(
        toDartName: toDartName,
        toNativeName: toNativeName,
        readInterval: communicationReadInterval,
        maxReceivedHistory: maxIpcReceivedHistory,
      );
      await ipcController!.init();
      ipcController!.addListener(
            ipcListener
      );

      value = value.copyWith(isInitialized: true);
      _creatingCompleter.complete();
    } on PlatformException catch (e) {
      _creatingCompleter.completeError(e);
    }

    return _creatingCompleter.future;
  }

  Future<void> onPermissionRequested(Map<dynamic, dynamic> args) async {
    var response = false;
    if (permissionRequested != null) {
      final url = args['url'] as String?;
      final permissionKindIndex = args['permissionKind'] as int?;
      final isUserInitiated = args['isUserInitiated'] as bool?;

      if (url != null && permissionKindIndex != null &&
          isUserInitiated != null) {
        final permissionKind = WebviewPermissionKind
            .values[permissionKindIndex];
        final decision =
        await permissionRequested!(url, permissionKind, isUserInitiated);

        switch (decision) {
          case WebviewPermissionDecision.allow:
            response = true;
            break;
          case WebviewPermissionDecision.deny:
            response = false;
            break;
          default:
            response = false;
            break;
        }
      }
    }

    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.permissionResponse,
      data: {'decision': response ? 'allow' : 'deny',
        'requestId': args['requestId']},
    ));
  }

  @override
  Future<void> dispose() async {
    await _creatingCompleter.future;
    if (!_isDisposed) {
      _isDisposed = true;
      await _eventStreamSubscription?.cancel();
      await iMethodChannel.invokeMethod('dispose', _textureId);
    }
    await super.dispose();
  }

  Future<void> loadUrl(String url) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.loadUrl,
      data: {'url': url},
    ));
  }

  Future<void> loadStringContent(String content) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.loadStringContent,
      data: {'content': content},
    ));
  }

  Future<void> backFromPopup() async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.backFromPopup,
      data: {'backFromPopup': true},
    ));
  }

  Future<void> reload() async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.reload,
      data: {'reload': true},
    ));
  }

  Future<void> stop() async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.stop,
      data: {'stop': true},
    ));
  }

  Future<void> goBack() async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.goBack,
      data: {'goBack': true},
    ));
  }

  Future<void> goForward() async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.goForward,
      data: {'goForward': true},
    ));
  }

  Future<ScriptID?> addScriptToExecuteOnDocumentCreated(String script) async {
    if (_isDisposed) {
      return null;
    }
    assert(value.isInitialized);
    scriptCompleter = Completer<String>();
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.addScriptToExecuteOnDocumentCreated,
      data: {'script': script},
    ));
    return scriptCompleter.future;
  }

  Future<void> removeScriptToExecuteOnDocumentCreated(ScriptID scriptId) async {
    if (_isDisposed) {
      return null;
    }
    assert(value.isInitialized);
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.removeScriptToExecuteOnDocumentCreated,
      data: {'script_id': scriptId},
    ));
  }

  Future<dynamic> executeScript(String script) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    scriptExecutionCompleter = Completer<dynamic>();
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.executeScript,
      data: {'script': script},
    ));
    return scriptExecutionCompleter.future;
  }

  Future<void> postWebMessage(String message) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.postWebMessage,
      data: {'message': message},
    ));
  }

  Future<void> setUserAgent(String userAgent) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.setUserAgent,
      data: {'userAgent': userAgent},
    ));
  }

  Future<void> setAreDevToolsEnabled(bool areDevToolsEnabled) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    await sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.setAreDevToolsEnabled,
      data: {'areDevToolsEnabled': areDevToolsEnabled},
    ));
  }

  Future<void> clearCookies() async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.clearCookies,
      data: {'clearCookies': true},
    ));
  }

  Future<void> clearCache() async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.clearCache,
      data: {'clearCache': true},
    ));
  }

  Future<void> setCacheDisabled(bool disabled) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.setCacheDisabled,
      data: {'cacheDisabled': disabled},
    ));
  }

  Future<void> openDevTools() async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.openDevTools,
      data: {'openDevTools': true},
    ));
  }

  Future<void> setBackgroundColor(Color color) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.setBackgroundColor,
      data: {'color': color.value.toSigned(32)},
    ));
  }

  Future<void> setZoomFactor(double zoomFactor) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.setZoomFactor,
      data: {'zoomFactor': zoomFactor},
    ));
  }

  Future<void> setPopupWindowPolicy(
      WebviewPopupWindowPolicy popupPolicy) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.setPopupWindowPolicy,
      data: {'popupPolicy': popupPolicy.index},
    ));
  }

  Future<void> suspend() async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.suspend,
      data: {'suspend': true},
    ));
  }

  Future<void> resume() async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.resume,
      data: {'resume': true},
    ));
  }

  Future<void> addVirtualHostNameMapping(String hostName, String folderPath,
      WebviewHostResourceAccessKind accessKind) async {
    if (_isDisposed) {
      return;
    }

    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.addVirtualHostNameMapping,
      data: {
        'hostName': hostName,
        'folderPath': folderPath,
        'accessKind': accessKind.index,
      },
    ));
  }

  Future<void> removeVirtualHostNameMapping(String hostName) async {
    if (_isDisposed) {
      return;
    }
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.removeVirtualHostNameMapping,
      data: {'hostName': hostName},
    ));
  }

  Future<void> setFpsLimit([int? maxFps = 0]) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.setFpsLimit,
      data: {'maxFps': maxFps ?? 0},
    ));
  }

  Future<void> _setPointerUpdate(WebviewPointerEventKind kind, int pointer,
      Offset position, double size, double pressure) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.setPointerUpdate,
      data: {
        'pointer': pointer,
        'kind': kind.index,
        'position_dx': position.dx,
        'position_dy': position.dy,
        'size': size,
        'pressure': pressure,
      },
    ));
  }

  Future<void> _setCursorPos(Offset position) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.setCursorPos,
      data: {
        'position_dx': position.dx,
        'position_dy': position.dy,
      },
    ));
  }

  Future<void> _setPointerButtonState(PointerButton button, bool isDown) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.setPointerButtonState,
      data: {
        'button': button.index,
        'isDown': isDown,
      },
    ));
  }

  Future<void> _setScrollDelta(double dx, double dy) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.setScrollDelta,
      data: {
        'delta_dx': dx,
        'delta_dy': dy,
      },
    ));
  }

  Future<void> _setSize(Size size, double scaleFactor) async {
    if (_isDisposed) {
      return;
    }
    assert(value.isInitialized);
    return sendMessageData(WebviewMessageData.send(
      sendType: WebviewSendMessageType.setSize,
      data: {
        'width': size.width,
        'height': size.height,
        'scaleFactor': scaleFactor,
      },
    ));
  }
}

class Webview extends StatefulWidget {
  final WebviewController controller;
  final PermissionRequestedDelegate? permissionRequested;
  final double? width;
  final double? height;

  /// An optional scale factor. Defaults to [FlutterView.devicePixelRatio] for
  /// rendering in native resolution.
  /// Setting this to 1.0 will disable high-DPI support.
  /// This should only be needed to mimic old behavior before high-DPI support
  /// was available.
  final double? scaleFactor;

  /// The [FilterQuality] used for scaling the texture's contents.
  /// Defaults to [FilterQuality.none] as this renders in native resolution
  /// unless specifying a [scaleFactor].
  final FilterQuality filterQuality;

  const Webview(this.controller,
      {this.width,
      this.height,
      this.permissionRequested,
      this.scaleFactor,
      this.filterQuality = FilterQuality.none,
      Key? key})
      : super(key: key);

  @override
  WebviewState createState() => WebviewState();
}

class WebviewState extends State<Webview> {
  final GlobalKey _key = GlobalKey();
  final _downButtons = <int, PointerButton>{};

  PointerDeviceKind _pointerKind = PointerDeviceKind.unknown;

  MouseCursor _cursor = SystemMouseCursors.basic;

  WebviewController get _controller => widget.controller;

  StreamSubscription? _cursorSubscription;

  @override
  void initState() {
    super.initState();

    // TODO: Refactor callback and event handling and
    // remove this line
    _controller.permissionRequested = widget.permissionRequested;

    // Report initial surface size
    WidgetsBinding.instance.addPostFrameCallback((_) => _reportSurfaceSize());

    _cursorSubscription = _controller.cursor.listen((cursor) {
      if (!mounted) {
        return;
      }
      setState(() {
        _cursor = cursor;
      });
    });
  }

  @override
  Widget build(BuildContext context) {
    if (_controller._isDisposed) {
      return const SizedBox();
    }
    return (widget.height != null && widget.width != null)
        ? SizedBox(
            key: _key,
            width: widget.width,
            height: widget.height,
            child: _buildInner())
        : SizedBox.expand(key: _key, child: _buildInner());
  }

  Widget _buildInner() {
    return NotificationListener<SizeChangedLayoutNotification>(
        onNotification: (notification) {
          if (!mounted) {
            return false;
          }
          _reportSurfaceSize();
          return true;
        },
        child: SizeChangedLayoutNotifier(
            child: _controller.value.isInitialized && mounted
                ? Listener(
                    onPointerHover: (ev) {
                      if (!mounted) {
                        return;
                      }
                      // ev.kind is for whatever reason not set to touch
                      // even on touch input
                      if (_pointerKind == PointerDeviceKind.touch) {
                        // Ignoring hover events on touch for now
                        return;
                      }
                      _controller._setCursorPos(ev.localPosition);
                    },
                    onPointerDown: (ev) {
                      if (!mounted) {
                        return;
                      }
                      _pointerKind = ev.kind;
                      if (ev.kind == PointerDeviceKind.touch) {
                        _controller._setPointerUpdate(
                            WebviewPointerEventKind.down,
                            ev.pointer,
                            ev.localPosition,
                            ev.size,
                            ev.pressure);
                        return;
                      }
                      final button = getButton(ev.buttons);
                      _downButtons[ev.pointer] = button;
                      _controller._setPointerButtonState(button, true);
                    },
                    onPointerUp: (ev) {
                      if (!mounted) {
                        return;
                      }
                      _pointerKind = ev.kind;
                      if (ev.kind == PointerDeviceKind.touch) {
                        _controller._setPointerUpdate(
                            WebviewPointerEventKind.up,
                            ev.pointer,
                            ev.localPosition,
                            ev.size,
                            ev.pressure);
                        return;
                      }
                      final button = _downButtons.remove(ev.pointer);
                      if (button != null) {
                        _controller._setPointerButtonState(button, false);
                      }
                    },
                    onPointerCancel: (ev) {
                      if (!mounted) {
                        return;
                      }
                      _pointerKind = ev.kind;
                      final button = _downButtons.remove(ev.pointer);
                      if (button != null) {
                        _controller._setPointerButtonState(button, false);
                      }
                    },
                    onPointerMove: (ev) {
                      if (!mounted) {
                        return;
                      }
                      _pointerKind = ev.kind;
                      if (ev.kind == PointerDeviceKind.touch) {
                        _controller._setPointerUpdate(
                            WebviewPointerEventKind.update,
                            ev.pointer,
                            ev.localPosition,
                            ev.size,
                            ev.pressure);
                      } else {
                        _controller._setCursorPos(ev.localPosition);
                      }
                    },
                    onPointerSignal: (signal) {
                      if (!mounted) {
                        return;
                      }
                      if (signal is PointerScrollEvent) {
                        _controller._setScrollDelta(
                            -signal.scrollDelta.dx, -signal.scrollDelta.dy);
                      }
                    },
                    onPointerPanZoomUpdate: (signal) {
                      if (!mounted) {
                        return;
                      }
                      _controller._setScrollDelta(
                          signal.panDelta.dx, signal.panDelta.dy);
                    },
                    child: MouseRegion(
                        cursor: _cursor,
                        child: Texture(
                          textureId: _controller._textureId,
                          filterQuality: widget.filterQuality,
                        ),
                    ),
                  )
                : const SizedBox()));
  }

  void _reportSurfaceSize() async {
    if (!mounted) {
      return;
    }
    final box = _key.currentContext?.findRenderObject() as RenderBox?;
    if (box != null) {
      await _controller.ready;
      unawaited(_controller._setSize(
          box.size, widget.scaleFactor ?? View.of(context).devicePixelRatio));
    }
  }

  @override
  void dispose() {
    super.dispose();
    _cursorSubscription?.cancel();
    // unregister callbacks
    _controller.permissionRequested = null;
  }
}
