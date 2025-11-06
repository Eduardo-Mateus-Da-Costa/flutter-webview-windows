
import 'dart:async';
import 'package:webview_windows/src/proxy.dart';
import 'package:flutter/foundation.dart';
import 'package:flutter/services.dart';
import 'constants.dart';
import 'utils.dart';

class WebviewValue {
  const WebviewValue({
    required this.isInitialized,
  });

  final bool isInitialized;

  WebviewValue copyWith({
    bool? isInitialized,
  }) {
    return WebviewValue(
      isInitialized: isInitialized ?? this.isInitialized,
    );
  }

  WebviewValue.uninitialized()
      : this(
    isInitialized: false,
  );
}


class StaticWebviewController extends ValueNotifier<WebviewValue>{

  static final MethodChannel methodChannel = const MethodChannel(pluginChannelPrefix);

  StaticWebviewController() : super(WebviewValue.uninitialized());

  MethodChannel get iMethodChannel => StaticWebviewController.methodChannel;

  static Future<void> initializeEnvironment({
    String? userDataPath,
    String? browserExePath,
    String? additionalArguments,
    ProxyConfig? proxyConfig,
  }) async {
    final proxyArgs = proxyConfig?.toArgs();
    final mergedArgs = [
      if (additionalArguments != null && additionalArguments.trim().isNotEmpty)
        additionalArguments.trim(),
      if (proxyArgs != null && proxyArgs.trim().isNotEmpty) proxyArgs.trim(),
    ].join(' ').trim();

    await methodChannel.invokeMethod('initializeEnvironment', <String, dynamic>{
      'userDataPath': userDataPath,
      'browserExePath': browserExePath,
      'additionalArguments': mergedArgs.isEmpty ? null : mergedArgs,
      'proxyConfig': proxyConfig?.toJson(),
    });
  }

  static Future<bool> checkRootCAInstalled({
    required String thumbPrint,
  }) async {
    final ok = await methodChannel.invokeMethod<bool>('checkRootCAInstalled', <String, dynamic>{
      'thumbPrint': thumbPrint,
    });
    return ok ?? false;
  }

  static Future<bool> promptInstallRootCA({
    required String certBundlePath,
    String? thumbPrint,
  }) async {
    await methodChannel.invokeMethod('promptInstallRootCA', <String, dynamic>{
      'certPath': certBundlePath,
    });
    if (thumbPrint != null && thumbPrint.isNotEmpty) {
      return checkRootCAInstalled(thumbPrint: thumbPrint);
    }
    return true;
  }

  static Future<void> reinitializeEnvironment({
    String? userDataPath,
    String? browserExePath,
    String? additionalArguments,
    ProxyConfig? proxyConfig,
  }) async {
    final proxyArgs = proxyConfig?.toArgs();
    final mergedArgs = [
      if (additionalArguments != null && additionalArguments.trim().isNotEmpty)
        additionalArguments.trim(),
      if (proxyArgs != null && proxyArgs.trim().isNotEmpty) proxyArgs.trim(),
    ].join(' ').trim();

    await methodChannel
        .invokeMethod('reinitializeEnvironment', <String, dynamic>{
      'userDataPath': userDataPath,
      'browserExePath': browserExePath,
      'additionalArguments': mergedArgs.isEmpty ? null : mergedArgs,
      'proxyConfig': proxyConfig?.toJson(),
    });
  }

  /// Get the browser version info including channel name if it is not the
  /// WebView2 Runtime.
  /// Returns [null] if the webview2 runtime is not installed.
  static Future<String?> getWebViewVersion() async {
    return methodChannel.invokeMethod<String>('getWebViewVersion');
  }


  final StreamController<String> urlStreamController =
  StreamController<String>();
  final StreamController<String?> onDownloadStreamController =
  StreamController<String?>();
  final StreamController<dynamic> onPopupRequestStreamController =
  StreamController<dynamic>();
  final StreamController<Map<String, dynamic>> onRequestStreamController =
  StreamController<Map<String, dynamic>>.broadcast();
  final StreamController<LoadingState> loadingStateStreamController =
  StreamController<LoadingState>.broadcast();
  final StreamController<WebErrorStatus> onLoadErrorStreamController =
  StreamController<WebErrorStatus>();
  final StreamController<HistoryChanged> historyChangedStreamController =
  StreamController<HistoryChanged>();
  final StreamController<String> securityStateChangedStreamController =
  StreamController<String>();
  final StreamController<String> titleStreamController =
  StreamController<String>();
  final StreamController<SystemMouseCursor> cursorStreamController =
  StreamController<SystemMouseCursor>.broadcast();
  final StreamController<dynamic> webMessageStreamController =
  StreamController<dynamic>();
  final StreamController<bool> containsFullScreenElementChangedStreamController =
  StreamController<bool>.broadcast();

  Stream<String> get url => urlStreamController.stream;
  Stream<String?> get onDownload => onDownloadStreamController.stream;
  Stream<dynamic> get onPopupRequest => onPopupRequestStreamController.stream;
  Stream<Map<String, dynamic>> get onRequest => onRequestStreamController.stream;
  Stream<LoadingState> get loadingState => loadingStateStreamController.stream;
  Stream<WebErrorStatus> get onLoadError => onLoadErrorStreamController.stream;
  Stream<HistoryChanged> get historyChanged => historyChangedStreamController.stream;
  Stream<String> get securityStateChanged => securityStateChangedStreamController.stream;
  Stream<String> get title => titleStreamController.stream;
  Stream<SystemMouseCursor> get cursor => cursorStreamController.stream;
  Stream<dynamic> get webMessage => webMessageStreamController.stream;
  Stream<bool> get containsFullScreenElementChanged => containsFullScreenElementChangedStreamController.stream;


  @override
  Future<void> dispose() async {
    super.dispose();
    await cursorStreamController.close();
    await urlStreamController.close();
    await loadingStateStreamController.close();
    await historyChangedStreamController.close();
    await securityStateChangedStreamController.close();
    await titleStreamController.close();
    await webMessageStreamController.close();
    await containsFullScreenElementChangedStreamController.close();
    await onDownloadStreamController.close();
    await onLoadErrorStreamController.close();
    await onPopupRequestStreamController.close();
  }
}