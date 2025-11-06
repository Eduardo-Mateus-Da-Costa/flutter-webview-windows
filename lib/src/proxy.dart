/// Configuração de proxy específica do WebView2/Chromium.
/// Suporta três modos:
/// 1) Direto (sem proxy): ignoreSystemProxy = true
/// 2) PAC: defina pacUrl (opcionalmente bypassList)
/// 3) Proxy fixo: defina proxyUrl (opcionalmente bypassList)
///
/// Prioridade:
///  - Se pacUrl != null -> usa PAC (ignora proxyUrl)
///  - Senão se proxyUrl != null -> usa proxy fixo
///  - Senão -> se ignoreSystemProxy == true, usa --no-proxy-server
class ProxyConfig {
  final String?
  proxyUrl; // ex: 'socks5://127.0.0.1:1080' ou 'http=10.0.0.5:3128;https=10.0.0.5:3128'
  final String? pacUrl; // ex: 'http://proxy.local/proxy.pac'
  final String? bypassList; // ex: '<local>;*.minharede.local;127.0.0.1'
  final bool
  ignoreSystemProxy; // força ignorar proxy do Windows (acesso direto)
  final bool ignoreCertificateErrors; // ignorar todos os erros de certificado
  final List<String> issuerAllowList; // lista de emissores permitidos caso o certificado seja inválido
  final String? proxyUsername; // usuário do proxy
  final String? proxyPassword; // senha do proxy
  final String? proxyAuthURL; // URL para a qual as credenciais do proxy se aplicam

  const ProxyConfig({
    this.proxyUrl,
    this.pacUrl,
    this.bypassList,
    this.ignoreSystemProxy = false,
    this.ignoreCertificateErrors = false,
    this.issuerAllowList = const [],
    this.proxyUsername,
    this.proxyPassword,
    this.proxyAuthURL,
  });

  Map<String, dynamic> toJson() => {
    'proxyUrl': proxyUrl,
    'pacUrl': pacUrl,
    'bypassList': bypassList,
    'ignoreSystemProxy': ignoreSystemProxy,
    'ignoreCertificateErrors': ignoreCertificateErrors,
    'issuerAllowList': issuerAllowList,
    'proxyUsername': proxyUsername,
    'proxyPassword': proxyPassword,
    'proxyAuthURL': proxyAuthURL,
  };

  static ProxyConfig fromJson(Map<String, dynamic> json) => ProxyConfig(
    proxyUrl: json['proxyUrl'] as String?,
    pacUrl: json['pacUrl'] as String?,
    bypassList: json['bypassList'] as String?,
    ignoreSystemProxy: json['ignoreSystemProxy'] as bool? ?? false,
    ignoreCertificateErrors: json['ignoreCertificateErrors'] as bool? ?? false,
    issuerAllowList: (json['issuerAllowList'] as List<dynamic>? ?? [])
        .map((e) => e as String)
        .toList(),
    proxyUsername: json['proxyUsername'] as String?,
    proxyPassword: json['proxyPassword'] as String?,
    proxyAuthURL: json['proxyAuthURL'] as String?,
  );

  /// Constrói os flags do Chromium para o WebView2.
  /// Observações:
  /// - `--proxy-bypass-list` aceita lista separada por ';'. Sempre cercamos com aspas.
  /// - Se `pacUrl` for definido, não incluímos `--proxy-server`.
  /// - Se nada for definido e `ignoreSystemProxy` for true, usamos `--no-proxy-server`.
  String toArgs() {
    final args = <String>[];

    if (ignoreCertificateErrors) {
      args.add('--ignore-certificate-errors');
    }

    if (pacUrl != null && pacUrl!.isNotEmpty) {
      args.add('--proxy-pac-url=$pacUrl');
      if (bypassList != null && bypassList!.trim().isNotEmpty) {
        args.add('--proxy-bypass-list="${bypassList!.trim()}"');
      }
      return args.join(' ');
    }

    if (proxyUrl != null && proxyUrl!.isNotEmpty) {
      args.add('--proxy-server=$proxyUrl');
      if (bypassList != null && bypassList!.trim().isNotEmpty) {
        args.add('--proxy-bypass-list="${bypassList!.trim()}"');
      }
      return args.join(' ');
    }

    if (ignoreSystemProxy) {
      args.add('--no-proxy-server');
    }

    return args.join(' ');
  }
}