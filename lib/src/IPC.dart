import 'dart:async';
import 'dart:convert';
import 'dart:ffi';
import 'dart:typed_data';
import 'package:ffi/ffi.dart';
import 'package:flutter/material.dart';
import 'win32_local.dart' as w;

base class ShmHeader extends Struct {
  @Uint32()
  external int magic;
  @Uint16()
  external int version;
  @Uint16()
  external int reserved;
  @Uint64()
  external int capacity;
  @Uint64()
  external int head;
  @Uint64()
  external int tail;
  @Uint64()
  external int dropped;
  @Uint64()
  external int flags;
  @Array(64 - 4 - 2 - 2 - 8 - 8 - 8 - 8 - 8)
  external Array<Uint8> pad;
}


class MappedRing {
  final int hMap;
  final Pointer<Uint8> base;
  final Pointer<ShmHeader> hdr;
  final Pointer<Uint8> data;
  final int cap;

  MappedRing(this.hMap, this.base, this.hdr, this.data, this.cap);

  factory MappedRing.open(String name) {
    final lpName = name.toNativeUtf16();
    final hMap = w.OpenFileMapping(w.FILE_MAP_ALL_ACCESS, 0, lpName);
    malloc.free(lpName);
    if (hMap == 0) {
      throw Exception('OpenFileMapping failed: ${w.GetLastError()}');
    }
    final base = w.MapViewOfFile(hMap, w.FILE_MAP_ALL_ACCESS, 0, 0, 0);
    if (base == nullptr) {
      w.CloseHandle(hMap);
      throw Exception('MapViewOfFile failed: ${w.GetLastError()}');
    }
    final hdr = base.cast<ShmHeader>();
    final magic = hdr.ref.magic;
    final ver = hdr.ref.version;
    if (magic != 0x53484D52 || ver != 1) {
      w.UnmapViewOfFile(base);
      w.CloseHandle(hMap);
      throw Exception('SHM wrong header');
    }
    final cap = hdr.ref.capacity;
    final data = base.cast<Uint8>().elementAt(sizeOf<ShmHeader>());
    return MappedRing(hMap, base.cast<Uint8>(), hdr, data, cap);
  }

  void close() {
    if (base != nullptr) w.UnmapViewOfFile(base.cast<Void>());
    if (hMap != 0) w.CloseHandle(hMap);
  }
}


class RingReader {
  final MappedRing m;
  RingReader(this.m);

  int _align8(int x) => (x + 7) & ~7;

  List<(MsgHeaderDart, Uint8List)> readBatch(int maxMsgs) {
    final hdr = m.hdr.ref;
    final cap = m.cap;
    var head = hdr.head;
    var tail = hdr.tail;
    if (tail == head) return const [];

    final result = <(MsgHeaderDart, Uint8List)>[];
    var count = 0;
    while (count < maxMsgs && tail < head) {
      final mh = _readMsgHeader(tail, cap);
      if (mh.totalLen < sizeOfMsgHeader || mh.totalLen > cap) {
        _storeTail(head);
        break;
      }
      final payloadLen = mh.totalLen - sizeOfMsgHeader;
      final buf = _readBytes(tail + sizeOfMsgHeader, payloadLen, cap);
      result.add((mh, buf));
      tail += mh.totalLen;
      count++;
    }
    _storeTail(tail);
    return result;
  }

  static const sizeOfMsgHeader = 4 + 2 + 2 + 8 + 8;

  static const _offsetTail = 24;

  void _storeTail(int v) {
    final p = m.hdr.cast<Uint8>();
    final view = p.elementAt(_offsetTail).cast<Uint64>();
    view.value = v;
  }

  MsgHeaderDart _readMsgHeader(int off, int cap) {
    final b = _readBytes(off, sizeOfMsgHeader, cap);
    final bd = ByteData.sublistView(b);
    final total = bd.getUint32(0, Endian.little);
    final type  = bd.getUint16(4, Endian.little);
    final flags = bd.getUint16(6, Endian.little);
    final id    = bd.getUint64(8, Endian.little);
    final ts    = bd.getUint64(16, Endian.little);
    return MsgHeaderDart(total, type, flags, id, ts);
  }

  Uint8List _readBytes(int off, int len, int cap) {
    final p = off % cap;
    final first = (len < (cap - p)) ? len : (cap - p);
    final out = Uint8List(len);
    final data = m.data;
    out.setAll(0, data.elementAt(p).asTypedList(first));
    if (first < len) {
      out.setAll(first, data.asTypedList(len - first));
    }
    return out;
  }
}



class RingWriter {
  final MappedRing m;
  RingWriter(this.m);

  int _align8(int x) => (x + 7) & ~7;

  // (iguais ao C++)
  static const _offsetHead    = 16;
  static const _offsetTail    = 24;
  static const _offsetDropped = 32;
  static const _offsetFlags   = 40;

  bool write(int type, int flags, int id, int tsNs, Uint8List payload) {
    final hdr = m.hdr.ref;
    final cap = m.cap;

    final msgLen = RingReader.sizeOfMsgHeader + payload.length;
    final total  = _align8(msgLen);

    final head = hdr.head;
    final tail = hdr.tail;
    final used = head - tail;
    final free = cap - used;

    if (free < total) {
      final pDropped =
      m.hdr.cast<Uint8>().elementAt(_offsetDropped).cast<Uint64>();
      pDropped.value = pDropped.value + 1;
      return false;
    }

    final h = ByteData(RingReader.sizeOfMsgHeader);
    h.setUint32(0, total, Endian.little);
    h.setUint16(4, type, Endian.little);
    h.setUint16(6, flags, Endian.little);
    h.setUint64(8, id, Endian.little);
    h.setUint64(16, tsNs, Endian.little);

    _copyIn(head, h.buffer.asUint8List());
    if (payload.isNotEmpty) {
      _copyIn(head + RingReader.sizeOfMsgHeader, payload);
    }

    final pad = total - msgLen;
    if (pad > 0) {
      final zeros = Uint8List(pad);
      _copyIn(head + msgLen, zeros);
    }

    final pHead =
    m.hdr.cast<Uint8>().elementAt(_offsetHead).cast<Uint64>();
    pHead.value = head + total;

    return true;
  }

  void _copyIn(int off, Uint8List src) {
    final cap = m.cap;
    final p = off % cap;
    final first = (src.length < (cap - p)) ? src.length : (cap - p);
    final span = m.data.elementAt(p).asTypedList(first);
    span.setAll(0, src.sublist(0, first));
    if (first < src.length) {
      m.data.asTypedList(src.length - first)
          .setAll(0, src.sublist(first));
    }
  }
}


class MsgHeaderDart {
  final int totalLen, type, flags;
  final int id;
  final int tsNs;
  MsgHeaderDart(this.totalLen, this.type, this.flags, this.id, this.tsNs);
}

abstract class TDataJson {
  String toJsonString();
}



class IpcController extends ChangeNotifier {
  late final RingReader fromNative;
  late final RingWriter toNative;
  final String toDartName;
  final String toNativeName;
  Timer? _poll;
  Duration readInterval;

  IpcController({
    required this.toDartName,
    required this.toNativeName,
    this.readInterval = const Duration(milliseconds: 5),
    this.maxReceivedHistory = 200,
  });

  int maxReceivedHistory;

  dynamic dataReceived;

  List<dynamic> receivedMessages = [];

  Future<void> init() async {
    final mOut = MappedRing.open(toDartName);
    final mIn  = MappedRing.open(toNativeName);
    fromNative = RingReader(mOut);
    toNative   = RingWriter(mIn);

    _poll = Timer.periodic(readInterval, (_) {
      final batch = fromNative.readBatch(5000);
      for (final (meta, bytes) in batch) {
        _onMessage(meta, bytes);
      }
    });
  }

  @override
  void dispose() {
    super.dispose();
    _poll?.cancel();
    fromNative.m.close();
    toNative.m.close();
  }

  void _onMessage(MsgHeaderDart meta, Uint8List bytes) {
    try {
      // Remove padding de zeros do final
      var len = bytes.length;
      while (len > 0 && bytes[len - 1] == 0) {
        len--;
      }
      if (len == 0) {
        return;
      }

      final s = utf8.decode(bytes.sublist(0, len));

      dataReceived = s;
      receivedMessages.add(s);
      if (receivedMessages.length > maxReceivedHistory) {
        receivedMessages.removeAt(0);
      }

      notifyListeners();
    } catch (e, st) {
      debugPrint('Error decoding message: $e\n$st');
    }
  }

  void sendJson(TDataJson obj) {
    final s = obj.toJsonString();
    var type = 1; // default
    toNative.write(type, 0, _nextId(), _tsNs(), Uint8List.fromList(utf8.encode(s)));
  }

  int _counter = 0;
  int _nextId() => ++_counter;
  int _tsNs() => DateTime.now().microsecondsSinceEpoch * 1000;
}