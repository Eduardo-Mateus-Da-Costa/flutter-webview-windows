import 'dart:ffi';
import 'package:ffi/ffi.dart';

/// kernel32.dll
final DynamicLibrary _kernel32 = DynamicLibrary.open('kernel32.dll');

/// Constantes
const int FILE_MAP_ALL_ACCESS = 0xF001F; // mesmo valor do Win32
const int FILE_MAP_READ = 0x0004;
const int FILE_MAP_WRITE = 0x0002;

/// typedefs nativos
typedef _OpenFileMappingWNative = IntPtr Function(
    Uint32 dwDesiredAccess,
    Int32 bInheritHandle,
    Pointer<Utf16> lpName,
    );
typedef _OpenFileMappingW = int Function(
    int dwDesiredAccess,
    int bInheritHandle,
    Pointer<Utf16> lpName,
    );

typedef _MapViewOfFileNative = Pointer<Void> Function(
    IntPtr hFileMappingObject,
    Uint32 dwDesiredAccess,
    Uint32 dwFileOffsetHigh,
    Uint32 dwFileOffsetLow,
    IntPtr dwNumberOfBytesToMap,
    );
typedef _MapViewOfFile = Pointer<Void> Function(
    int hFileMappingObject,
    int dwDesiredAccess,
    int dwFileOffsetHigh,
    int dwFileOffsetLow,
    int dwNumberOfBytesToMap,
    );

typedef _UnmapViewOfFileNative = Int32 Function(Pointer<Void> lpBaseAddress);
typedef _UnmapViewOfFile = int Function(Pointer<Void> lpBaseAddress);

typedef _CloseHandleNative = Int32 Function(IntPtr hObject);
typedef _CloseHandle = int Function(int hObject);

typedef _GetLastErrorNative = Uint32 Function();
typedef _GetLastError = int Function();

/// funções carregadas
final _OpenFileMappingW OpenFileMapping = _kernel32
    .lookupFunction<_OpenFileMappingWNative, _OpenFileMappingW>(
    'OpenFileMappingW');

final _MapViewOfFile MapViewOfFile = _kernel32
    .lookupFunction<_MapViewOfFileNative, _MapViewOfFile>('MapViewOfFile');

final _UnmapViewOfFile UnmapViewOfFile = _kernel32
    .lookupFunction<_UnmapViewOfFileNative, _UnmapViewOfFile>('UnmapViewOfFile');

final _CloseHandle CloseHandle =
_kernel32.lookupFunction<_CloseHandleNative, _CloseHandle>('CloseHandle');

final _GetLastError GetLastError =
_kernel32.lookupFunction<_GetLastErrorNative, _GetLastError>(
    'GetLastError');
