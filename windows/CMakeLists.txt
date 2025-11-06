#cmake_minimum_required(VERSION 3.15)
#
#if (POLICY CMP0135)
#  cmake_policy(SET CMP0135 NEW)
#endif()
#
#include(FetchContent)
#
#set(PROJECT_NAME "webview_windows")
#
#set(WIL_VERSION "1.0.220914.1")
#set(WEBVIEW_VERSION "1.0.1210.39")
#
#message(VERBOSE "CMake system version is ${CMAKE_SYSTEM_VERSION} (using SDK ${CMAKE_VS_WINDOWS_TARGET_PLATFORM_VERSION})")
#
#project(${PROJECT_NAME} LANGUAGES CXX)
#
## This value is used when generating builds using this plugin, so it must
## not be changed
#set(PLUGIN_NAME "webview_windows_plugin")
#
#set(NUGET_URL https://dist.nuget.org/win-x86-commandline/v5.10.0/nuget.exe)
#set(NUGET_SHA256 852b71cc8c8c2d40d09ea49d321ff56fd2397b9d6ea9f96e532530307bbbafd3)
#
#find_program(NUGET nuget)
#if(NOT NUGET)
#  message(NOTICE "Nuget is not installed.")
#  set(NUGET ${CMAKE_BINARY_DIR}/nuget.exe)
#  if (NOT EXISTS ${NUGET})
#    message(NOTICE "Attempting to download nuget.")
#    file(DOWNLOAD ${NUGET_URL} ${NUGET})
#  endif()
#
#  file(SHA256 ${NUGET} NUGET_DL_HASH)
#  if (NOT NUGET_DL_HASH STREQUAL NUGET_SHA256)
#    message(FATAL_ERROR "Integrity check for ${NUGET} failed.")
#  endif()
#endif()
#
#add_custom_target(${PROJECT_NAME}_DEPENDENCIES_DOWNLOAD ALL)
#add_custom_command(
#  TARGET ${PROJECT_NAME}_DEPENDENCIES_DOWNLOAD PRE_BUILD
#  COMMAND ${NUGET} install Microsoft.Windows.ImplementationLibrary -Version ${WIL_VERSION} -ExcludeVersion -OutputDirectory ${CMAKE_BINARY_DIR}/packages
#  COMMAND ${NUGET} install Microsoft.Web.WebView2 -Version ${WEBVIEW_VERSION} -ExcludeVersion -OutputDirectory ${CMAKE_BINARY_DIR}/packages
#  DEPENDS ${NUGET}
#)
#
#add_library(${PLUGIN_NAME} SHARED
#  "webview_windows_plugin.cc"
#  "webview_platform.cc"
#  "webview.cc"
#  "webview_host.cc"
#  "webview_bridge.cc"
#  "texture_bridge.cc"
#  "texture_bridge_gpu.cc"
#  "graphics_context.cc"
#  "util/direct3d11.interop.cc"
#  "util/rohelper.cc"
#  "util/string_converter.cc"
#  "util/cert_utils.cc"
#)
#
#
#FetchContent_Declare(
#        nlohmann_json
#        URL https://github.com/nlohmann/json/releases/download/v3.11.3/json.tar.xz
#)
#FetchContent_MakeAvailable(nlohmann_json)
#
#target_link_libraries(${PLUGIN_NAME} PRIVATE nlohmann_json::nlohmann_json)
#target_link_libraries(${PLUGIN_NAME} PRIVATE Crypt32 Cryptui)
#
#if(MSVC)
#  target_compile_options(${PLUGIN_NAME} PRIVATE "/await")
#endif()
#
#apply_standard_settings(${PLUGIN_NAME})
#target_compile_features(${PLUGIN_NAME} PUBLIC cxx_std_20) # For std::format support
#
#set_target_properties(${PLUGIN_NAME} PROPERTIES CXX_VISIBILITY_PRESET hidden)
#
#target_link_libraries(${PLUGIN_NAME} PRIVATE ${CMAKE_BINARY_DIR}/packages/Microsoft.Web.WebView2/build/native/Microsoft.Web.WebView2.targets)
#target_link_libraries(${PLUGIN_NAME} PRIVATE ${CMAKE_BINARY_DIR}/packages/Microsoft.Windows.ImplementationLibrary/build/native/Microsoft.Windows.ImplementationLibrary.targets)
#
#target_compile_definitions(${PLUGIN_NAME} PRIVATE FLUTTER_PLUGIN_IMPL)
#target_include_directories(${PLUGIN_NAME} INTERFACE
#  "${CMAKE_CURRENT_SOURCE_DIR}/include"
#)
#
#target_link_libraries(${PLUGIN_NAME} PRIVATE flutter flutter_wrapper_plugin)
#
#set(webview_windows_bundled_libraries
#  PARENT_SCOPE
#)


cmake_minimum_required(VERSION 3.18)
project(webview_windows_plugin LANGUAGES CXX)

# ===== Configs básicas =====
set(PLUGIN_NAME "webview_windows_plugin")

# Políticas (silencia aviso do FetchContent sobre timestamps)
if (POLICY CMP0135)
    cmake_policy(SET CMP0135 NEW)
endif()

set(CMAKE_CXX_STANDARD 20)
set(CMAKE_CXX_STANDARD_REQUIRED ON)

# ===== Fontes do plugin =====
add_library(${PLUGIN_NAME} SHARED
        webview_windows_plugin.cc
        webview_platform.cc
        webview_host.cc
        webview_bridge.cc
        webview.cc
        util/rohelper.cc
        graphics_context.cc
        texture_bridge.cc
        texture_bridge_gpu.cc
        util/direct3d11.interop.cc
        util/string_converter.cc
        util/cert_utils.cc
        memory/ipc_shared_memory.h
        memory/webview_message_data.h
        memory/ipc_manager.h
)

# Definições usadas pelos plugins Flutter
target_compile_definitions(${PLUGIN_NAME} PRIVATE FLUTTER_PLUGIN_IMPL)

target_include_directories(${PLUGIN_NAME} INTERFACE
  "${CMAKE_CURRENT_SOURCE_DIR}/include"
)

# Se precisar UNICODE explícito
target_compile_definitions(${PLUGIN_NAME} PRIVATE UNICODE _UNICODE)

# ===== Flutter toolchain (link ao wrapper) =====
# Essas libs são geradas pelo Flutter no projeto app e resolvidas na integração de plugins
# Não mude os nomes "flutter" e "flutter_wrapper_plugin"
target_link_libraries(${PLUGIN_NAME} PRIVATE flutter flutter_wrapper_plugin)

# ===== nlohmann_json (header-only) via FetchContent =====
include(FetchContent)
FetchContent_Declare(
        nlohmann_json
        URL https://github.com/nlohmann/json/releases/download/v3.11.3/json.tar.xz
        DOWNLOAD_EXTRACT_TIMESTAMP TRUE
)
FetchContent_MakeAvailable(nlohmann_json)
target_link_libraries(${PLUGIN_NAME} PRIVATE nlohmann_json::nlohmann_json)


# ===== Windows App SDK =====
target_link_libraries(${PLUGIN_NAME} PRIVATE WindowsApp)


# ===== WIL (Windows Implementation Library) =====
# Primeiro tentamos via NuGet (reprodutível). Se o layout mudar, caímos no fallback GitHub.
# Use uma versão estável conhecida do pacote NuGet. (Ajustável quando quiser atualizar.)
set(WIL_NUGET_VERSION 1.0.250325.1)
set(WIL_NUGET_URL "https://www.nuget.org/api/v2/package/Microsoft.Windows.ImplementationLibrary/${WIL_NUGET_VERSION}")

FetchContent_Declare(
        wilpkg
        URL ${WIL_NUGET_URL}
        DOWNLOAD_EXTRACT_TIMESTAMP TRUE
)
FetchContent_MakeAvailable(wilpkg)

# Descobrir onde está 'wil/com.h' dentro do nupkg extraído
find_path(WIL_INCLUDE_DIR
        NAMES wil/com.h
        HINTS
        "${wilpkg_SOURCE_DIR}"
        "${wilpkg_SOURCE_DIR}/include"
        "${wilpkg_SOURCE_DIR}/build/native/include"
        "${wilpkg_SOURCE_DIR}/build/native"
        NO_DEFAULT_PATH
)

# Fallback: baixa direto do GitHub se o pacote NuGet mudar de layout
if (NOT WIL_INCLUDE_DIR)
    message(STATUS "WIL include not found in NuGet layout, falling back to GitHub release...")
    # Escolha uma tag estável do WIL (ajustável)
    set(WIL_GH_TAG "v1.0.250325.1")
    FetchContent_Declare(
            wilgh
            URL https://github.com/microsoft/wil/archive/refs/tags/${WIL_GH_TAG}.zip
            DOWNLOAD_EXTRACT_TIMESTAMP TRUE
    )
    FetchContent_MakeAvailable(wilgh)
    set(WIL_INCLUDE_DIR "${wilgh_SOURCE_DIR}/include")
endif()

if (NOT EXISTS "${WIL_INCLUDE_DIR}/wil/com.h")
    message(FATAL_ERROR "Could not locate wil/com.h (WIL). Checked: ${WIL_INCLUDE_DIR}")
endif()

target_include_directories(${PLUGIN_NAME} PRIVATE "${WIL_INCLUDE_DIR}")

# ===== WebView2 SDK via NuGet (baixa no configure) =====
# Use uma versão RELEASE (não prerelease) estável. Troque aqui quando quiser atualizar.
# Procure sempre a última versão em https://www.nuget.org/packages/Microsoft.Web.WebView2/
set(WEBVIEW2_NUGET_VERSION 1.0.3485.44)

set(WEBVIEW2_NUGET_URL "https://www.nuget.org/api/v2/package/Microsoft.Web.WebView2/${WEBVIEW2_NUGET_VERSION}")
FetchContent_Declare(
        webview2sdk
        URL ${WEBVIEW2_NUGET_URL}
        DOWNLOAD_EXTRACT_TIMESTAMP TRUE
)
FetchContent_MakeAvailable(webview2sdk)

# Pastas extraídas do .nupkg
set(WEBVIEW2_ROOT         "${webview2sdk_SOURCE_DIR}/build/native")
set(WEBVIEW2_INCLUDE_DIR  "${WEBVIEW2_ROOT}/include")

if (CMAKE_SIZEOF_VOID_P EQUAL 8)
    set(WEBVIEW2_LIB_DIR "${WEBVIEW2_ROOT}/x64")
else()
    set(WEBVIEW2_LIB_DIR "${WEBVIEW2_ROOT}/x86")
endif()

# Inclui headers do WebView2
target_include_directories(${PLUGIN_NAME} PRIVATE "${WEBVIEW2_INCLUDE_DIR}")

# Linka com o loader estático quando existir (evita DLL ao lado do plugin)
if (EXISTS "${WEBVIEW2_LIB_DIR}/WebView2LoaderStatic.lib")
    target_link_libraries(${PLUGIN_NAME} PRIVATE "${WEBVIEW2_LIB_DIR}/WebView2LoaderStatic.lib")
else()
    target_link_libraries(${PLUGIN_NAME} PRIVATE "${WEBVIEW2_LIB_DIR}/WebView2Loader.lib")
endif()

# ===== Libs do Windows usadas pelas rotinas de certificado/UI (se aplicável) =====
# Pode manter mesmo que você ainda não use; não atrapalha.
target_link_libraries(${PLUGIN_NAME} PRIVATE Crypt32 Cryptui)

# ===== Exporta o símbolo de registro do plugin =====
# (padrão do template do Flutter para plugins Windows)
# Se o seu arquivo tem o nome diferente, ajuste aqui:
set_target_properties(${PLUGIN_NAME} PROPERTIES
        OUTPUT_NAME ${PLUGIN_NAME}
        RUNTIME_OUTPUT_DIRECTORY "${CMAKE_BINARY_DIR}/plugins/${PLUGIN_NAME}"
)

# ===== Otimizações e warnings razoáveis =====
if (MSVC)
    target_compile_options(${PLUGIN_NAME} PRIVATE /W4 /EHsc)
    # evita "fatal error C1128: número de seções do arquivo de objeto excedeu o máximo"
    target_compile_options(${PLUGIN_NAME} PRIVATE /bigobj)
endif()
