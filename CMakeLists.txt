cmake_minimum_required(VERSION 3.30)
project(RegKit VERSION 1.3.0 LANGUAGES C CXX)

set(CMAKE_CXX_SCAN_FOR_MODULES OFF)
set(CMAKE_MSVC_RUNTIME_LIBRARY "MultiThreaded$<$<CONFIG:Debug>:Debug>")
set(CMAKE_MSVC_DEBUG_INFORMATION_FORMAT ProgramDatabase)

string(TOLOWER "${CMAKE_CXX_COMPILER_ARCHITECTURE_ID}" REGKIT_OFFREG_ARCH)
if (NOT REGKIT_OFFREG_ARCH MATCHES "^(x86|x64)$")
    message(FATAL_ERROR "RegKit requires the x86 or x64 Offreg redistributable.")
endif()

include(FetchContent)
FetchContent_Declare(win32ui
    GIT_REPOSITORY https://github.com/nohuto/win32-ui.git
    GIT_TAG 8c0b76a5867b368c1eba870989d8236601bb0548
    EXCLUDE_FROM_ALL
)
FetchContent_MakeAvailable(win32ui)

win32ui_app_settings(regkit_compile_settings
    _WIN32_WINNT=0x0600
    WINVER=0x0600
    REGKIT_VERSION_TEXT=L"${PROJECT_VERSION}"
)

include(cmake/RegKitTarget.cmake)
include(cmake/VerifyTargetGraph.cmake)

add_subdirectory(redist/pcre2)
set(REGKIT_LAYERS win32 records work ui registry regfile search trace defaults changes workspace browse dialogs frame cli launch)
add_subdirectory(src)

add_executable(RegKit WIN32
    src/launch/program.cpp
    resources/app.rc
)
if (MSVC)
    target_link_options(RegKit PRIVATE "/MANIFEST:NO")
    if (NOT CMAKE_CXX_FLAGS MATCHES "/fsanitize=address")
        target_link_options(RegKit PRIVATE "/DEPENDENTLOADFLAG:0x800")
    else()
        cmake_path(GET CMAKE_CXX_COMPILER PARENT_PATH msvc_bin)
        file(GENERATE OUTPUT "${PROJECT_BINARY_DIR}/run-asan.bat"
            CONTENT "@echo off\nsetlocal\nrem relative paths use the build directory\npushd \"%~dp0\" || exit /b 1\nset \"PATH=$<SHELL_PATH:${msvc_bin}>;%PATH%\"\n%*\npopd & exit /b %errorlevel%\n"
            NEWLINE_STYLE CRLF
        )
    endif()
endif()
target_compile_definitions(RegKit PRIVATE
    REGKIT_VERSION_MAJOR=${PROJECT_VERSION_MAJOR}
    REGKIT_VERSION_MINOR=${PROJECT_VERSION_MINOR}
    REGKIT_VERSION_PATCH=${PROJECT_VERSION_PATCH}
    REGKIT_VERSION_STRING="${PROJECT_VERSION}"
)
target_include_directories(RegKit PRIVATE "${PROJECT_SOURCE_DIR}/resources")
target_link_libraries(RegKit PRIVATE
    regkit_compile_settings
    regkit_frame
    regkit_cli
    regkit_workspace
    regkit_regfile
    regkit_registry
    regkit_ui
    regkit_win32
)
set_target_properties(RegKit PROPERTIES OUTPUT_NAME "regkit")
set_property(TARGET RegKit PROPERTY INTERPROCEDURAL_OPTIMIZATION_RELEASE TRUE)

set(REGKIT_OFFREG_DLL "${PROJECT_SOURCE_DIR}/redist/offreg/${REGKIT_OFFREG_ARCH}/offreg.dll")
if (NOT EXISTS "${REGKIT_OFFREG_DLL}")
    message(FATAL_ERROR "Missing ${REGKIT_OFFREG_DLL}. Offline Registry requires the Microsoft offreg.dll redistributable for this architecture.")
endif()

add_custom_target(regkit_assets
    COMMAND ${CMAKE_COMMAND} "-Doutput=$<TARGET_FILE_DIR:RegKit>/assets" -P "${PROJECT_SOURCE_DIR}/cmake/StageAssets.cmake"
    COMMAND ${CMAKE_COMMAND} -E copy_if_different
        "${REGKIT_OFFREG_DLL}"
        "$<TARGET_FILE_DIR:RegKit>/offreg.dll"
    COMMAND ${CMAKE_COMMAND} -E copy_if_different
        "${PROJECT_SOURCE_DIR}/redist/pcre2/LICENCE.md"
        "$<TARGET_FILE_DIR:RegKit>/licences/PCRE2-LICENCE.md"
    WORKING_DIRECTORY "${PROJECT_SOURCE_DIR}/assets"
    VERBATIM
)
add_dependencies(RegKit regkit_assets)

regkit_verify_layers(${REGKIT_LAYERS})
