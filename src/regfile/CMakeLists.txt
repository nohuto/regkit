regkit_add_library(regkit_regfile
    batch_script.cpp
    powershell_script.cpp
    reg_exe_syntax.cpp
    reg_file.cpp
    registry_transfer.cpp
    script_convert.cpp
)
target_link_libraries(regkit_regfile
    PUBLIC regkit_win32
    PRIVATE regkit_registry
)
