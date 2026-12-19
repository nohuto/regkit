regkit_add_library(regkit_records
    escaped_fields.cpp
)
target_link_libraries(regkit_records PRIVATE win32ui::win32ui)
