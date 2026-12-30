regkit_add_library(regkit_ui
    autocomplete.cpp
    feedback.cpp
)
target_include_directories(regkit_ui PRIVATE
    "${PROJECT_SOURCE_DIR}/resources"
)
target_link_libraries(regkit_ui PUBLIC regkit_win32)
