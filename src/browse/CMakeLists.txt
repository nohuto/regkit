regkit_add_library(regkit_browse
    browse_pane.cpp
    key_tree.cpp
    value_table.cpp
)
target_link_libraries(regkit_browse PRIVATE
    regkit_registry
    regkit_ui
    win32ui::win32ui
    comctl32
)
