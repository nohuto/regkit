regkit_add_library(regkit_changes
    change_history.cpp
    key_snapshot.cpp
    undo_stack.cpp
    value_comments.cpp
)
target_link_libraries(regkit_changes
    PUBLIC regkit_win32
    PRIVATE regkit_records regkit_registry
)
