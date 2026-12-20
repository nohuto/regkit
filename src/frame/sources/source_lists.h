// Copyright (C) 2026 nohuto
// SPDX-License-Identifier: AGPL-3.0-or-later

#pragma once

#include <win32ui/system/worker.h>

#include <windows.h>

#include <cstdint>
#include <functional>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

namespace regkit
{

struct RegistryNode;

namespace browse
{
class Pane;
}

namespace defaults
{
struct Data;
}

namespace trace
{
struct Data;
struct Selection;
} // namespace trace

namespace frame
{

class SourceLists
{
  public:
    struct ActiveTrace
    {
        std::wstring label;
        std::wstring source_path;
        std::shared_ptr<const trace::Data> data;
        std::shared_ptr<const trace::Selection> selection;
    };

    struct ActiveDefault
    {
        std::wstring label;
        std::wstring source_path;
        std::shared_ptr<const defaults::Data> data;
        std::shared_ptr<const trace::Selection> selection;
    };

    struct BundledDefault
    {
        std::wstring group;
        std::wstring label;
        std::wstring path;
    };

    struct DefaultValueChoice
    {
        std::wstring label;
        std::weak_ptr<const defaults::Data> source;
        bool parsing = false;
        bool present = false;
        DWORD type = REG_NONE;
        std::vector<BYTE> data;
    };

    enum class Refresh
    {
        kNone,
        kAlreadyActive,
        kValues,
        kTreeAndValues,
        kValuesAndSettings,
        kTreeValuesAndSettings,
    };
    using ReportError = std::function<void(const std::wstring&, const std::wstring&)>;
    using RefreshFrame = std::function<void(Refresh)>;

    const std::vector<ActiveTrace>& traces() const
    {
        return active_traces_;
    }

    const std::vector<ActiveDefault>& defaults() const
    {
        return active_defaults_;
    }

    std::vector<ActiveDefault> SavedDefaults() const;

    bool traces_parsing() const
    {
        return !trace_parse_sessions_.empty();
    }

    bool defaults_parsing() const
    {
        return !default_parse_sessions_.empty();
    }

    const std::vector<BundledDefault>& bundled_defaults() const
    {
        return bundled_defaults_;
    }

    bool bundled_defaults_loaded() const
    {
        return bundled_defaults_loaded_;
    }

    void RefreshBundledDefaultsCache();
    Refresh LoadBundledTrace(HWND hwnd, const std::wstring& label);
    Refresh AddTraceFromFile(HWND hwnd, const std::wstring& label, const std::wstring& path);
    Refresh AddDefaultFromFile(HWND hwnd, const std::wstring& label, const std::wstring& path);
    Refresh RemoveTraceByPath(HWND hwnd, const std::wstring& path);
    Refresh RemoveTraceByLabel(HWND hwnd, const std::wstring& label);
    Refresh RemoveDefaultByPath(HWND hwnd, const std::wstring& path);
    Refresh ClearTrace(HWND hwnd);
    Refresh ClearDefaults(HWND hwnd);
    void SaveActiveTraces(HWND hwnd) const;

    void StartTraceLoadWorker(HWND hwnd, const std::wstring* edit, const ReportError& report_error);
    void StartDefaultLoadWorker(HWND hwnd, const std::wstring* edit, const ReportError& report_error);
    void ApplyLoad(UINT message, LPARAM lparam, HWND hwnd, const ReportError& report_error, const RefreshFrame& refresh_frame);
    Refresh ApplyParseBatch(UINT message, LPARAM lparam, HWND hwnd, const browse::Pane& browse);
    void StopParsing();
    void StopLoading();

    bool AllowTraceSimulation(const RegistryNode& node, bool show_simulated_keys) const;
    static std::wstring SourceLookupPath(const RegistryNode& node);
    static void CollectTraceChildren(const std::vector<ActiveTrace>& traces, const std::wstring& key_lower, const std::unordered_set<std::wstring>& existing_lower, std::vector<std::wstring>* out);
    std::vector<DefaultValueChoice> CollectDefaultChoices(const RegistryNode* node, const std::wstring& value_name, size_t limit, bool for_menu) const;

  private:
    template <typename Active>
    struct SourceLoadPayload : win32ui::PostedPayload
    {
        uint64_t generation = 0;
        std::vector<Active> sources;
        std::optional<std::vector<Active>> previous;
        std::vector<std::pair<std::wstring, std::wstring>> file_errors;
    };

    struct TraceParseSession
    {
        std::wstring label;
        std::wstring source_path;
        std::wstring source_lower;
        std::shared_ptr<trace::Data> data;
        win32ui::Session work;
        HWND dialog = nullptr;
        bool added_to_active = false;
        bool parsing_done = false;
    };

    struct DefaultParseSession
    {
        std::wstring source_path;
        std::wstring source_lower;
        std::shared_ptr<defaults::Data> data;
        win32ui::Session work;
        HWND dialog = nullptr;
        bool added_to_active = false;
        bool parsing_done = false;
    };

    static bool StartTraceParseThread(HWND hwnd, TraceParseSession* session);
    static bool StartDefaultParseThread(HWND hwnd, DefaultParseSession* session);
    static std::wstring ResolveBundledTracePath(std::wstring_view label);
    static std::wstring ResolveBundledDefaultPath(const std::wstring& label, const std::vector<BundledDefault>& catalog);
    static std::wstring ActiveTracesPath();
    static std::wstring ActiveDefaultsPath();
    static std::wstring TraceSettingsPath();
    bool LoadTraceSettings(std::wstring* content, std::unordered_map<std::wstring, trace::Selection>* selections, const ReportError& report_error);
    void SaveTraceSettings(HWND hwnd) const;
    void SaveActiveDefaults(HWND hwnd) const;

    std::vector<ActiveTrace> active_traces_;
    std::vector<ActiveDefault> active_defaults_;
    bool traces_unread_ = false;
    bool trace_settings_unread_ = false;
    bool defaults_unread_ = false;
    // a picker can save before startup results reach the ui thread
    std::wstring pending_traces_;
    std::wstring pending_trace_settings_;
    std::vector<ActiveDefault> pending_defaults_;
    win32ui::Session trace_load_session_;
    std::unordered_map<std::wstring, std::unique_ptr<TraceParseSession>> trace_parse_sessions_;
    win32ui::Session default_load_session_;
    std::unordered_map<std::wstring, std::unique_ptr<DefaultParseSession>> default_parse_sessions_;
    uint64_t last_trace_refresh_tick_ = 0;
    uint64_t last_default_refresh_tick_ = 0;
    bool bundled_defaults_loaded_ = false;
    std::vector<BundledDefault> bundled_defaults_;
};

} // namespace frame
} // namespace regkit
