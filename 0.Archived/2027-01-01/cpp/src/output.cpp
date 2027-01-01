#include "output.h"

#include <windows.h>

#include <atomic>
#include <cmath>
#include <cstdint>
#include <limits>
#include <stdexcept>
#include <string>
#include <utility>

namespace sw {
namespace {

std::runtime_error win_error(const char* action, DWORD code = GetLastError()) {
    return std::runtime_error(std::string(action) + " (Win32 error " + std::to_string(code) + ")");
}

double rounded(double value, int places) {
    const double scale = std::pow(10.0, places);
    return std::round(value * scale) / scale;
}

Json field(const Json& object, const char* name, Json fallback = nullptr) {
    if (!object.is_object()) return fallback;
    auto found = object.find(name);
    return found == object.end() ? fallback : *found;
}

Json array_field(const Json& object, const char* name) {
    Json value = field(object, name, Json::array());
    return value.is_array() ? value : Json::array();
}

Json object_field(const Json& object, const char* name) {
    Json value = field(object, name, Json::object());
    return value.is_object() ? value : Json::object();
}

Json clean(const Json& value) {
    if (value.is_number_float()) {
        const double n = value.get<double>();
        if (!std::isfinite(n)) throw std::invalid_argument("JSON contains a non-finite number");
        return rounded(n, 5);
    }
    if (value.is_array()) {
        Json output = Json::array();
        for (const auto& item : value) output.push_back(clean(item));
        return output;
    }
    if (value.is_object()) {
        Json output = Json::object();
        for (auto item = value.begin(); item != value.end(); ++item) output[item.key()] = clean(item.value());
        return output;
    }
    return value;
}

void reject_nonfinite(const Json& value) {
    if (value.is_number_float() && !std::isfinite(value.get<double>()))
        throw std::invalid_argument("JSON contains a non-finite number");
    if (value.is_array()) for (const auto& item : value) reject_nonfinite(item);
    if (value.is_object()) for (auto item = value.begin(); item != value.end(); ++item) reject_nonfinite(item.value());
}

Json overall_dimensions(const Box& box, int places) {
    return {{"X", rounded(box[3] - box[0], places)},
            {"Y", rounded(box[4] - box[1], places)},
            {"Z", rounded(box[5] - box[2], places)}};
}

std::string path_utf8(const std::filesystem::path& path) {
    return path.u8string();
}

} // namespace

std::wstring to_wide(const std::string& value) {
    if (value.empty()) return {};
    if (value.size() > static_cast<size_t>(std::numeric_limits<int>::max()))
        throw std::length_error("UTF-8 string too large");
    const int count = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, value.data(),
                                         static_cast<int>(value.size()), nullptr, 0);
    if (!count) throw win_error("UTF-8 conversion failed");
    std::wstring output(static_cast<size_t>(count), L'\0');
    if (!MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, value.data(),
                             static_cast<int>(value.size()), output.data(), count))
        throw win_error("UTF-8 conversion failed");
    return output;
}

std::string to_utf8(const std::wstring& value) {
    if (value.empty()) return {};
    if (value.size() > static_cast<size_t>(std::numeric_limits<int>::max()))
        throw std::length_error("wide string too large");
    const int count = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, value.data(),
                                         static_cast<int>(value.size()), nullptr, 0, nullptr, nullptr);
    if (!count) throw win_error("wide conversion failed");
    std::string output(static_cast<size_t>(count), '\0');
    if (!WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, value.data(),
                             static_cast<int>(value.size()), output.data(), count, nullptr, nullptr))
        throw win_error("wide conversion failed");
    return output;
}

void write_json_atomic(const std::filesystem::path& path, const Json& value) {
    reject_nonfinite(value);
    const std::string bytes = value.dump(2, ' ', false, Json::error_handler_t::strict) + "\n";
    const auto absolute = std::filesystem::absolute(path);
    const auto parent = absolute.parent_path();
    static std::atomic<unsigned long> sequence{0};
    std::filesystem::path temporary;
    HANDLE file = INVALID_HANDLE_VALUE;
    for (int attempt = 0; attempt < 32; ++attempt) {
        temporary = parent / (L".sw_json_" + std::to_wstring(GetCurrentProcessId()) + L"_" +
                              std::to_wstring(GetTickCount64()) + L"_" +
                              std::to_wstring(sequence.fetch_add(1)) + L".tmp");
        file = CreateFileW(temporary.c_str(), GENERIC_WRITE, 0, nullptr, CREATE_NEW,
                           FILE_ATTRIBUTE_NORMAL, nullptr);
        if (file != INVALID_HANDLE_VALUE) break;
        if (GetLastError() != ERROR_FILE_EXISTS && GetLastError() != ERROR_ALREADY_EXISTS)
            throw win_error("cannot create temporary JSON file");
    }
    if (file == INVALID_HANDLE_VALUE) throw std::runtime_error("cannot allocate temporary JSON filename");
    try {
        size_t offset = 0;
        while (offset < bytes.size()) {
            const auto amount = static_cast<DWORD>(std::min<size_t>(bytes.size() - offset, 1u << 20));
            DWORD written = 0;
            if (!WriteFile(file, bytes.data() + offset, amount, &written, nullptr) || written == 0)
                throw win_error("cannot write JSON file");
            offset += written;
        }
        if (!FlushFileBuffers(file)) throw win_error("cannot flush JSON file");
        if (!CloseHandle(file)) {
            file = INVALID_HANDLE_VALUE;
            throw win_error("cannot close JSON file");
        }
        file = INVALID_HANDLE_VALUE;
        if (!MoveFileExW(temporary.c_str(), absolute.c_str(),
                         MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH))
            throw win_error("cannot replace JSON file");
    } catch (...) {
        if (file != INVALID_HANDLE_VALUE) CloseHandle(file);
        DeleteFileW(temporary.c_str());
        throw;
    }
}

Json read_json(const std::filesystem::path& path) {
    HANDLE file = CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                              nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (file == INVALID_HANDLE_VALUE) throw win_error("cannot open JSON file");
    std::string bytes;
    try {
        char chunk[65536];
        DWORD count = 0;
        do {
            if (!ReadFile(file, chunk, sizeof(chunk), &count, nullptr)) throw win_error("cannot read JSON file");
            bytes.append(chunk, count);
        } while (count != 0);
        CloseHandle(file);
    } catch (...) {
        CloseHandle(file);
        throw;
    }
    return Json::parse(bytes);
}

Json make_debug(const ModelData& model, const Json& feature_data) {
    Json entities = Json::array();
    for (const auto& record : array_field(feature_data, "entity_records")) {
        entities.push_back({
            {"entity_index", field(record, "entity_index")},
            {"name", field(record, "name", "")},
            {"body_type", field(record, "body_type", "unknown")},
            {"box_source", field(record, "box_source", "unknown")},
            {"approximate_box_mm", clean(field(record, "approximate_box_mm"))},
            {"visible", true},
            {"box_mm", clean(field(record, "box"))},
            {"lengths_mm", clean(field(record, "lengths"))},
            {"cross_area_mm2", clean(field(record, "cross_area"))},
            {"span_ratio", clean(field(record, "span_ratio"))}
        });
    }
    Json logical_entities = Json::array();
    for (const auto& record : array_field(feature_data, "logical_entity_records")) {
        const Json members = array_field(record, "member_entity_indices");
        logical_entities.push_back({
            {"logical_entity_index", field(record, "entity_index")},
            {"source_body_count", field(record, "source_body_count", members.size())},
            {"member_body_indices", members},
            {"box_mm", clean(field(record, "box"))},
            {"lengths_mm", clean(field(record, "lengths"))},
            {"merge_history", clean(array_field(record, "merge_history"))}
        });
    }
    Json axes = Json::object();
    for (auto item = object_field(feature_data, "axis_analysis").begin();
         item != object_field(feature_data, "axis_analysis").end(); ++item) {
        // Iterators must refer to one persistent object; populated below instead.
    }
    const Json axis_input = object_field(feature_data, "axis_analysis");
    for (auto item = axis_input.begin(); item != axis_input.end(); ++item) {
        const Json& data = item.value();
        axes[item.key()] = {
            {"score", clean(field(data, "score", 0.0))},
            {"candidate_events_mm", clean(array_field(data, "candidate_events"))},
            {"validated_events_mm", clean(array_field(data, "events"))},
            {"suppressed_seam_count", field(data, "suppressed_seam_count", 0)},
            {"event_validation", clean(array_field(data, "event_validation"))},
            {"segments", clean(array_field(data, "segments"))},
            {"significant_steps", clean(array_field(data, "steps"))},
            {"dimension_boundaries_mm", clean(array_field(data, "boundaries"))},
            {"analysis_entity_indices", clean(array_field(data, "analysis_entity_indices"))},
            {"attributed_feature_entity_indices", clean(array_field(data, "attributed_feature_entity_indices"))}
        };
    }
    Json output = {
        {"title", model.title},
        {"algorithm", "SAFE_ENVELOPE_V8"},
        {"envelope_mode", field(feature_data, "envelope_mode")},
        {"geometry_diagnostics", clean(object_field(feature_data, "geometry_diagnostics"))},
        {"overlay_registration", "visible_geometry_projection_bounds_uniform_scale"},
        {"view_projection_bounds_mm", clean(object_field(feature_data, "view_projection_bounds"))},
        {"overlay_diagnostics", clean(object_field(feature_data, "overlay_diagnostics"))},
        {"principle", "Visible Body -> Logical Entity -> Core Envelope -> feature-axis attribution -> outer-envelope validation -> step support-area filter -> max 3 segments/axis"},
        {"overall_box_mm", clean(model.overall)},
        {"overall_dimensions_mm", overall_dimensions(model.overall, 5)},
        {"visible_entity_count", field(feature_data, "entity_count", 0)},
        {"logical_entity_count", field(feature_data, "logical_entity_count", 0)},
        {"logical_entities", logical_entities},
        {"contributor_entity_count", field(feature_data, "contributor_entity_count", 0)},
        {"contributor_entity_indices", array_field(feature_data, "contributor_entity_indices")},
        {"core_envelope", clean(object_field(feature_data, "core_debug"))},
        {"feature_axis_attribution", clean(object_field(feature_data, "feature_axis_attribution"))},
        {"feature_entities_by_axis", clean(object_field(feature_data, "feature_entities_by_axis"))},
        {"primary_display_axis", field(feature_data, "primary_display_axis")},
        {"axis_analysis", axes},
        {"visible_entities", entities},
        {"grid_bounds_mm", clean(object_field(feature_data, "grid_bounds"))},
        {"grid_cell_count", array_field(feature_data, "grid_cells").size()},
        {"config", clean(object_field(feature_data, "config"))},
        {"feature_data", feature_data}
    };
    return output;
}

Json make_result(const ModelData& model, const Json& feature_data,
                 const std::filesystem::path& image_path,
                 const std::filesystem::path& debug_path) {
    const Json dimensions = overall_dimensions(model.overall, 2);
    const Json analyses = object_field(feature_data, "axis_analysis");
    Json axis_summary = Json::object();
    for (const char* axis : {"X", "Y", "Z"}) {
        const Json data = object_field(analyses, axis);
        const Json segments = array_field(data, "segments");
        const Json steps = array_field(data, "steps");
        Json lengths = Json::array(), positions = Json::array();
        for (const auto& segment : segments) lengths.push_back(rounded(field(segment, "length", 0.0).get<double>(), 3));
        for (const auto& step : steps) positions.push_back(rounded(field(step, "position", 0.0).get<double>(), 3));
        axis_summary[axis] = {{"segment_count", segments.size()}, {"step_count", steps.size()},
                              {"segment_lengths_mm", lengths}, {"step_positions_mm", positions}};
    }
    return {
        {"status", "success"}, {"title", model.title},
        {"mass_g", model.mass_g}, {"volume_mm3", model.volume_mm3},
        {"dim_X", dimensions["X"]}, {"dim_Y", dimensions["Y"]}, {"dim_Z", dimensions["Z"]},
        {"feature_axis", field(feature_data, "feature_axis")},
        {"feature_extraction_mode", field(feature_data, "extraction_mode", "")},
        {"script_version", "CPP_V1_SAFE_ENVELOPE_9GRID"},
        {"envelope_mode", field(feature_data, "envelope_mode")},
        {"fallback_reason", field(object_field(feature_data, "geometry_diagnostics"), "fallback_reason")},
        {"body_count", field(feature_data, "body_count", 0)},
        {"contributor_entity_count", field(feature_data, "contributor_entity_count", 0)},
        {"axis_analysis", axis_summary},
        {"combined_image", path_utf8(image_path)},
        {"debug_json", path_utf8(debug_path)}
    };
}

} // namespace sw
