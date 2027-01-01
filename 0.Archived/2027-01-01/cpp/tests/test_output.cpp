#include "output.h"

#include <cassert>
#include <cmath>
#include <filesystem>
#include <fstream>
#include <iostream>
#include <limits>
#include <stdexcept>

namespace fs = std::filesystem;

static void expect(bool condition, const char* message) {
    if (!condition) throw std::runtime_error(message);
}

static sw::ModelData sample_model() {
    sw::ModelData model;
    model.title = u8"测试模型";
    model.doc_type = 1;
    model.mass_g = 12.5;
    model.volume_mm3 = 42.25;
    model.overall = {1, 2, 3, 24.456, 23.123, 21.006};
    return model;
}

static sw::Json sample_envelope() {
    return {
        {"envelope_mode", "entity_event_envelope"},
        {"feature_axis", "X"},
        {"primary_display_axis", "X"},
        {"extraction_mode", "visible_body"},
        {"body_count", 2},
        {"entity_count", 2},
        {"logical_entity_count", 1},
        {"contributor_entity_count", 2},
        {"contributor_entity_indices", {1, 2}},
        {"core_debug", {{"axis", "X"}}},
        {"axis_analysis", {
            {"X", {{"score", 4.12345678}, {"candidate_events", {1, 10, 24.456}},
                   {"events", {1, 10, 24.456}}, {"segments", {{{"length", 9.1256}}, {{"length", 14.3304}}}},
                   {"steps", {{{"position", 10.1236}}}}, {"boundaries", {1, 10, 24.456}}}},
            {"Y", {{"segments", sw::Json::array()}, {"steps", sw::Json::array()}}},
            {"Z", {{"segments", sw::Json::array()}, {"steps", sw::Json::array()}}}
        }},
        {"entity_records", {{{"entity_index", 1}, {"name", u8"实体一"}, {"box", {1, 2, 3, 10, 11, 12}},
                              {"lengths", {{"X", 9.0}}}, {"cross_area", {{"X", 81.0}}}}}},
        {"logical_entity_records", {{{"entity_index", 1}, {"member_entity_indices", {1, 2}},
                                      {"box", {1, 2, 3, 24.456, 23.123, 21.006}}}}},
        {"grid_cells", {{{"box", {1, 2, 3, 10, 11, 12}}}}},
        {"geometry_diagnostics", {{"fallback_reason", nullptr}}},
        {"view_projection_bounds", sw::Json::object()},
        {"overlay_diagnostics", sw::Json::object()}
    };
}

int main() {
    try {
        const auto root = fs::temp_directory_path() / fs::u8path(u8"sw_output_测试");
        fs::create_directories(root);
        const auto target = root / fs::u8path(u8"结果_模型.json");
        const sw::Json payload = {{"title", u8"测试模型"}, {"note", u8"台阶与包络"}};
        sw::write_json_atomic(target, payload);
        expect(sw::read_json(target) == payload, "UTF-8 path/content round trip");

        bool failed = false;
        try {
            sw::write_json_atomic(target, {{"bad", std::numeric_limits<double>::infinity()}});
        } catch (const std::exception&) { failed = true; }
        expect(failed, "non-finite payload rejected");
        expect(sw::read_json(target) == payload, "failed write preserves old file");
        for (const auto& entry : fs::directory_iterator(root))
            expect(entry.path() == target, "failed write cleans temporary file");

        auto model = sample_model();
        auto envelope = sample_envelope();
        auto debug = sw::make_debug(model, envelope);
        expect(debug.at("algorithm") == "SAFE_ENVELOPE_V8", "debug algorithm");
        expect(debug.at("visible_entity_count") == 2, "debug count");
        expect(debug.at("visible_entities").at(0).at("name") == u8"实体一", "debug entity name");
        expect(debug.at("logical_entities").at(0).at("member_body_indices") == sw::Json({1, 2}), "logical members");
        expect(debug.at("axis_analysis").at("X").at("significant_steps").size() == 1, "axis steps");
        expect(debug.at("axis_analysis").at("X").at("score") == 4.12346, "debug floats round to 5 places");
        expect(debug.at("grid_cell_count") == 1, "grid count");
        expect(debug.at("feature_data") == envelope, "full envelope available for replay");

        const auto image = root / fs::u8path(u8"九宫格.png");
        const auto debug_path = root / fs::u8path(u8"诊断.json");
        auto result = sw::make_result(model, envelope, image, debug_path);
        expect(result.at("status") == "success", "result status");
        expect(result.at("title") == model.title, "result title");
        expect(result.at("dim_X") == 23.46, "dimensions round to 2 places");
        expect(result.at("dim_Y") == 21.12, "Y dimension");
        expect(result.at("dim_Z") == 18.01, "Z dimension");
        expect(result.at("script_version") == "CPP_V1_SAFE_ENVELOPE_9GRID", "C++ version");
        expect(result.at("axis_analysis").at("X").at("segment_lengths_mm") == sw::Json({9.126, 14.33}), "segment summary");
        expect(result.at("axis_analysis").at("X").at("step_positions_mm") == sw::Json({10.124}), "step summary");
        expect(result.at("combined_image") == image.u8string(), "image path UTF-8");
        expect(result.at("debug_json") == debug_path.u8string(), "debug path UTF-8");
        expect(sw::to_utf8(sw::to_wide(u8"台阶与包络")) == u8"台阶与包络", "UTF conversion round trip");

        fs::remove(target);
        fs::remove(root);
        std::cout << "output tests passed\n";
    } catch (const std::exception& error) {
        std::cerr << "output tests failed: " << error.what() << '\n';
        return 1;
    }
}
