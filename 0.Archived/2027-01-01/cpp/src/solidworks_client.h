#pragma once
#include "geometry.h"
#include <filesystem>
#include <memory>
#include <optional>
#include <string>
#include <vector>

namespace sw {
struct ModelData {
    std::string title;
    int doc_type = 0;
    double mass_g = 0, volume_mm3 = 0;
    Box overall{};
    Json records = Json::array();
    Json diagnostics = Json::object();
};
struct ViewCapture {
    std::string name;
    std::filesystem::path path;
    std::vector<double> matrix;
    std::optional<std::array<double,4>> projection_bounds;
    std::string error;
};
class SolidWorksClient {
public:
    SolidWorksClient();
    ~SolidWorksClient();
    SolidWorksClient(const SolidWorksClient&) = delete;
    SolidWorksClient& operator=(const SolidWorksClient&) = delete;
    ModelData read_model();
    std::vector<ViewCapture> capture_views(const std::filesystem::path& directory);
private:
    struct Impl;
    std::unique_ptr<Impl> impl_;
};
}
