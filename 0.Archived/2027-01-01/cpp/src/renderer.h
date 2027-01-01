#pragma once
#include "solidworks_client.h"
#include <array>
#include <filesystem>
#include <optional>
#include <vector>

namespace sw {
struct PixelRect { double left, top, right, bottom; };
struct RgbImage {
    int width = 0, height = 0;
    std::vector<std::array<unsigned char, 3>> pixels;
};
struct Projection {
    double scale = 0, center_x = 0, center_y = 0, raw_center_x = 0, raw_center_y = 0;
    std::array<double, 9> matrix{};
    std::array<double, 2> point(const Vec3& p) const;
};
std::optional<PixelRect> detect_model_bbox(const RgbImage& image);
std::optional<Projection> make_overlay_projection(const Box& overall, const std::vector<double>& matrix,
    const PixelRect& target, const std::optional<std::array<double, 4>>& projection_bounds);
Json render_board(const ModelData& model, const Json& envelope,
    const std::vector<ViewCapture>& views, const std::filesystem::path& output);
}
