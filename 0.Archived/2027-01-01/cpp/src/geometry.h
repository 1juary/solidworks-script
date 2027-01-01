#pragma once
#include <array>
#include <string>
#include <vector>
#include <nlohmann/json.hpp>

namespace sw {
using Json = nlohmann::json;
using Box = std::array<double, 6>;
using Vec3 = std::array<double, 3>;
Box normalize_box(Box box);
Box box_union(const Box& a, const Box& b);
Vec3 box_lengths(const Box& box);
std::array<Vec3, 8> box_corners(const Box& box);
Json make_geom_record(int index, const std::string& name, const Box& box, const Box& overall,
                      std::vector<int> members = {}, const std::string& kind = "body");
}
