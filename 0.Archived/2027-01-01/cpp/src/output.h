#pragma once

#include "solidworks_client.h"

#include <filesystem>
#include <string>

namespace sw {

std::string to_utf8(const std::wstring& value);
std::wstring to_wide(const std::string& value);

void write_json_atomic(const std::filesystem::path& path, const Json& value);
Json read_json(const std::filesystem::path& path);
Json make_debug(const ModelData& model, const Json& feature_data);
Json make_result(const ModelData& model, const Json& feature_data,
                 const std::filesystem::path& image_path,
                 const std::filesystem::path& debug_path);

} // namespace sw
