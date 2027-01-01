#pragma once
#include "geometry.h"

namespace sw {
Json analyze_envelope(const Json& records, const Box& overall, const Json& diagnostics = Json::object());
}
