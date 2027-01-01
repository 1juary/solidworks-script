#include "envelope.h"
#include <cmath>
#include <fstream>
#include <iostream>
#include <stdexcept>
#include <string>

using sw::Box;
using sw::Json;

static void equal_json(const Json& got, const Json& expected, const std::string& path) {
    if (got.is_number() && expected.is_number()) {
        double a = got.get<double>(), b = expected.get<double>();
        if (std::abs(a-b) > 1e-7 * std::max({1.0, std::abs(a), std::abs(b)}))
            throw std::runtime_error(path + ": " + got.dump() + " != " + expected.dump());
        return;
    }
    if (got.type() != expected.type())
        throw std::runtime_error(path + ": type mismatch " + got.dump() + " != " + expected.dump());
    if (expected.is_object()) {
        if (got.size() != expected.size())
            throw std::runtime_error(path + ": object size mismatch: " + got.dump(2));
        for (auto it=expected.begin(); it!=expected.end(); ++it) {
            if (!got.contains(it.key())) throw std::runtime_error(path + ": missing " + it.key());
            equal_json(got.at(it.key()), it.value(), path + "." + it.key());
        }
    } else if (expected.is_array()) {
        if (got.size() != expected.size())
            throw std::runtime_error(path + ": array size mismatch: " + got.dump());
        for (size_t i=0;i<expected.size();++i) equal_json(got[i], expected[i], path+"["+std::to_string(i)+"]");
    } else if (got != expected) {
        throw std::runtime_error(path + ": " + got.dump() + " != " + expected.dump());
    }
}

int main(int argc, char** argv) {
    try {
        if (argc != 2) throw std::runtime_error("fixture directory required");
        for (const char* name : {"single", "split", "stepped", "minor", "zero_thickness", "four_steps", "empty", "partial_read", "extent_mismatch"}) {
            std::ifstream in(std::string(argv[1])+"/"+name+".json");
            if (!in) throw std::runtime_error(std::string("missing fixture ")+name);
            Json fixture; in >> fixture;
            Box overall = fixture.at("overall").get<Box>();
            Json records=Json::array();
            for (const Json& body : fixture.at("bodies"))
                records.push_back(sw::make_geom_record(body.at("index"), body.value("name", ""), body.at("box").get<Box>(), overall));
            Json got=sw::analyze_envelope(records, overall, fixture.value("diagnostics", Json::object()));
            equal_json(got, fixture.at("expected"), name);
            std::cout << "PASS " << name << '\n';
        }
    } catch (const std::exception& e) {
        std::cerr << "FAIL " << e.what() << '\n';
        return 1;
    }
}
