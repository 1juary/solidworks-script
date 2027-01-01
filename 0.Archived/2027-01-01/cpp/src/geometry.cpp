#include "geometry.h"
#include <algorithm>

namespace sw {
Box normalize_box(Box b) {
    for (int i=0;i<3;++i) if (b[i] > b[i+3]) std::swap(b[i], b[i+3]);
    return b;
}
Box box_union(const Box& a, const Box& b) {
    return {std::min(a[0],b[0]),std::min(a[1],b[1]),std::min(a[2],b[2]),
            std::max(a[3],b[3]),std::max(a[4],b[4]),std::max(a[5],b[5])};
}
Vec3 box_lengths(const Box& b) {
    return {std::max(0.0,b[3]-b[0]),std::max(0.0,b[4]-b[1]),std::max(0.0,b[5]-b[2])};
}
std::array<Vec3,8> box_corners(const Box& b) {
    std::array<Vec3,8> out{};
    for (int i=0;i<8;++i) out[i] = {b[(i&1)?3:0],b[(i&2)?4:1],b[(i&4)?5:2]};
    return out;
}
Json make_geom_record(int index, const std::string& name, const Box& b, const Box& overall,
                      std::vector<int> members, const std::string& kind) {
    auto len=box_lengths(b), full=box_lengths(overall);
    double volume=len[0]*len[1]*len[2];
    double total=std::max(full[0]*full[1]*full[2],1e-9);
    if (members.empty()) members={index};
    std::sort(members.begin(),members.end());
    members.erase(std::unique(members.begin(),members.end()),members.end());
    Json lengths=Json::object(), center=Json::object(), area=Json::object(), span=Json::object();
    constexpr const char* axes[] = {"X","Y","Z"};
    for (int i=0;i<3;++i) {
        lengths[axes[i]]=len[i]; center[axes[i]]=0.5*(b[i]+b[i+3]);
        area[axes[i]]=len[(i+1)%3]*len[(i+2)%3];
        span[axes[i]]=len[i]/std::max(full[i],1e-9);
    }
    return {{"entity_index",index},{"name",name},{"box",b},{"lengths",lengths},
            {"center",center},{"bbox_volume",volume},{"bbox_volume_ratio",volume/total},
            {"cross_area",area},{"span_ratio",span},{"visible",true},{"record_kind",kind},
            {"member_entity_indices",members}};
}
}
