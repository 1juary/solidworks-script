#include "renderer.h"
#include <cassert>
#include <cmath>
#include <filesystem>
#include <iostream>

using namespace sw;
static bool near(double a, double b, double e=1e-5) { return std::abs(a-b) < e; }

int main() {
    RgbImage image;
    image.width=200; image.height=150;
    image.pixels.assign(200*150, {255,255,255});
    for (int y=40;y<100;++y) for(int x=60;x<130;++x) image.pixels[y*200+x]={140,145,150};
    for (int x=4;x<12;++x) image.pixels[130*200+x]={0,0,180};
    auto bbox=detect_model_bbox(image);
    assert(bbox);
    assert(bbox->left > 50 && bbox->left < 65);
    assert(bbox->right > 125 && bbox->right < 140);
    assert(bbox->bottom < 115); // detached blue UI axis excluded

    Box box={0,0,0,10,20,30};
    std::vector<double> matrix={1,0,0,0,1,0,0,0,1};
    auto p=make_overlay_projection(box,matrix,{10,20,110,220},std::array<double,4>{0,0,10,20});
    assert(p);
    assert(near(p->scale,10));
    auto a=p->point({0,0,0}), b=p->point({10,20,0});
    assert(near(a[0],10) && near(a[1],220));
    assert(near(b[0],110) && near(b[1],20));

    auto out=std::filesystem::temp_directory_path()/"sw_renderer_synthetic.png";
    ModelData model; model.title="Synthetic"; model.overall=box;
    Json envelope={{"grid_cells",Json::array({{{"ix",0},{"iy",0},{"iz",0},{"box",box}}})},
                   {"axis_analysis",{{"X",{{"segments",Json::array({{{"start",0},{"end",5}},{{"start",5},{"end",10}}})}}}}}};
    auto result=render_board(model,envelope,{},out);
    assert(std::filesystem::exists(out));
    assert(std::filesystem::file_size(out)>1000);
    assert(result["warnings"].size()==8);
    std::filesystem::remove(out);
    std::cout << "renderer tests passed\n";
}
