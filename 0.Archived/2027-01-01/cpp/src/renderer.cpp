#include "renderer.h"
#include <windows.h>
#include <gdiplus.h>
#include <algorithm>
#include <cmath>
#include <cstdint>
#include <iomanip>
#include <map>
#include <memory>
#include <set>
#include <sstream>
#include <stdexcept>
#include <tuple>

namespace sw {
namespace {
using namespace Gdiplus;
using Pt = PointF;
struct GdiSession {
    ULONG_PTR token=0;
    GdiSession() { GdiplusStartupInput input; if(GdiplusStartup(&token,&input,nullptr)!=Ok) throw std::runtime_error("GDI+ initialization failed"); }
    ~GdiSession() { if(token) GdiplusShutdown(token); }
};
std::wstring wide(const std::string& s) {
    if(s.empty()) return {};
    int n=MultiByteToWideChar(CP_UTF8,0,s.c_str(),(int)s.size(),nullptr,0);
    if(n<=0) return L"?";
    std::wstring w(n,L'\0'); MultiByteToWideChar(CP_UTF8,0,s.c_str(),(int)s.size(),w.data(),n); return w;
}
std::string num(double v) { std::ostringstream s; s<<std::fixed<<std::setprecision(2)<<v; return s.str(); }
Color rgb(int r,int g,int b,int a=255) { return Color(a,r,g,b); }
void line(Graphics& g, Pt a, Pt b, Color color, float width=2) { Pen p(color,width); g.DrawLine(&p,a,b); }
void rect(Graphics& g, float x,float y,float w,float h,Color fill,Color edge) {
    SolidBrush b(fill); Pen p(edge,1.5f); g.FillRectangle(&b,x,y,w,h); g.DrawRectangle(&p,x,y,w,h);
}
void label(Graphics& g,const std::string& s,float x,float y,float size,Color color,bool bold=false) {
    FontFamily family(L"Microsoft YaHei"); Font font(&family,size,bold?FontStyleBold:FontStyleRegular,UnitPixel);
    SolidBrush brush(color); auto w=wide(s); g.DrawString(w.c_str(),-1,&font,Pt(x,y),&brush);
}
SizeF label_size(Graphics& g,const std::string& s,float size,bool bold=false) {
    FontFamily family(L"Microsoft YaHei"); Font font(&family,size,bold?FontStyleBold:FontStyleRegular,UnitPixel);
    RectF bounds; auto w=wide(s); g.MeasureString(w.c_str(),-1,&font,Pt(0,0),&bounds); return {bounds.Width,bounds.Height};
}
void arrow(Graphics& g,Pt tip,Pt toward,Color color,float size) {
    float dx=toward.X-tip.X,dy=toward.Y-tip.Y; float len=std::hypot(dx,dy); if(len<1) return;
    dx/=len; dy/=len; Pt a(tip.X+dx*size-dy*size*.35f,tip.Y+dy*size+dx*size*.35f);
    Pt b(tip.X+dx*size+dy*size*.35f,tip.Y+dy*size-dx*size*.35f);
    Pt pts[]={tip,a,b}; SolidBrush brush(color); g.FillPolygon(&brush,pts,3);
}
Box cell_box(const Json& cell) { Box b{}; if(!cell.is_object()||!cell.contains("box")||!cell["box"].is_array()||cell["box"].size()<6) return b; for(int i=0;i<6;++i)b[i]=cell["box"][i].get<double>(); return b; }
Vec3 corner(const Box& b,int x,int y,int z) { return {b[x?3:0],b[y?4:1],b[z?5:2]}; }
std::array<double,2> raw(const std::array<double,9>& m,const Vec3& v) { return {v[0]*m[0]+v[1]*m[3]+v[2]*m[6],v[0]*m[1]+v[1]*m[4]+v[2]*m[7]}; }
double depth(const std::array<double,9>& m,const Vec3& v) { return v[0]*m[2]+v[1]*m[5]+v[2]*m[8]; }
std::array<Vec3,4> face(const Box& b,int side) {
    switch(side) {
    case 0:return {corner(b,0,0,0),corner(b,0,1,0),corner(b,0,1,1),corner(b,0,0,1)};
    case 1:return {corner(b,1,0,0),corner(b,1,0,1),corner(b,1,1,1),corner(b,1,1,0)};
    case 2:return {corner(b,0,0,0),corner(b,0,0,1),corner(b,1,0,1),corner(b,1,0,0)};
    case 3:return {corner(b,0,1,0),corner(b,1,1,0),corner(b,1,1,1),corner(b,0,1,1)};
    case 4:return {corner(b,0,0,0),corner(b,1,0,0),corner(b,1,1,0),corner(b,0,1,0)};
    default:return {corner(b,0,0,1),corner(b,0,1,1),corner(b,1,1,1),corner(b,1,0,1)};
    }
}
using Key=std::array<long long,3>;
Key key(const Vec3& p) { return {llround(p[0]*1e6),llround(p[1]*1e6),llround(p[2]*1e6)}; }
using Edge=std::pair<Key,Key>;
Edge edge_key(const Vec3& a,const Vec3& b) { Key ka=key(a),kb=key(b); return ka<kb?Edge{ka,kb}:Edge{kb,ka}; }
Vec3 from_key(const Key& k) { return {k[0]/1e6,k[1]/1e6,k[2]/1e6}; }
void draw_grid(Graphics& g,const Json& envelope,const Projection& p,float width) {
    if(!envelope.contains("grid_cells")||!envelope["grid_cells"].is_array()) return;
    const auto& cells=envelope["grid_cells"];
    std::set<std::array<int,3>> occupied;
    for(const auto& c:cells) if(c.is_object()&&c.contains("ix")&&c.contains("iy")&&c.contains("iz"))
        occupied.insert({c.value("ix",0),c.value("iy",0),c.value("iz",0)});
    struct Face { double z; std::array<Vec3,4> v; };
    std::vector<Face> faces; std::map<Edge,std::set<int>> edges;
    const int d[6][3]={{-1,0,0},{1,0,0},{0,-1,0},{0,1,0},{0,0,-1},{0,0,1}};
    for(const auto& c:cells) {
        if(!c.is_object()||!c.contains("box")) continue;
        Box b=cell_box(c); std::array<int,3> idx={c.value("ix",0),c.value("iy",0),c.value("iz",0)};
        for(int side=0;side<6;++side) {
            auto nb=idx; for(int j=0;j<3;++j) nb[j]+=d[side][j]; if(occupied.count(nb)) continue;
            auto v=face(b,side); double z=0; for(auto& a:v) z+=depth(p.matrix,a); faces.push_back({z/4,v});
            for(int i=0;i<4;++i) edges[edge_key(v[i],v[(i+1)%4])].insert(side);
        }
    }
    std::sort(faces.begin(),faces.end(),[](const Face& a,const Face& b){return a.z<b.z;});
    SolidBrush fill(rgb(70,165,245,30));
    for(const auto& f:faces) { Pt pts[4]; for(int i=0;i<4;++i) {auto q=p.point(f.v[i]);pts[i]=Pt((float)q[0],(float)q[1]);} g.FillPolygon(&fill,pts,4); }
    Pen pen(rgb(24,118,230),width);
    for(const auto& e:edges) if(e.second.size()>1 || e.second.size()==1) {
        // Coplanar shared seams have one normal and two uses; fold edges have two normals.
        auto a=p.point(from_key(e.first.first)),b=p.point(from_key(e.first.second));
        g.DrawLine(&pen,Pt((float)a[0],(float)a[1]),Pt((float)b[0],(float)b[1]));
    }
}
std::optional<Projection> schematic_projection(const Box& box,int w,int h,const std::vector<double>& matrix) {
    std::vector<double> m=matrix;
    if(m.size()<9) m={-.8660254,-.5,.577,0,1,.577,.8660254,-.5,.577};
    return make_overlay_projection(box,m,{w*.11,h*.27,w*.86,h*.82},std::nullopt);
}
void draw_dimension(Graphics& g,const Projection& p,const Box& box,int axis,int w,int h,
                    std::vector<RectF>& labels) {
    const char* names="XYZ"; Color colors[]={rgb(215,55,55),rgb(45,155,65),rgb(50,95,215)};
    double best=-1; Vec3 start{},end{};
    for(int u=0;u<2;++u) for(int v=0;v<2;++v) {
        Vec3 a=corner(box,0,0,0),b=a; int j=0;
        for(int k=0;k<3;++k) if(k!=axis) {a[k]=b[k]=box[k+(j++?v:u)*3];}
        a[axis]=box[axis]; b[axis]=box[axis+3];
        auto pa=p.point(a),pb=p.point(b); double dist=std::hypot((pa[0]+pb[0])/2-w*.5,(pa[1]+pb[1])/2-h*.54);
        if(dist>best) {best=dist;start=a;end=b;}
    }
    auto a=p.point(start),b=p.point(end); double dx=b[0]-a[0],dy=b[1]-a[1],len=std::hypot(dx,dy); if(len<1) return;
    double nx=-dy/len,ny=dx/len,mx=(a[0]+b[0])/2,my=(a[1]+b[1])/2;
    if(nx*(mx-w*.5)+ny*(my-h*.54)<0) {nx=-nx;ny=-ny;}
    double off=std::min(w,h)*(.09+axis*.025); Pt aa((float)(a[0]+nx*off),(float)(a[1]+ny*off)), bb((float)(b[0]+nx*off),(float)(b[1]+ny*off));
    Color col=colors[axis]; line(g,Pt(a[0],a[1]),aa,rgb(150,160,175),1); line(g,Pt(b[0],b[1]),bb,rgb(150,160,175),1);
    line(g,aa,bb,col,2); arrow(g,aa,bb,col,8); arrow(g,bb,aa,col,8);
    std::string s=std::string(1,names[axis])+": "+num(box[axis+3]-box[axis])+" mm"; float fs=std::max(15,h*.023f);
    SizeF size=label_size(g,s,fs); double tx=(aa.X+bb.X)/2+nx*35-size.Width/2, ty=(aa.Y+bb.Y)/2+ny*35-size.Height/2;
    auto collides=[&](double x,double y){RectF r((float)x,(float)y,size.Width+10,size.Height+6);for(auto q:labels)if(r.IntersectsWith(q))return true;return false;};
    for(int lane=0;lane<8&&collides(tx,ty);++lane) {tx+=nx*(size.Height+8);ty+=ny*(size.Height+8);}
    tx=std::clamp(tx,8.0,(double)w-size.Width-14);ty=std::clamp(ty,8.0,(double)h-size.Height-10);
    rect(g,(float)tx-4,(float)ty-2,size.Width+8,size.Height+4,rgb(255,255,255),rgb(255,255,255));
    label(g,s,(float)tx,(float)ty,fs,col); labels.emplace_back((float)tx-4,(float)ty-2,size.Width+8,size.Height+4);
    line(g,Pt((float)(tx+size.Width/2),(float)(ty+size.Height/2)),Pt((aa.X+bb.X)/2,(aa.Y+bb.Y)/2),col,1);
}
void draw_chain(Graphics& g,const Projection& p,const Box& box,const Json& envelope,int axis,int w,int h) {
    const char* axes[]={"X","Y","Z"}; if(!envelope.contains("axis_analysis"))return;
    auto all=envelope["axis_analysis"]; if(!all.is_object()||!all.contains(axes[axis]))return;
    auto info=all[axes[axis]]; if(!info.is_object()||!info.contains("segments")||!info["segments"].is_array())return;
    std::vector<double> values;for(const auto& s:info["segments"]) if(s.is_object()) {if(s.contains("start"))values.push_back(s["start"].get<double>());if(s.contains("end"))values.push_back(s["end"].get<double>());}
    std::sort(values.begin(),values.end());values.erase(std::unique(values.begin(),values.end(),[](double a,double b){return std::abs(a-b)<1e-5;}),values.end());if(values.size()<3)return;
    Vec3 a=corner(box,1,1,1),b=a;a[axis]=box[axis];b[axis]=box[axis+3];auto pa=p.point(a),pb=p.point(b);
    double dx=pb[0]-pa[0],dy=pb[1]-pa[1],len=std::hypot(dx,dy);if(len<1)return;
    double nx=-dy/len,ny=dx/len;if(nx*((pa[0]+pb[0])/2-w*.5)+ny*((pa[1]+pb[1])/2-h*.54)<0){nx=-nx;ny=-ny;}
    double off=std::min(w,h)*(.045+axis*.023);Color col=axis==0?rgb(215,55,55):axis==1?rgb(45,155,65):rgb(50,95,215);
    std::vector<Pt> pts;for(double v:values){a[axis]=v;auto q=p.point(a);Pt q0((float)q[0],(float)q[1]);Pt q1((float)(q[0]+nx*off),(float)(q[1]+ny*off));line(g,q0,q1,rgb(170,180,190),1);pts.push_back(q1);}
    for(size_t i=0;i+1<pts.size();++i){line(g,pts[i],pts[i+1],col,1.5f);Pt mid((pts[i].X+pts[i+1].X)/2,(pts[i].Y+pts[i+1].Y)/2);std::string text=num(values[i+1]-values[i]);float fs=std::max(13,h*.019f);auto sz=label_size(g,text,fs);float x=mid.X+nx*(33+(i%2)*21)-sz.Width/2,y=mid.Y+ny*(33+(i%2)*21)-sz.Height/2;x=std::clamp(x,5.f,(float)w-sz.Width-5);y=std::clamp(y,5.f,(float)h-sz.Height-5);line(g,mid,Pt(x+sz.Width/2,y+sz.Height/2),col,1);rect(g,x-3,y-2,sz.Width+6,sz.Height+4,rgb(255,255,255),rgb(255,255,255));label(g,text,x,y,fs,col);}
}
int png_encoder(CLSID& id) {
    UINT count=0,size=0;GetImageEncodersSize(&count,&size);if(!size)return 0;std::vector<unsigned char> bytes(size);
    auto* enc=reinterpret_cast<ImageCodecInfo*>(bytes.data());if(GetImageEncoders(count,size,enc)!=Ok)return 0;
    for(UINT i=0;i<count;++i)if(wcscmp(enc[i].MimeType,L"image/png")==0){id=enc[i].Clsid;return 1;}return 0;
}
}

std::array<double,2> Projection::point(const Vec3& p) const { auto r=raw(matrix,p);return {center_x+(r[0]-raw_center_x)*scale,center_y-(r[1]-raw_center_y)*scale}; }

std::optional<PixelRect> detect_model_bbox(const RgbImage& image) {
    int w=image.width,h=image.height;if(w<=0||h<=0||image.pixels.size()<(size_t)w*h)return std::nullopt;
    std::vector<unsigned char> fg((size_t)w*h,0);int total=0;int xp=std::max(2,(int)(w*.005)),yp=std::max(2,(int)(h*.005));
    for(int y=yp;y<h-yp;++y)for(int x=xp;x<w-xp;++x){auto c=image.pixels[y*w+x];if(std::min({c[0],c[1],c[2]})<225){fg[y*w+x]=1;++total;}}
    if(total<30)return std::nullopt;
    struct Region{int count=0,left=0,top=0,right=0,bottom=0,neutral=0,blue=0;};std::vector<Region> regions;
    std::vector<int> stack;stack.reserve(total);
    for(int seed=0;seed<w*h;++seed)if(fg[seed]){
        Region r;r.left=r.right=seed%w;r.top=r.bottom=seed/w;fg[seed]=0;stack.push_back(seed);
        while(!stack.empty()){int i=stack.back();stack.pop_back();int x=i%w,y=i/w;auto c=image.pixels[i];++r.count;r.left=std::min(r.left,x);r.right=std::max(r.right,x);r.top=std::min(r.top,y);r.bottom=std::max(r.bottom,y);
            if(std::max({c[0],c[1],c[2]})-std::min({c[0],c[1],c[2]})<=34)++r.neutral;
            if(c[2]>c[0]+40&&c[2]>c[1]+40)++r.blue;
            for(int dy=-1;dy<=1;++dy)for(int dx=-1;dx<=1;++dx){int xx=x+dx,yy=y+dy;if(xx<0||xx>=w||yy<0||yy>=h)continue;int j=yy*w+xx;if(fg[j]){fg[j]=0;stack.push_back(j);}}
        }regions.push_back(r);
    }
    auto largest=*std::max_element(regions.begin(),regions.end(),[](const Region&a,const Region&b){return a.count<b.count;});if(largest.count<30)return std::nullopt;
    int left=w,top=h,right=0,bottom=0;bool found=false;
    for(auto&r:regions){int rw=r.right-r.left+1,rh=r.bottom-r.top+1;bool outside=r.right<largest.left||r.left>largest.right||r.bottom<largest.top||r.top>largest.bottom;
        bool thin=(double)r.count/(rw*rh)<.55||std::min(rw,rh)<=2||(std::min(rw,rh)<=4&&(double)std::max(rw,rh)/std::min(rw,rh)>=2.5);
        bool axis=outside&&thin&&rw<w*.15&&rh<h*.15&&r.count<std::max(30.,largest.count*.02)&&r.neutral<r.count*.10&&r.blue>r.count*.35;
        if(r.count>=3&&!axis){found=true;left=std::min(left,r.left);top=std::min(top,r.top);right=std::max(right,r.right);bottom=std::max(bottom,r.bottom);}}
    if(!found||right-left<w*.05||bottom-top<h*.03)return std::nullopt;
    double padx=std::max(2.,(right-left)*.012),pady=std::max(2.,(bottom-top)*.018);
    return PixelRect{std::max(0.,left-padx),std::max(0.,top-pady),std::min((double)w-1,right+padx),std::min((double)h-1,bottom+pady)};
}

std::optional<Projection> make_overlay_projection(const Box& overall,const std::vector<double>& matrix,
    const PixelRect& target,const std::optional<std::array<double,4>>& bounds) {
    if(matrix.size()<9)return std::nullopt;Projection p;std::copy_n(matrix.begin(),9,p.matrix.begin());
    double minx=1e100,miny=1e100,maxx=-1e100,maxy=-1e100;
    for(int x=0;x<2;++x)for(int y=0;y<2;++y)for(int z=0;z<2;++z){auto r=raw(p.matrix,corner(overall,x,y,z));minx=std::min(minx,r[0]);maxx=std::max(maxx,r[0]);miny=std::min(miny,r[1]);maxy=std::max(maxy,r[1]);}
    if(bounds){minx=(*bounds)[0];miny=(*bounds)[1];maxx=(*bounds)[2];maxy=(*bounds)[3];}
    double rw=maxx-minx,rh=maxy-miny;if(rw<=0||rh<=0||target.right<=target.left||target.bottom<=target.top)return std::nullopt;
    p.scale=std::min((target.right-target.left)/rw,(target.bottom-target.top)/rh);
    p.raw_center_x=(minx+maxx)/2;p.raw_center_y=(miny+maxy)/2;p.center_x=(target.left+target.right)/2;p.center_y=(target.top+target.bottom)/2;return p;
}

Json render_board(const ModelData& model,const Json& envelope,const std::vector<ViewCapture>& views,const std::filesystem::path& output) {
    GdiSession session;const char* names[]={"Front","Top","Back","Left","Right","ISO","Bottom","BackISO"};
    const char* titles[]={"前视图","上视图","后视图","左视图","右视图","前等轴测图","底视图","后等轴测图"};
    std::map<std::string,const ViewCapture*> byname;for(auto&v:views)byname[v.name]=&v;
    int w=800,h=600;for(auto&v:views)if(std::filesystem::exists(v.path)){Bitmap probe(v.path.wstring().c_str());if(probe.GetLastStatus()==Ok&&probe.GetWidth()>0&&probe.GetHeight()>0){w=(int)probe.GetWidth();h=(int)probe.GetHeight();break;}}
    int banner=std::max(48,(int)(h*.12)),board_w=w*3,board_h=h*3+banner;
    Bitmap board(board_w,board_h,PixelFormat32bppARGB);Graphics canvas(&board);canvas.Clear(rgb(255,255,255));canvas.SetSmoothingMode(SmoothingModeAntiAlias);canvas.SetTextRenderingHint(TextRenderingHintAntiAliasGridFit);
    Json diagnostics=Json::object(),bounds_map=Json::object(),warnings=Json::array();
    std::string title="模型名称: "+model.title+"（工程多视角与特征包络尺寸展板）";
    float title_fs=std::max(26.f,banner*.42f);auto tsize=label_size(canvas,title,title_fs,true);label(canvas,title,(board_w-tsize.Width)/2,(banner-tsize.Height)/2,title_fs,rgb(25,25,25),true);
    line(canvas,Pt(0,banner-2),Pt((float)board_w,banner-2),rgb(210,210,210),2);
    const int indices[9]={0,1,2,3,-1,4,5,6,7};
    for(int panel=0;panel<9;++panel){int x=(panel%3)*w,y=banner+(panel/3)*h;
        Bitmap cell(w,h,PixelFormat32bppARGB);Graphics g(&cell);g.Clear(rgb(255,255,255));g.SetSmoothingMode(SmoothingModeAntiAlias);g.SetTextRenderingHint(TextRenderingHintAntiAliasGridFit);
        int vi=indices[panel];std::string panel_title;
        if(vi<0){panel_title="简化特征包络与尺寸";auto proj=schematic_projection(model.overall,w,h,{});if(proj){draw_grid(g,envelope,*proj,std::max(2.f,h*.003f));std::vector<RectF> used;for(int a=0;a<3;++a)draw_dimension(g,*proj,model.overall,a,w,h,used);for(int a=0;a<3;++a)draw_chain(g,*proj,model.overall,envelope,a,w,h);}
            bool fallback=envelope.value("envelope_mode",std::string{})=="overall_fallback";rect(g,w*.03f,h*.03f,w*.58f,h*.11f,rgb(250,252,255),rgb(195,210,230));
            label(g,fallback?"Overall Envelope":"Core-Axis Feature Envelope",w*.05f,h*.04f,std::max(19.f,h*.032f),rgb(35,85,145),true);
            label(g,fallback?"整体包络（特征分析回退）":"核心包络 + 特征轴归属",w*.05f,h*.09f,std::max(15.f,h*.022f),rgb(80,105,135));
            label(g,"本图仅供参考",w*.76f,h*.94f,std::max(13.f,h*.019f),rgb(115,120,128));
        }else{
            panel_title=titles[vi];auto it=byname.find(names[vi]);bool valid=false;
            if(it!=byname.end()&&!it->second->path.empty()&&std::filesystem::exists(it->second->path)){
                Bitmap source(it->second->path.wstring().c_str());valid=source.GetLastStatus()==Ok&&source.GetWidth()>0&&source.GetHeight()>0;
                if(valid){g.SetInterpolationMode(InterpolationModeHighQualityBicubic);g.DrawImage(&source,Rect(0,0,w,h));RgbImage pixels;pixels.width=w;pixels.height=h;pixels.pixels.resize((size_t)w*h);
                    for(int yy=0;yy<h;++yy)for(int xx=0;xx<w;++xx){Color c;cell.GetPixel(xx,yy,&c);pixels.pixels[yy*w+xx]={c.GetR(),c.GetG(),c.GetB()};}
                    auto bbox=detect_model_bbox(pixels);Json diag={{"model_pixel_bbox",nullptr},{"projection_bounds_mm",nullptr},{"registration",it->second->projection_bounds?"geometry_extreme_points":"overall_box_approximation"}};
                    if(bbox)diag["model_pixel_bbox"]={bbox->left,bbox->top,bbox->right,bbox->bottom};
                    if(it->second->projection_bounds){auto b=*it->second->projection_bounds;diag["projection_bounds_mm"]={b[0],b[1],b[2],b[3]};bounds_map[names[vi]]=diag["projection_bounds_mm"];}
                    if(bbox){auto proj=make_overlay_projection(model.overall,it->second->matrix,*bbox,it->second->projection_bounds);if(proj)draw_grid(g,envelope,*proj,std::max(2.f,h*.0035f));}
                    diagnostics[names[vi]]=diag;
                    auto inset=schematic_projection(model.overall,(int)(w*.24),(int)(h*.22),it->second->matrix);if(inset){int iw=(int)(w*.24),ih=(int)(h*.22),ix=w-iw-(int)(w*.03),iy=h-ih-(int)(h*.13);Bitmap mini(iw,ih,PixelFormat32bppARGB);Graphics mg(&mini);mg.Clear(rgb(255,255,255));mg.SetSmoothingMode(SmoothingModeAntiAlias);draw_grid(mg,envelope,*inset,2);Pen border(rgb(76,120,220),2);mg.DrawRectangle(&border,2,2,iw-5,ih-5);g.DrawImage(&mini,ix,iy);}
                }
            }
            if(!valid){std::string detail=it!=byname.end()?it->second->error:"";warnings.push_back(std::string("Missing view: ")+names[vi]+(detail.empty()?"":" ("+detail+")"));
                label(g,"视图缺失 / Missing view",w*.18f,h*.43f,std::max(20.f,h*.035f),rgb(170,60,60),true);diagnostics[names[vi]]={{"missing",true},{"error",detail}};}
        }
        auto ls=label_size(g,panel_title,std::max(20.f,h*.032f),true);float lx=(w-ls.Width)/2,ly=h-ls.Height-h*.035f;
        rect(g,lx-16,ly-8,ls.Width+32,ls.Height+16,rgb(255,255,255),rgb(205,205,205));label(g,panel_title,lx,ly,std::max(20.f,h*.032f),rgb(40,45,50),true);
        canvas.DrawImage(&cell,x,y);if(panel%3>0)line(canvas,Pt((float)x,banner),Pt((float)x,(float)board_h),rgb(218,218,218),2);if(panel/3>0)line(canvas,Pt(0,(float)y),Pt((float)board_w,(float)y),rgb(218,218,218),2);
    }
    if(!output.parent_path().empty())std::filesystem::create_directories(output.parent_path());CLSID png{};if(!png_encoder(png)||board.Save(output.wstring().c_str(),&png,nullptr)!=Ok)throw std::runtime_error("Unable to save renderer PNG");
    return Json{{"overlay_diagnostics",diagnostics},{"view_projection_bounds_mm",bounds_map},{"warnings",warnings}};
}
}
