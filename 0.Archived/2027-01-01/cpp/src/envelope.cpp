#include "envelope.h"
#include <algorithm>
#include <cmath>
#include <map>
#include <numeric>
#include <set>
#include <tuple>

namespace sw {
namespace {
constexpr const char* AX[] = {"X","Y","Z"};
using V = std::vector<double>;
int oi(int a,int n) { int i=0; for(int x=0;x<3;++x) if(x!=a && i++==n) return x; return -1; }
double lo(const Box& b,int a){return b[a];}
double hi(const Box& b,int a){return b[a+3];}
double len(const Box& b,int a){return std::max(0.0,hi(b,a)-lo(b,a));}
Box box(const Json& r){return r.at("box").get<Box>();}
double overlap(double a,double b,double c,double d){return std::max(0.0,std::min(b,d)-std::max(a,c));}
double similarity(double a,double b){return std::min(a,b)/std::max({a,b,1e-9});}
double clamp(double x,double a,double b){return std::max(a,std::min(x,b));}
std::vector<int> ints(const Json& x){return x.get<std::vector<int>>();}
std::vector<int> sorted_unique(std::vector<int> x){std::sort(x.begin(),x.end());x.erase(std::unique(x.begin(),x.end()),x.end());return x;}
Json jbox(const Box& b){return Json::array({b[0],b[1],b[2],b[3],b[4],b[5]});}
double round9(double x){return std::round(x*1e9)/1e9;}
V cluster(V vals,double total,double force_min=NAN,double force_max=NAN){
    double tol=std::max(0.30,total*0.006);std::sort(vals.begin(),vals.end());
    std::vector<V> groups;
    for(double x:vals){if(groups.empty()){groups.push_back({x});continue;}
        auto& g=groups.back();double mean=std::accumulate(g.begin(),g.end(),0.0)/g.size();
        if(std::abs(x-mean)>tol)groups.push_back({x});else g.push_back(x);
    }
    V out;for(auto& g:groups)out.push_back(std::accumulate(g.begin(),g.end(),0.0)/g.size());
    if(!std::isnan(force_min)){out.erase(std::remove_if(out.begin(),out.end(),[&](double x){return std::abs(x-force_min)<=tol;}),out.end());out.push_back(force_min);}
    if(!std::isnan(force_max)){out.erase(std::remove_if(out.begin(),out.end(),[&](double x){return std::abs(x-force_max)<=tol;}),out.end());out.push_back(force_max);}
    for(double& x:out)x=round9(x);std::sort(out.begin(),out.end());out.erase(std::unique(out.begin(),out.end()),out.end());return out;
}
Json merge_test(const Json& a,const Json& b,const Box& overall){
    Box ba=box(a),bb=box(b);Json best=nullptr;double best_score=-1e100;
    for(int s=0;s<3;++s){
        double tol=std::max(0.35,len(overall,s)*0.007);
        double err=std::min(std::abs(hi(ba,s)-lo(bb,s)),std::abs(hi(bb,s)-lo(ba,s)));
        if(err>tol)continue;
        V ovs,sims,edges;bool valid=true;
        for(int k=0;k<2;++k){int o=oi(s,k);double la=len(ba,o),lb=len(bb,o);
            if(std::min(la,lb)<=1e-9){valid=false;break;}
            double ov=overlap(lo(ba,o),hi(ba,o),lo(bb,o),hi(bb,o))/std::max(std::min(la,lb),1e-9);
            double sim=similarity(la,lb);
            double edge=std::max(std::abs(lo(ba,o)-lo(bb,o)),std::abs(hi(ba,o)-hi(bb,o)))/std::max(len(overall,o),1e-9);
            ovs.push_back(ov);sims.push_back(sim);edges.push_back(edge);
            if(ov<0.82||sim<0.72||edge>0.085){valid=false;break;}
        }
        if(!valid)continue;int u=oi(s,0),v=oi(s,1);
        double area=similarity(len(ba,u)*len(ba,v),len(bb,u)*len(bb,v));if(area<0.62)continue;
        double score=(ovs[0]+ovs[1])/2+(sims[0]+sims[1])/2+area-err/std::max(tol,1e-9)*0.15-(edges[0]+edges[1])*0.5;
        if(score>best_score){best_score=score;best={{"seam_axis",AX[s]},{"seam_error_mm",err},{"orth_overlap",ovs},{"orth_span_similarity",sims},{"cross_area_similarity",area},{"score",score}};}
    }
    return best;
}
Json logical_entities(const Json& physical,const Box& overall){
    Json groups=Json::array();for(const Json& r:physical)groups.push_back({{"box",r.at("box")},{"members",r.value("member_entity_indices",Json::array({r.at("entity_index")}))},{"names",Json::array({r.value("name","")})},{"merge_history",Json::array()}});
    for(int pass=0;pass<10;++pass){int bi=-1,bj=-1;Json info;double best=-1e100;
        for(int i=0;i<(int)groups.size();++i)for(int j=i+1;j<(int)groups.size();++j){
            Json a=make_geom_record(i,"",box(groups[i]),overall,ints(groups[i]["members"]),"logical_temp");
            Json b=make_geom_record(j,"",box(groups[j]),overall,ints(groups[j]["members"]),"logical_temp");
            Json test=merge_test(a,b,overall);if(!test.is_null()&&test["score"].get<double>()>best){best=test["score"];bi=i;bj=j;info=test;}
        }
        if(bi<0)break;
        Json a=groups[bi],b=groups[bj];std::vector<int> members=ints(a["members"]);auto mb=ints(b["members"]);members.insert(members.end(),mb.begin(),mb.end());members=sorted_unique(members);
        Json names=a["names"];for(auto& x:b["names"])names.push_back(x);
        Json history=a["merge_history"];for(auto& x:b["merge_history"])history.push_back(x);
        Json entry={{"members_a",a["members"]},{"members_b",b["members"]}};entry.update(info);history.push_back(entry);
        groups[bi]={{"box",box_union(box(a),box(b))},{"members",members},{"names",names},{"merge_history",history}};
        groups.erase(groups.begin()+bj);
    }
    Json out=Json::array();for(int i=0;i<(int)groups.size();++i){auto& g=groups[i];std::vector<std::string> names;for(const auto& n:g["names"])if(!n.get<std::string>().empty())names.push_back(n);
        std::string name=names.size()==1?names[0]:"LogicalEntity_"+std::to_string(i);
        Json r=make_geom_record(i,name,box(g),overall,ints(g["members"]),"logical");r["merge_history"]=g["merge_history"];r["source_body_count"]=g["members"].size();out.push_back(r);
    }return out;
}
double gap(const Box& a,const Box& b,int axis){if(hi(a,axis)<lo(b,axis))return lo(b,axis)-hi(a,axis);if(hi(b,axis)<lo(a,axis))return lo(a,axis)-hi(b,axis);return 0;}
double overlap_small(const Box& a,const Box& b,int o){double la=len(a,o),lb=len(b,o);if(std::min(la,lb)<=1e-9)return 0;return overlap(lo(a,o),hi(a,o),lo(b,o),hi(b,o))/std::min(la,lb);}
Json footprint(const Json& a,const Json& b,int axis,const Box& overall){
    Box ba=box(a),bb=box(b);V ovs,sims,edges;
    for(int k=0;k<2;++k){int o=oi(axis,k);double la=len(ba,o),lb=len(bb,o);if(std::min(la,lb)<=1e-9)return nullptr;
        double ov=overlap_small(ba,bb,o),sim=similarity(la,lb),edge=std::max(std::abs(lo(ba,o)-lo(bb,o)),std::abs(hi(ba,o)-hi(bb,o)))/std::max(len(overall,o),1e-9);
        if(ov<0.78||sim<0.80||edge>0.085)return nullptr;ovs.push_back(ov);sims.push_back(sim);edges.push_back(edge);
    }
    double g=gap(ba,bb,axis);if(g>std::max(0.80,len(overall,axis)*0.020))return nullptr;
    return {{"axis",AX[axis]},{"axis_gap_mm",g},{"orth_overlap",ovs},{"orth_span_similarity",sims},{"orth_edge_mismatch_ratio",edges}};
}
std::pair<Json,Json> core_envelope(const Json& logical,const Box& overall){
    Json candidates=Json::array();for(const auto& r:logical){double span=0;for(const char* a:AX)span=std::max(span,r["span_ratio"][a].get<double>());if(r["bbox_volume_ratio"].get<double>()>=0.010||span>=0.22)candidates.push_back(r);}if(candidates.empty())candidates=logical;
    Json groups=Json::array();
    for(int axis=0;axis<3;++axis){int n=candidates.size();std::vector<std::vector<int>> adj(n);for(int i=0;i<n;++i)for(int j=i+1;j<n;++j)if(!footprint(candidates[i],candidates[j],axis,overall).is_null()){adj[i].push_back(j);adj[j].push_back(i);}
        std::vector<int> seen(n);for(int i=0;i<n;++i){if(seen[i])continue;std::vector<int> stack={i},comp;seen[i]=1;while(!stack.empty()){int cur=stack.back();stack.pop_back();comp.push_back(cur);for(int next:adj[cur])if(!seen[next]){seen[next]=1;stack.push_back(next);}}
            Box ub=box(candidates[comp[0]]);std::vector<int> ids;double vol_sum=0;for(int c:comp){ub=box_union(ub,box(candidates[c]));ids.push_back(candidates[c]["entity_index"]);vol_sum+=candidates[c]["bbox_volume_ratio"].get<double>();}ids=sorted_unique(ids);
            int u=oi(axis,0),v=oi(axis,1);double fp=clamp(len(ub,u)*len(ub,v)/std::max(len(overall,u)*len(overall,v),1e-9),0,1.5);
            double span=clamp(len(ub,axis)/std::max(len(overall,axis),1e-9),0,1.5);
            double score=0.52*std::min(1.0,fp)+0.33*std::min(1.0,span)+0.15*std::min(1.0,std::sqrt(std::max(0.0,vol_sum)));
            groups.push_back({{"axis",AX[axis]},{"member_entity_indices",ids},{"box",ub},{"footprint_ratio",fp},{"axial_span_ratio",span},{"bbox_volume_ratio_sum",vol_sum},{"score",score}});
        }
    }
    std::vector<Json> ranked=groups.get<std::vector<Json>>();std::stable_sort(ranked.begin(),ranked.end(),[](const Json& a,const Json& b){auto ta=std::make_tuple(a["score"].get<double>(),a["member_entity_indices"].size(),a["bbox_volume_ratio_sum"].get<double>());auto tb=std::make_tuple(b["score"].get<double>(),b["member_entity_indices"].size(),b["bbox_volume_ratio_sum"].get<double>());return ta>tb;});
    Json best=ranked.front();Json core=make_geom_record(-1,"CORE_ENVELOPE",box(best),overall,ints(best["member_entity_indices"]),"core");int bodies=0;for(int eid:ints(best["member_entity_indices"]))for(const auto& r:logical)if(r["entity_index"]==eid)bodies+=r["member_entity_indices"].size();core["source_body_count"]=bodies;
    Json debug=best;debug["box_mm"]=debug["box"];debug.erase("box");debug["candidate_group_count"]=groups.size();debug["top_candidates"]=Json::array();
    std::stable_sort(ranked.begin(),ranked.end(),[](const Json& a,const Json& b){return a["score"].get<double>()>b["score"].get<double>();});
    for(size_t i=0;i<std::min(size_t(12),ranked.size());++i){Json t=ranked[i];t["box_mm"]=t["box"];t.erase("box");debug["top_candidates"].push_back(t);}return {core,debug};
}
