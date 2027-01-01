# Native C++ implementation plan

Goal: implement the current sw_extract_info.py workflow as an independent Windows x64 executable under cpp/.

Architecture: SolidWorks COM adapter, portable geometry/envelope algorithms, GDI+ renderer, atomic JSON output. Runtime must not invoke Python. Preserve Python and historical outputs. Match current V8 algorithms and diagnostic vocabulary; use cpp/output by default. Both MSVC and MinGW-w64 are supported through IDispatch rather than compiler-specific type-library imports.

## Tasks

- [ ] 1. Geometry/envelope: port active V8 entity merging, core detection, feature attribution, event validation/support-area, grid and safety fallback. Offline fixtures compare with Python. Files src/geometry.*, src/envelope.*, tests/test_envelope.cpp.
- [ ] 2. Renderer: native GDI+ image loading, model region detection, uniform projection registration, exposed grid faces, dimensions, Chinese labels and 3x3 output. Files src/renderer.*, tests/test_renderer.cpp.
- [ ] 3. COM/output/main/build: RAII COM and VARIANT wrappers, visible solids and sheets, exact bounds, mass/volume, eight screenshots and projection extrema, atomic debug/output contract. CLI --output, --analyze <fixture>, --no-images. CMake, tests/test_output.cpp, README.
- [ ] 4. Validate: CTest, existing Python regression, fixture parity, real open model export where SolidWorks session is available; inspect actual PNG; independent review and fix findings.

## Shared interfaces

Use C++17, namespace sw, nlohmann::json aliased Json in geometry.h. Box = std::array<double,6>, Vec3 = std::array<double,3>. All geometry is mm. JSON envelope records use Python internal keys (box, lengths, cross_area, etc.).

geometry.h exports normalize_box(Box), box_union(Box,Box), box_lengths(Box), box_corners(Box), make_geom_record(int index, string name, Box box, Box overall, vector<int> members={}, string kind="body").

envelope.h exports Json analyze_envelope(const Json& records, const Box& overall, const Json& diagnostics=Json::object()); accepts physical records from make_geom_record. Returns Python extract_entity_event_envelope structure including entity_records, logical_entity_records, core_debug, feature_entities_by_axis, axis_analysis, grid_cells, geometry_diagnostics, envelope_mode.

solidworks_client.h exports ModelData {string title; int doc_type; double mass_g,volume_mm3; Box overall; Json records,diagnostics;}; ViewCapture {string name; filesystem::path path; vector<double> matrix; optional<array<double,4>> projection_bounds;}; class SolidWorksClient {read_model(); capture_views(directory);}; active model only, no file saves or model edits.

renderer.h exports Json render_board(const ModelData&, const Json& envelope, const vector<ViewCapture>&, filesystem::path output); result contains overlay_diagnostics, view_projection_bounds_mm. Any missing views must be explicitly reported and visually identified, not silently shown as a successful complete export. Provides standalone GDI+ initialization internally. Renderer tests can use synthetic images.

output.h exports write_json_atomic(path,Json), read_json(path), make_debug(ModelData,Json), make_result(ModelData,Json,path image,path debug), utf8/wide helpers as needed. JSON stdout only; progress stderr.

## Validation baseline

Current camera: 31 visible bodies, dimensions ~23 x 21 x 18.0061 mm. Include missing-lens historical fixture, simple/stepped bodies, zero-thickness geometry and partial read fallback. Compare detailed Python outputs with tolerance for rounded stored coordinates; no runtime Python dependency. No fake placeholder implementation declared complete.
