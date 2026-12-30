# Maintainer: Poggi-Tang
from pathlib import Path

import pytest
from PIL import Image

from easy_uiauto import local_image_worker, utils
from easy_uiauto.mcp import knowledge, scanner, control_observation
from test_manual_region_scan import setup
from test_mcp_scanner import FakeControl


def element(identifier, kind, rect, text=""):
    left,top,right,bottom=rect
    return dict(id=identifier,entity_type=kind,rect=dict(left=left,top=top,right=right,bottom=bottom,
                width=right-left,height=bottom-top),observed_value=text,confidence=.95,
                semantic_name=text or "Graphic",source="rapidocr" if text else "yolo")


@pytest.fixture
def local(setup,monkeypatch):
    layout,native,root=setup
    monkeypatch.setattr(control_observation,"_check_foreground",lambda _w:None)
    calls=[]
    detections=[element(1,"graphic-control",(40,30,160,90)),element(2,"text",(65,45,135,70),"Save")]
    def analyze(source,output,*,progress):
        with Image.open(source) as image:calls.append(image.size)
        output=Path(output)/str(len(calls));output.mkdir(parents=True)
        Image.new("RGB",(400,150),"white").save(output/"combined.png")
        (output/"elements.json").write_text('{}')
        return dict(elements=detections,element_count=len(detections),
                    coordinates_json=str(output/"elements.json"),annotated_image=str(output/"combined.png"))
    monkeypatch.setattr(local_image_worker,"analyze",analyze)
    window=scanner.uiautomation.ControlFromHandle(1)
    button=window._children[0]
    points=[]
    def info(x,y,**kw):
        assert kw=={"raise_errors":True}
        points.append((x,y))
        return [dict(ControlType="WindowControl",Name="Example"),dict(ControlType="GroupControl",Name="layout"),
                dict(ControlType="ButtonControl",Name="Save")],button
    monkeypatch.setattr(utils,"get_control_info",info)
    def forbidden(*a,**kw):raise AssertionError("Full UIA traversal or fresh XPath generation was used")
    monkeypatch.setattr(scanner,"_walk_controls",forbidden)
    monkeypatch.setattr(scanner,"_native_action_controls",forbidden)
    monkeypatch.setattr(scanner,"get_control_xpath",forbidden)
    return layout,root,window,button,detections,calls,points


def scan(layout,root):
    return scanner.scan_window("Example","","","","test",manual_layout=layout,semantic_mode="native",root=root)


def records(root):return knowledge.load_index(knowledge.app_dir("chosen-app",root))["controls"]


def test_palette_internal_ocr_is_saved_as_evidence_without_an_extra_point_lookup(local):
    layout,root,_window,_button,detections,_calls,points=local
    detections[:]=[element(1,"graphic-control",(40,30,160,90))]
    detections[0]['visual_components']=[dict(entity_type='text-observation',observed_value='王',
        rect=dict(left=65,top=45,right=135,bottom=70,width=70,height=25),raw_ocr_id=7)]
    result=scan(layout,root)
    saved=records(root)
    assert len(saved)==1 and len(points)==1 and not result['failures']
    parts=saved[0]['visual_components']
    assert len(parts)==2 and parts[1]['observed_value']=='王'
    assert not parts[1].get('native_evidence')  # OCR is not a separately verified widget
    assert parts[1]['normalized_rect']==pytest.approx(dict(left=65/400,top=45/300,right=135/400,bottom=70/300),abs=1e-6)


def test_deep_content_states_reuse_manual_region_through_real_scanner(local, monkeypatch):
    from easy_uiauto import region_learning, workflows
    from easy_uiauto.knowledge_library import KnowledgeLibrary
    layout, root, window, button, detections, calls, _points = local
    first = scan(layout, root)
    store = KnowledgeLibrary(root)
    store.save_capture("chosen-app", dict(image=str(store.asset("chosen-app", store.page("chosen-app")["image"])),
        width=400, height=300, window_name="Example", window_class="WindowControl"))
    region = store.regions("chosen-app")[0]
    store.save_region("chosen-app", region["name"], region["normalized_rect"], region["id"])
    store.confirm_layout("chosen-app")
    region = store.regions("chosen-app")[0]
    assert store.asset("chosen-app", region["image"]).is_file()
    expected = dict(handle=1, process_id=123, class_name="WindowControl", title="Example")
    monkeypatch.setattr(region_learning.configuration, "load_gui_configuration", lambda:dict(
        api_url="https://example.invalid/v1", api_key="test", api_model="test"))
    backend = region_learning.NativeBackend(store, "chosen-app", region, expected, root)
    frame = dict(state_id="initial", image=scanner._screenshot_window(scanner._rect(window)), target=expected,
                 scope={"kind":"main"}, bounds=scanner._rect(window), root=window, issues=[])
    monkeypatch.setattr(backend, "stable_frame", lambda:frame)
    repeated = backend.observe()
    assert {r["id"] for r in repeated["controls"]} == set(first["observed_control_ids"])
    initial = next(r for r in repeated["controls"] if r["control_type"] == "ButtonControl")
    button.Name = "New diagram"; button.AutomationId = "new-diagram"
    monkeypatch.setattr(utils, "get_control_info", lambda *a, **kw:([
        dict(ControlType="WindowControl", Name="Example"), dict(ControlType="GroupControl", Name="layout"),
        dict(ControlType="ButtonControl", Name=button.Name, AutomationId=button.AutomationId)], button))
    detections[:] = [element(1, "graphic-control", (40, 30, 160, 90))]
    frame["state_id"] = "diagram-visible"
    learned = backend.observe(route=[workflows.click_step(initial)])
    frame["state_id"] = "diagram-updated"
    again = backend.observe(route=[workflows.click_step(initial)])
    assert learned["region_ids"] == again["region_ids"] == [region["id"]]
    assert learned["controls"][0]["id"] == again["controls"][0]["id"]
    assert learned["controls"][0]["id"] not in first["observed_control_ids"]
    snapshot = store.read("chosen-app")
    assert len(snapshot["pages"]) == len(snapshot["regions"]) == 1
    assert len(snapshot["controls"]) == len(first["observed_control_ids"]) + 1
    assert all(r["page_id"] == layout["page_id"] and r["region_id"] == "toolbar" for r in snapshot["controls"])
    assert store.entry_steps("chosen-app", again["controls"][0])[0]["target"]["control_id"] == initial["id"]
    assert calls == [(400, 150)] * 4
    # The basic scan's analysis stays intact; the three deep scans do not add detector JSON.
    assert len(list((store.directory("chosen-app") / "analysis").glob("*/elements.json"))) == 1
    assert all("normalized_rect" not in r for r in snapshot["controls"])


def test_business_process_observes_main_window_without_creating_regions(local, monkeypatch):
    from easy_uiauto import region_learning
    from easy_uiauto.knowledge_library import KnowledgeLibrary

    layout, root, window, _button, _detections, calls, _points = local
    store = KnowledgeLibrary(root)
    scan(layout, root)
    initial = store.read("chosen-app")
    existing_regions = [record["id"] for record in initial["regions"]]
    existing_controls = {record["id"]: record["region_id"] for record in initial["controls"]}
    process = dict(id="process-save", name="【工程管理】保存-工具栏")
    scope = dict(**process, page_id=layout["page_id"], window_scope={"kind": "main"})
    expected = dict(handle=1, process_id=123, class_name="WindowControl", title="Example")
    monkeypatch.setattr(region_learning.configuration, "load_gui_configuration", lambda:dict(
        api_url="https://example.invalid/v1", api_key="test", api_model="test"))
    backend = region_learning.NativeBackend(store, "chosen-app", scope, expected, root, business_process=process)
    frame = dict(state_id="initial", image=scanner._screenshot_window(scanner._rect(window)), target=expected,
                 scope={"kind": "main"}, bounds=scanner._rect(window), root=window, issues=[])
    monkeypatch.setattr(backend, "stable_frame", lambda:frame)

    observation = backend.observe()

    assert observation["controls"] and not observation["region_ids"]
    assert calls[-1] == frame["image"].size
    snapshot = store.read("chosen-app")
    assert [record["id"] for record in snapshot["regions"]] == existing_regions
    assert {record["id"]: record["region_id"] for record in snapshot["controls"]} == existing_controls
    assert all("normalized_rect" not in record for record in observation["controls"])


@pytest.mark.parametrize("failure_first", [False, True])
def test_one_stale_point_keeps_other_controls_and_failed_visual_observation(local, monkeypatch, failure_first):
    layout, root, _window, _button, detections, *_ = local
    detections[1] = element(2, "text-label", (20, 100, 100, 125), "Status")
    if failure_first:
        detections.reverse()
    original = utils.get_control_info
    def lookup(x, y, **kwargs):
        if y > 90:
            raise ValueError("Recorded control is no longer a child of its parent")
        return original(x, y, **kwargs)
    monkeypatch.setattr(utils, "get_control_info", lookup)
    result = scan(layout, root)
    saved = records(root)
    assert any(r["control_type"] == "ButtonControl" for r in saved)
    failed = next(r for r in saved if r["control_type"] == "VisualElement")
    assert not failed["location"]["Xpath"]
    assert failed["verification"]["reason"] == "point_binding_failed"
    assert result["visual_only_observations"] == 1
    assert result["failures"][0]["diagnostics"]["error_type"] == "ValueError"


@pytest.mark.parametrize("error", [PermissionError("access denied"), RuntimeError("provider disconnected")])
def test_global_lookup_failures_are_not_silently_downgraded(local, monkeypatch, error):
    layout, root, *_ = local
    def lookup(*a, **kw):
        raise error
    monkeypatch.setattr(utils, "get_control_info", lookup)
    with pytest.raises(type(error), match=str(error)):
        scan(layout, root)


def test_basic_scan_analyzes_semantics_without_activation_or_input(local,monkeypatch):
    from easy_uiauto import library_actions
    from easy_uiauto.ctrl import Controller
    layout,root,window,button,*_=local
    window.NativeWindowHandle=1
    monkeypatch.setattr(library_actions,"bind_window",lambda _:window)
    monkeypatch.setattr(library_actions,"owned_windows",lambda _:[])
    def forbidden(*a,**kw):raise AssertionError("basic learning attempted desktop input")
    monkeypatch.setattr(scanner,"_activate_window",forbidden)
    monkeypatch.setattr(Controller,"activate_window_handle",forbidden)
    monkeypatch.setattr(Controller,"execute_resolved",forbidden)
    candidates=[]
    def semantics(image,items,*a):
        candidates.extend(items)
        return {1:dict(semantic_name="保存文档",description="保存当前文档",confidence=.95)}
    monkeypatch.setattr(scanner,"analyze_control_semantics",semantics)
    scanner.scan_window("Example","","","","test",manual_layout=layout,semantic_mode="api",root=root,
                        observation_owner=dict(handle=1))
    saved=records(root)[0]
    assert candidates[0]["uia_name"]=="Save" and candidates[0]["relative_rect"]["left"]==40
    assert saved["semantic_name"]=="保存文档" and saved["region_id"]=="toolbar"
    assert saved["location"]["Xpath"][-1]["Name"]=="Save"


def test_gui_region_default_annotates_then_uses_recorder_point_method(local):
    layout,root,_window,_button,_detections,calls,points=local
    result=scan(layout,root)
    assert result["strategy"]=="local-visual" and result["coverage"]["uia_enumerated"]==0
    assert calls==[(400,150)] and points==[(100,60),(100,57)]
    saved=records(root)
    assert len(saved)==1 and result["visual_only_observations"]==0
    native=next(r for r in saved if r["control_type"]=="ButtonControl")
    assert len(native["location"]["Xpath"])==3
    assert native["location"]["Xpath"][1]["ControlType"]=="GroupControl"
    assert native["detection"]["method"]=="local-yolo-rapidocr+get_control_info"
    assert native["observed_value"]=="Save"
    assert len(native["visual_components"])==2
    assert all(c["native_evidence"] for c in native["visual_components"])
    assert native["visual_components"][1]["observed_value"]=="Save"
    assert result["annotated_controls"]==1
    directory=knowledge.app_dir("chosen-app",root)
    with Image.open(directory/native["image"]) as crop:assert crop.size==(120,60)


@pytest.mark.parametrize("reverse",[False,True])
def test_nested_icon_and_label_bind_once_regardless_of_detection_order(local,reverse):
    layout,root,_window,button,detections,*_=local
    # The outer/inner icon IoU is only .2, just like the real toolbar duplicates.
    detections[:]=[element(1,"graphic-control",(40,30,160,90)),
                   element(2,"graphic-control",(70,40,110,70)),
                   element(3,"text-label",(80,45,110,65),"N")]
    if reverse:detections.reverse()
    button.IsEnabled=False
    result=scan(layout,root)
    saved=records(root)
    assert len(saved)==1 and not result["failures"]
    assert result["visual_targets"]==3 and result["visual_only_observations"]==0
    assert saved[0]["control_type"]=="ButtonControl" and saved[0]["entity_type"]=="ui-element"
    assert saved[0]["observed_value"]=="N" and len(saved[0]["visual_components"])==3
    assert saved[0]["is_enabled_at_scan"] is False
    again=scan(layout,root)
    assert again["observed_control_ids"]==result["observed_control_ids"] and len(records(root))==1


def test_distinct_graphics_and_text_on_shared_custom_canvas_are_retained(local):
    layout,root,_window,button,detections,*_=local
    button.ControlTypeName="CustomControl"
    detections[:]=[element(1,"graphic-control",(40,30,95,90)),
                   element(2,"graphic-control",(105,30,160,90)),
                   element(3,"text-label",(45,35,100,70),"Cell")]
    result=scan(layout,root)
    assert len(records(root))==3 and result["visual_only_observations"]==2
    assert {f["reason"] for f in result["failures"]}=={"shared_native_control"}
    assert any(r["observed_value"]=="Cell" and r["control_type"]=="VisualElement" for r in records(root))


def test_nested_objects_on_custom_canvas_are_not_merged_by_containment_alone(local):
    layout,root,_window,button,*_=local
    button.ControlTypeName="CustomControl"
    detections=local[4]
    detections[:]=[element(1,"graphic-control",(40,30,160,90)),
                   element(2,"graphic-control",(60,40,120,70))]
    result=scan(layout,root)
    assert len(records(root))==2 and result["visual_only_observations"]==1
    assert result["failures"][0]["reason"]=="shared_native_control"


@pytest.mark.parametrize("kind",["ListItemControl","TreeItemControl"])
@pytest.mark.parametrize("child_kind",[None,"TextControl","ImageControl"])
@pytest.mark.parametrize("reverse",[False,True])
def test_component_item_keeps_its_caption_and_icon_as_evidence(local,monkeypatch,kind,child_kind,reverse):
    layout,root,window,_button,detections,*_=local
    caption=FakeControl("Park_Tr","TextControl",(80,45,125,65))
    caption.ControlTypeName=child_kind or "TextControl"
    item=FakeControl("Park Transformation v3",kind,(40,30,170,90),[caption])
    listing=FakeControl("元件库","ListControl",(10,10,380,145),[item]);listing._parent=window
    item_path=[dict(ControlType="WindowControl",Name="Example"),dict(ControlType="ListControl",Name="元件库"),
               dict(ControlType=kind,Name=item.Name)]
    detections[:]=[element(1,"graphic-control",(40,30,170,90)),
                   element(2,"text-label",(80,45,125,65),"Park_Tr")]
    if reverse:detections.reverse()
    def lookup(x,y,**kw):
        if child_kind and y==55:
            return [*item_path,dict(ControlType=child_kind,Name=caption.Name)],caption
        return item_path,item
    monkeypatch.setattr(utils,"get_control_info",lookup)
    result=scan(layout,root)
    saved=records(root)
    assert len(saved)==1 and result["visual_only_observations"]==0 and not result["failures"]
    record=saved[0]
    assert record["name"]==item.Name and record["observed_value"]==item.Name
    assert record["control_type"]==kind and record["entity_type"]=="ui-element"
    assert record["location"]["Xpath"][-1]["ControlType"]==kind and "click" in record["actions"]
    parts=record["visual_components"]
    assert len(parts)==2 and any(p["observed_value"]=="Park_Tr" and p["component_relation"]=="label-of" for p in parts)
    if child_kind:assert any(p.get("native_location",{}).get("ControlType")==child_kind for p in parts)
    again=scan(layout,root)
    assert again["observed_control_ids"]==result["observed_control_ids"] and len(records(root))==1


@pytest.mark.parametrize("independent",["focusable","invoke","button","edit","standalone"])
def test_item_does_not_absorb_independent_children_or_neighboring_text(local,monkeypatch,independent):
    layout,root,window,_button,detections,*_=local
    kind={"button":"ButtonControl","edit":"EditControl"}.get(independent,"TextControl")
    child=FakeControl("属性",kind,(80,45,125,65))
    if independent=="focusable":child.IsKeyboardFocusable=True
    if independent=="invoke":
        child.GetPattern=lambda value:object() if value==scanner.uiautomation.PatternId.InvokePattern else None
    item=FakeControl("元件","ListItemControl",(40,30,170,90),[child]);item._parent=window
    if independent=="standalone":child._parent=window
    item_path=[dict(ControlType="WindowControl",Name="Example"),dict(ControlType="ListItemControl",Name=item.Name)]
    child_path=[*(item_path[:-1] if independent=="standalone" else item_path),dict(ControlType=kind,Name=child.Name)]
    detections[:]=[element(1,"graphic-control",(40,30,170,90)),element(2,"text-label",(80,45,125,65),"属性")]
    monkeypatch.setattr(utils,"get_control_info",lambda x,y,**kw:(child_path,child) if y==55 else (item_path,item))
    result=scan(layout,root)
    assert len(records(root))==2 and result["visual_only_observations"]==0
    assert {r["name"] for r in records(root)}=={"元件","属性"}


def test_small_text_inside_one_item_does_not_fail_geometry_or_merge_other_items(local,monkeypatch):
    layout,root,window,_button,detections,*_=local
    items=[FakeControl("Park Transformation v3","ListItemControl",(20,10,380,65)),
           FakeControl("Inverse Park Transformation v3","ListItemControl",(20,75,380,140))]
    listing=FakeControl("元件库","ListControl",(10,5,390,145),items);listing._parent=window
    detections[:]=[element(1,"text-label",(40,20,65,30),"Park"),element(2,"text-label",(40,90,65,100),"Park")]
    def lookup(x,y,**kw):
        item=items[int(y>65)]
        return [dict(ControlType="WindowControl",Name="Example"),dict(ControlType="ListControl",Name="元件库"),
                dict(ControlType="ListItemControl",Name=item.Name)],item
    monkeypatch.setattr(utils,"get_control_info",lookup)
    result=scan(layout,root)
    assert len(records(root))==2 and not result["failures"] and result["visual_only_observations"]==0
    assert {r["name"] for r in records(root)}=={item.Name for item in items}
    assert all(r["control_type"]=="ListItemControl" and r["entity_type"]=="ui-element" for r in records(root))


@pytest.fixture
def legacy_component(local, monkeypatch, request):
    from easy_uiauto.mcp import local_learning
    layout,root,window,_button,detections,*_=local
    caption=FakeControl("Park_Tr","TextControl",(80,45,125,65))
    item=FakeControl("Park Transformation v3","ListItemControl",(40,30,170,90),[caption])
    item._parent=window
    path=[dict(ControlType="WindowControl",Name="Example"),dict(ControlType="ListItemControl",Name=item.Name)]
    detections[:]=[element(1,"graphic-control",(40,30,170,90)),element(2,"text-label",(80,45,125,65),"Park_Tr")]
    native=request.param=="native"
    monkeypatch.setattr(utils,"get_control_info",lambda x,y,**kw:
        ([*path,dict(ControlType="TextControl",Name=caption.Name)],caption) if native and y==55 else (path,item))
    # Reproduce the earlier scanner's behavior, then restore the production fix.
    with monkeypatch.context() as old:
        old.setattr(local_learning,"_ATOMIC_CONTROLS",local_learning._ATOMIC_CONTROLS-{"ListItemControl"})
        old.setattr(local_learning,"_atomic_owner",lambda control,xpath,*a:(control,xpath))
        scan(layout,root)
    saved=records(root)
    assert len(saved)==2
    duplicate=next(r for r in saved if r["control_type"]!="ListItemControl")
    owner=next(r for r in saved if r["control_type"]=="ListItemControl")
    return layout,root,duplicate,owner


@pytest.mark.parametrize("legacy_component",["native","visual"],indirect=True)
def test_relearning_archives_proven_legacy_parts_and_preserves_images(legacy_component):
    layout,root,duplicate,owner=legacy_component
    result=scan(layout,root)
    assert [r["id"] for r in records(root)]==[owner["id"]]
    assert result["archived_component_records"]==1 and result["controls_retained_unobserved"]==0
    assert result["component_reconciliation"]["archived"]==[
        dict(control_id=duplicate["id"],owner_control_id=owner["id"])]
    directory=knowledge.app_dir("chosen-app",root)
    archive=directory/".easy_uiauto/archive"/result["scan_id"]/"controls"/(duplicate["id"]+".md")
    metadata,_=knowledge.read_markdown(archive)
    assert metadata["component_archive"]["owner_control_id"]==owner["id"]
    assert metadata["image"].startswith(".easy_uiauto/archive/") and (directory/metadata["image"]).is_file()
    assert scan(layout,root)["archived_component_records"]==0
    assert len(records(root))==1 and (directory/metadata["image"]).is_file()


@pytest.mark.parametrize("legacy_component",["native","visual"],indirect=True)
@pytest.mark.parametrize("protection",["manual","assignment","executed","quarantined","workflow","session"])
def test_relearning_preserves_authored_executed_and_referenced_parts(legacy_component,protection):
    layout,root,duplicate,_=legacy_component
    directory=knowledge.app_dir("chosen-app",root)
    if protection=="manual":duplicate["semantic_source"]="manual"
    if protection=="assignment":duplicate["region_source"]="manual-selection"
    if protection=="executed":duplicate["function_verification"]={"executed":True}
    if protection=="quarantined":duplicate.update(status="quarantined",quarantine={"active":True})
    knowledge.save_control(directory,duplicate)
    if protection=="workflow":
        knowledge.write_markdown(directory/"workflows/use.md",dict(kind="workflow",id="use",control_id=duplicate["id"]),"")
    if protection=="session":
        session=directory/"learning/session.json";session.parent.mkdir(exist_ok=True)
        import json
        session.write_text(json.dumps(dict(control_ids=[duplicate["id"]])),encoding="utf-8")
    result=scan(layout,root)
    assert len(records(root))==2 and result["archived_component_records"]==0
    assert result["component_reconciliation"]["retained"][0]["control_id"]==duplicate["id"]


@pytest.mark.parametrize("legacy_component",["native"],indirect=True)
def test_reconciliation_requires_successfully_saved_fresh_owner(legacy_component,monkeypatch):
    layout,root,duplicate,owner=legacy_component
    save=knowledge.save_control
    def fail(directory,record,**kw):
        if record["id"]==owner["id"]:raise OSError("cannot save")
        return save(directory,record,**kw)
    monkeypatch.setattr(knowledge,"save_control",fail)
    with pytest.raises(RuntimeError):scan(layout,root)
    assert {r["id"] for r in records(root)}=={duplicate["id"],owner["id"]}


@pytest.mark.parametrize("legacy_component",["visual"],indirect=True)
@pytest.mark.parametrize("difference",["region","window","text","geometry","reason"])
def test_reconciliation_does_not_guess_visual_ownership(legacy_component,difference):
    layout,root,duplicate,_=legacy_component
    if difference=="region":duplicate["region_id"]="another-region"
    if difference=="window":duplicate["window_scope"]={"kind":"owned","title":"Other"}
    if difference=="text":duplicate["observed_value"]="Another label"
    if difference=="geometry":duplicate["normalized_rect"]={"left":.7,"top":.1,"right":.8,"bottom":.2}
    if difference=="reason":duplicate["verification"]["reason"]="point_lookup_failed"
    knowledge.save_control(knowledge.app_dir("chosen-app",root),duplicate)
    result=scan(layout,root)
    assert len(records(root))==2 and result["archived_component_records"]==0


def test_missing_uia_text_remains_an_independent_visual_record(local,monkeypatch):
    layout,root,_window,_button,detections,*_=local
    detections[:]=[element(1,"text-label",(20,100,100,125),"Status")]
    monkeypatch.setattr(utils,"get_control_info",lambda *a,**kw:([],None))
    result=scan(layout,root)
    record=records(root)[0]
    assert result["visual_only_observations"]==1 and record["observed_value"]=="Status"
    assert record["control_type"]=="VisualElement" and not record["location"]["Xpath"]


@pytest.mark.parametrize("kind",["GroupControl","ToolBarControl","WindowControl","MenuControl"])
def test_layout_hits_are_only_visual_observations(local,kind):
    layout,root,_window,button,*_=local
    button.ControlTypeName=kind
    result=scan(layout,root)
    assert result["uia_controls_seen"]==0
    assert all(r["control_type"]=="VisualElement" and not r["location"]["Xpath"] for r in records(root))
    assert all(r["verification"]["reason"]=="layout_container" for r in records(root))


def test_independent_ocr_text_control_is_saved(local,monkeypatch):
    layout,root,window,_button,detections,*_=local
    label=FakeControl("Label","TextControl",(20,100,100,125));label._parent=window
    detections[:]=[element(1,"text",(20,100,100,125),"Label")]
    monkeypatch.setattr(utils,"get_control_info",lambda x,y,**kw:([dict(ControlType="WindowControl",Name="Example"),
                          dict(ControlType="TextControl",Name="Label")],label))
    scan(layout,root)
    assert records(root)[0]["control_type"]=="TextControl"
    assert records(root)[0]["observed_value"]=="Label"


def test_foreign_window_and_missing_points_never_gain_native_locations(local,monkeypatch):
    layout,root,_window,button,*_=local
    other=FakeControl("Other","WindowControl",(0,0,400,300),[button])
    scan(layout,root)
    assert all(r["verification"]["reason"]=="outside_selected_window" for r in records(root))
    monkeypatch.setattr(utils,"get_control_info",lambda x,y,**kw:([],None))
    scan(layout,root)
    assert len(records(root))==2
    assert all(not r["location"]["Xpath"] for r in records(root))


def test_empty_detection_does_not_fall_back_or_quarantine_existing(local):
    layout,root,_window,_button,detections,*_=local
    first=scan(layout,root)
    detections.clear()
    second=scan(layout,root)
    assert second["controls_saved_this_scan"]==0 and second["controls_retained_unobserved"]==1
    assert {r["id"] for r in records(root)}==set(first["observed_control_ids"])


def test_inference_error_does_not_overwrite_control_references(local,monkeypatch):
    layout,root,*_=local
    scan(layout,root)
    before=records(root)
    monkeypatch.setattr(local_image_worker,"analyze",lambda *a,**kw:(_ for _ in ()).throw(RuntimeError("no local runtime")))
    with pytest.raises(RuntimeError,match="no local runtime"):scan(layout,root)
    assert records(root)==before


def test_relearning_preserves_human_semantics_for_native_and_visual_controls(local,monkeypatch):
    layout,root,_window,_button,detections,*_=local
    # Independent text without its own UIA node must remain human-editable.
    detections[1]=element(2,"text-label",(20,100,100,125),"Status")
    info=utils.get_control_info
    monkeypatch.setattr(utils,"get_control_info",lambda x,y,**kw:([],None) if y>90 else info(x,y,**kw))
    scan(layout,root)
    directory=knowledge.app_dir("chosen-app",root)
    saved=records(root)
    for record in saved:
        record.update(semantic_source="manual",semantic_name="人工名称",intent="manual-label",description="我写的说明")
        knowledge.save_control(directory,record)
    result=scan(layout,root)
    assert result["controls_saved_this_scan"]==2
    assert not any("KeyError" in f.get("error","") for f in result["failures"])
    assert all(r["semantic_name"]=="人工名称" and r["description"]=="我写的说明" for r in records(root))


def test_screen_origin_is_added_once_including_negative_monitors(local,monkeypatch):
    layout,root,window,button,detections,_calls,points=local
    for control in (window,button):
        r=control.BoundingRectangle
        r.left-=800;r.right-=800;r.top+=50;r.bottom+=50
    monkeypatch.setattr(scanner,"_window_rect",lambda _w:dict(left=-800,top=50,right=-400,bottom=350,width=400,height=300))
    scan(layout,root)
    assert points==[(-700,110),(-700,107)]
    assert any(r["control_type"]=="ButtonControl" for r in records(root))


@pytest.mark.parametrize("referenced",[False,True])
def test_only_unused_legacy_layout_records_are_archived_with_images(local,referenced):
    layout,root,*_=local
    directory=knowledge.initialize_app("chosen-app","Example",root)
    image=directory/"images/controls/legacy.png";image.parent.mkdir(parents=True,exist_ok=True)
    Image.new("RGB",(20,20),"black").save(image)
    knowledge.save_control(directory,dict(id="legacy",app_id="chosen-app",page_id="manual-main",region_id="toolbar",
        control_type="GroupControl",semantic_name="Layout",name="Layout",actions=[],scan_strategy="manual-regions",
        semantic_source="uia-metadata",status="observed",image="images/controls/legacy.png",location={},
        normalized_rect=dict(left=0,top=0,right=.5,bottom=.1)))
    if referenced:
        knowledge.write_markdown(directory/"workflows/use.md",dict(kind="workflow",id="use",control_id="legacy"),"")
    result=scan(layout,root)
    assert result["archived_layout_records"]==int(not referenced)
    assert any(r["id"]=="legacy" for r in records(root))==referenced
    if not referenced:
        archive=next((directory/".easy_uiauto/archive").rglob("legacy.md"))
        saved,_body=knowledge.read_markdown(archive)
        assert (directory/saved["image"]).is_file()


def test_permission_errors_from_point_method_are_not_mislabeled_as_missing(local,monkeypatch):
    layout,root,*_=local
    def denied(*a,**kw):raise PermissionError("UIA E_ACCESSDENIED")
    monkeypatch.setattr(utils,"get_control_info",denied)
    with pytest.raises(PermissionError,match="UIA E_ACCESSDENIED"):scan(layout,root)
    assert records(root)==[]


@pytest.mark.parametrize("raise_errors",[False,True])
def test_point_method_keeps_legacy_result_and_balances_com_on_permission_failure(monkeypatch,raise_errors):
    events=[]
    monkeypatch.setattr(utils,"CoInitialize",lambda:events.append("init"))
    monkeypatch.setattr(utils,"CoUninitialize",lambda:events.append("uninit"))
    monkeypatch.setattr(utils,"push_message",lambda _m:None)
    monkeypatch.setattr(utils.uiautomation,"SetGlobalSearchTimeout",lambda _t:None)
    def denied(*a):raise PermissionError("E_ACCESSDENIED")
    monkeypatch.setattr(utils.uiautomation,"ControlFromPoint",denied)
    if raise_errors:
        with pytest.raises(PermissionError,match="E_ACCESSDENIED"):utils.get_control_info(10,20,raise_errors=True)
    else:assert utils.get_control_info(10,20)==([],None)
    assert events==["init","uninit"]


@pytest.mark.parametrize("reverse", [False, True])
@pytest.mark.parametrize("text_only", [False, True])
def test_search_text_becomes_one_native_edit_control(local, monkeypatch, reverse, text_only):
    layout, root, _window, search, detections, *_ = local
    search.Name = "model_serach"
    search.ControlTypeName = "EditControl"
    search.ClassName = "SearchLineEdit"
    monkeypatch.setattr(utils, "get_control_info", lambda *a, **kw: ([
        dict(ControlType="WindowControl", Name="Example"),
        dict(ControlType="EditControl", Name="model_serach", ClassName="SearchLineEdit")], search))
    detections[:] = [element(1, "text-label", (65,45,135,70), "请输入关键词")]
    if not text_only:
        detections.append(element(2, "graphic-control", (40,30,160,90)))
    if reverse:
        detections.reverse()
    result = scan(layout, root)
    saved = records(root)
    assert len(saved) == result["annotated_controls"] == 1
    assert saved[0]["control_type"] == "EditControl"
    assert saved[0]["entity_type"] == "ui-element"
    assert saved[0]["semantic_role"] == "control"
    assert "set-text" in saved[0]["actions"]
    assert saved[0]["observed_value"] == "请输入关键词"
    assert len(saved[0]["visual_components"]) == len(detections)
    assert not result["failures"]


@pytest.mark.parametrize("reverse", [False, True])
@pytest.mark.parametrize("confirmed", [False, True])
def test_padded_ocr_icon_needs_independent_same_widget_confirmation(local, reverse, confirmed):
    layout, root, _window, button, detections, *_ = local
    # Native icon is 16x16; padded OCR "Q" is 26x22 (44.76% overlap).
    button.BoundingRectangle = type(button.BoundingRectangle)(left=100,top=40,right=116,bottom=56)
    detections[:] = [element(1, "text-label", (98,36,124,58), "Q")]
    if confirmed:
        detections.append(element(2, "graphic-control", (100,40,116,56)))
    if reverse:
        detections.reverse()
    result = scan(layout, root)
    saved = records(root)
    assert len(saved) == result["annotated_controls"] == 1
    if confirmed:
        assert saved[0]["control_type"] == "ButtonControl"
        assert saved[0]["entity_type"] == "ui-element"
        assert not result["failures"]
        label = next(c for c in saved[0]["visual_components"] if c.get("observed_value") == "Q")
        assert label["component_binding"] == "same-native-widget"
    else:
        assert saved[0]["control_type"] == "VisualElement"
        assert result["failures"][0]["reason"] == "geometry_rejected"



def test_relearning_archives_padded_ocr_only_after_native_confirmation(local):
    layout, root, _window, button, detections, *_ = local
    button.BoundingRectangle = type(button.BoundingRectangle)(left=100,top=40,right=116,bottom=56)
    detections[:] = [element(1, "text-label", (98,36,124,58), "Q")]
    scan(layout, root)
    duplicate = records(root)[0]
    detections.append(element(2, "graphic-control", (100,40,116,56)))
    result = scan(layout, root)
    saved = records(root)
    assert len(saved) == 1 and saved[0]["control_type"] == "ButtonControl"
    assert result["component_reconciliation"]["archived"] == [
        dict(control_id=duplicate["id"], owner_control_id=saved[0]["id"])]
