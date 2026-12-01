from __future__ import annotations

import math
import sys
import unittest
from pathlib import Path
from unittest.mock import patch


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "pipeline"))

import server  # noqa: E402
from pipeline import build_scheme_from_summary as scheme_builder  # noqa: E402
from pipeline import build_scheme_book_from_summaries as book_builder  # noqa: E402
from pipeline import qa_visio_rules as qa_rules  # noqa: E402


class LayoutGuardrailTests(unittest.TestCase):
    def test_summary_requires_explicit_source_review_before_build(self) -> None:
        with self.assertRaisesRegex(ValueError, "source.review_status"):
            scheme_builder.validate_source_review_status({"review_status": "pending"})

        self.assertEqual(
            scheme_builder.validate_source_review_status({"review_status": "manual_checked"}),
            "manual_checked")
        self.assertEqual(
            scheme_builder.validate_source_review_status({"review_status": "synthetic_fixture"}),
            "synthetic_fixture")

    def test_manual_source_review_requires_every_entity_and_interface_id(self) -> None:
        summary = {
            "objects": [{"id": "site"}],
            "subobjects": [{"id": "cabinet"}],
            "elements": [{"id": "switch", "interfaces": [{"id": "port_1"}]}],
            "links": [{"id": "wire_1"}],
            "annotations": [{"id": "note_1"}],
        }
        expected = ["cabinet", "note_1", "port_1", "site", "switch", "wire_1"]
        source = {"review_status": "manual_checked", "reviewed_ids": expected}
        self.assertEqual(scheme_builder.validate_source_review_inventory(source, summary), expected)
        with self.assertRaisesRegex(ValueError, "missing 1: port_1"):
            scheme_builder.validate_source_review_inventory(
                {"review_status": "manual_checked", "reviewed_ids": [x for x in expected if x != "port_1"]},
                summary)
        with self.assertRaisesRegex(ValueError, "unexpected 1: guessed_device"):
            scheme_builder.validate_source_review_inventory(
                {"review_status": "manual_checked", "reviewed_ids": expected + ["guessed_device"]},
                summary)
        with self.assertRaisesRegex(ValueError, "duplicate IDs"):
            scheme_builder.validate_source_review_inventory(
                {"review_status": "manual_checked", "reviewed_ids": expected + ["site"]}, summary)
        self.assertEqual(scheme_builder.validate_source_review_inventory(
            {"review_status": "synthetic_fixture"}, summary), [])

    def test_pending_source_can_only_build_as_explicit_unreviewed_draft(self) -> None:
        summary = {"objects": [], "subobjects": [], "elements": [{"id": "device", "interfaces": [{"id": "port"}]}],
                   "links": [{"id": "wire"}], "annotations": []}
        with self.assertRaisesRegex(ValueError, "source.review_status"):
            scheme_builder.validate_source_review_status({"review_status": "pending"})
        self.assertEqual(scheme_builder.validate_source_review_status(
            {"review_status": "pending"}, allow_pending=True), "pending")
        self.assertEqual(scheme_builder.validate_source_review_inventory(
            {"review_status": "pending", "reviewed_ids": ["device", "port"]}, summary,
            allow_pending=True), ["device", "port"])
        with self.assertRaisesRegex(ValueError, "contain only IDs"):
            scheme_builder.validate_source_review_inventory(
                {"review_status": "pending", "reviewed_ids": ["device", "not_in_summary"]}, summary,
                allow_pending=True)

    def test_book_build_status_keeps_real_sheets_pending_visual_review(self) -> None:
        self.assertEqual(book_builder.classify_book_status(["manual_checked"], 0, 0, False),
                         "built_pending_visual_review")
        self.assertEqual(book_builder.classify_book_status(["synthetic_fixture"], 0, 0, False),
                         "synthetic_test_complete")
        self.assertEqual(book_builder.classify_book_status(["manual_checked"], 1, 0, False),
                         "built_with_qa_errors")

    def test_qa_source_status_requires_explicit_reviewed_inventory(self) -> None:
        self.assertEqual(qa_rules.source_topology_status_from_inventory(
            {"scheme.vsdx": {"pages": {}}}, ["scheme.vsdx"]),
            "not_verified_without_inventory_or_manual_pdf_review")
        self.assertEqual(qa_rules.source_topology_status_from_inventory(
            {"scheme.vsdx": {"source_review_status": "manual_checked", "pages": {}}},
            ["scheme.vsdx"]), "manually_checked_source_summary")
        self.assertEqual(qa_rules.source_topology_status_from_inventory(
            {"scheme.vsdx": {"source_review_status": "synthetic_fixture", "pages": {}}},
            ["scheme.vsdx"]), "synthetic_fixture_not_source_verified")

    def test_summary_builder_moves_subobject_and_all_ports_below_owner_title(self) -> None:
        summary = {
            "canvas_size_in": [20.0, 10.0],
            "objects": [{"id": "site", "title": "Site", "bbox_norm": [0.1, 0.1, 0.9, 0.9],
                         "title_bbox_norm": [0.15, 0.12, 0.65, 0.25]}],
            "subobjects": [{"id": "cabinet", "parent_id": "site", "title": "Cabinet",
                            "bbox_norm": [0.2, 0.2, 0.4, 0.7],
                            "title_bbox_norm": [0.21, 0.21, 0.39, 0.25]}],
            "elements": [{"id": "device", "object_id": "site", "subobject_id": "cabinet",
                          "label": "Device", "frame_bbox_norm": [0.22, 0.3, 0.38, 0.6],
                          "icon_bbox_norm": [0.24, 0.32, 0.36, 0.42],
                          "label_bbox_norm": [0.23, 0.45, 0.37, 0.58],
                          "interfaces": [{"id": "port", "side": "left", "text": "GE 0/1",
                                          "bbox_norm": [0.2, 0.42, 0.22, 0.44]}]}],
        }

        corrections = scheme_builder.repair_embedded_title_collisions(summary)

        moved_groups = [item for item in corrections if item.get("moved_group_id")]
        self.assertEqual(len(moved_groups), 1)
        self.assertEqual(moved_groups[0]["moved_group_id"], "cabinet")
        self.assertAlmostEqual(moved_groups[0]["delta_y_in"], 0.58, places=5)
        self.assertGreaterEqual(summary["subobjects"][0]["bbox_norm"][1],
                                summary["objects"][0]["title_bbox_norm"][3])
        self.assertAlmostEqual(summary["elements"][0]["frame_bbox_norm"][1], 0.358, places=5)
        self.assertAlmostEqual(summary["elements"][0]["interfaces"][0]["bbox_norm"][1], 0.478, places=5)

    def test_summary_preexpands_one_line_interfaces_before_owner_titles(self) -> None:
        summary = {
            "canvas_size_in": [10.0, 5.0],
            "objects": [{"id": "site", "title": "Site", "bbox_norm": [0.05, 0.05, 0.95, 0.95],
                         "title_bbox_norm": [0.1, 0.07, 0.8, 0.12]}],
            "subobjects": [{"id": "cabinet", "parent_id": "site", "title": "Cabinet",
                            "bbox_norm": [0.2, 0.2, 0.47, 0.8],
                            "title_bbox_norm": [0.21, 0.21, 0.35, 0.25]}],
            "elements": [{"id": "device", "object_id": "site", "subobject_id": "cabinet",
                          "label": "Device", "frame_bbox_norm": [0.3, 0.3, 0.44, 0.6],
                          "icon_bbox_norm": [0.31, 0.32, 0.43, 0.42],
                          "label_bbox_norm": [0.31, 0.48, 0.43, 0.58],
                          "interfaces": [{"id": "port", "side": "right", "text": "GE 0/0/10",
                                          "bbox_norm": [0.44, 0.43, 0.46, 0.47]}]}],
            "links": [{"id": "wire", "from": "port", "to": "external",
                       "route_points_norm": [[0.46, 0.45], [0.8, 0.45]]}],
        }

        corrections = scheme_builder._preexpand_interfaces_and_owner_frames(summary)

        cabinet = summary["subobjects"][0]["bbox_norm"]
        self.assertTrue(any(item["kind"] == "interface_tag_expand_for_one_line" for item in corrections))
        self.assertTrue(any(item["kind"] == "owner_frame_expand_for_interface_containment" and
                            item["owner_id"] == "cabinet" for item in corrections))
        placed_port = scheme_builder._summary_interface_bbox_norm(summary["elements"][0],
                                                                  summary["elements"][0]["interfaces"][0])
        self.assertGreater(cabinet[2], placed_port[2])
        self.assertNotIn("route_points_norm", summary["links"][0])

    def test_summary_owner_contains_rotated_bottom_interface_as_visio_places_it(self) -> None:
        summary = {
            "canvas_size_in": [10.0, 5.0],
            "objects": [{"id": "site", "title": "Site", "bbox_norm": [0.05, 0.05, 0.95, 0.95],
                         "title_bbox_norm": [0.1, 0.07, 0.8, 0.12]}],
            "subobjects": [{"id": "cabinet", "parent_id": "site", "title": "Cabinet",
                            "bbox_norm": [0.2, 0.2, 0.6, 0.72],
                            "title_bbox_norm": [0.21, 0.21, 0.35, 0.25]}],
            "elements": [{"id": "device", "object_id": "site", "subobject_id": "cabinet",
                          "label": "Device", "frame_bbox_norm": [0.4, 0.4, 0.55, 0.65],
                          "icon_bbox_norm": [0.41, 0.42, 0.54, 0.5],
                          "label_bbox_norm": [0.41, 0.56, 0.54, 0.63],
                          "interfaces": [{"id": "bottom", "side": "bottom", "text": "GE 0/1",
                                          "bbox_norm": [0.467, 0.64, 0.481, 0.70]}]}],
        }

        scheme_builder._preexpand_interfaces_and_owner_frames(summary)

        element = summary["elements"][0]
        owner = summary["subobjects"][0]["bbox_norm"]
        tag = scheme_builder._summary_interface_bbox_norm(element, element["interfaces"][0])
        self.assertAlmostEqual(tag[1], element["frame_bbox_norm"][3])
        self.assertGreaterEqual(owner[3] + 1e-8, tag[3] + 0.02 / 5.0)

    def test_summary_builder_stops_when_title_clearance_has_no_safe_local_move(self) -> None:
        summary = {
            "canvas_size_in": [20.0, 10.0],
            "objects": [{"id": "site", "title": "Site", "bbox_norm": [0.1, 0.1, 0.9, 0.5],
                         "title_bbox_norm": [0.15, 0.12, 0.65, 0.25]}],
            "subobjects": [{"id": "cabinet", "parent_id": "site", "title": "Cabinet",
                            "bbox_norm": [0.2, 0.2, 0.4, 0.49],
                            "title_bbox_norm": [0.21, 0.21, 0.39, 0.25]}],
            "elements": [],
        }

        with self.assertRaisesRegex(ValueError, "Cannot auto-clear title 'site' from child block 'cabinet'"):
            scheme_builder.repair_embedded_title_collisions(summary)

    def test_summary_builder_repositions_subobject_title_and_expands_frame_around_device_ports(self) -> None:
        summary = {
            "canvas_size_in": [20.0, 10.0],
            "objects": [{"id": "site", "title": "Site", "bbox_norm": [0.05, 0.05, 0.95, 0.95],
                         "title_bbox_norm": [0.1, 0.07, 0.4, 0.1]}],
            "subobjects": [
                {"id": "cabinet", "parent_id": "site", "title": "Cabinet",
                 "bbox_norm": [0.2, 0.2, 0.6, 0.56],
                 "title_bbox_norm": [0.22, 0.3, 0.58, 0.36]},
                {"id": "lower_cabinet", "parent_id": "site", "title": "Lower",
                 "bbox_norm": [0.3, 0.6, 0.8, 0.8],
                 "title_bbox_norm": [0.31, 0.61, 0.55, 0.64]},
            ],
            "elements": [{"id": "device", "object_id": "site", "subobject_id": "cabinet",
                          "label": "Device", "frame_bbox_norm": [0.4, 0.21, 0.56, 0.45],
                          "icon_bbox_norm": [0.42, 0.23, 0.54, 0.31],
                          "label_bbox_norm": [0.41, 0.37, 0.55, 0.44],
                          "interfaces": [{"id": "port", "side": "bottom", "text": "GE 0/1",
                                          "bbox_norm": [0.47, 0.45, 0.49, 0.53]},
                                         {"id": "right_port", "side": "right", "text": "GE 0/2",
                                          "bbox_norm": [0.56, 0.37, 0.61, 0.39]}]}],
            "links": [{"id": "wire", "from": "port", "to": "external",
                       "route_points_norm": [[0.48, 0.53], [0.9, 0.53]]}],
            "annotations": [{"id": "vlan_note", "kind": "text", "text": "VLAN 150",
                             "font_size_pt": 5.0, "bbox_norm": [0.42, 0.24, 0.52, 0.27]}],
        }

        corrections = scheme_builder.repair_embedded_title_collisions(summary)

        cabinet = summary["subobjects"][0]
        device = summary["elements"][0]
        self.assertTrue(any(item["kind"] == "subobject_title_reposition" for item in corrections))
        self.assertAlmostEqual(cabinet["title_bbox_norm"][1], 0.202, places=5)
        self.assertFalse(scheme_builder._boxes_overlap_xy(
            device["frame_bbox_norm"], cabinet["title_bbox_norm"], 0.08 / 20.0, 0.08 / 10.0))
        self.assertGreater(cabinet["bbox_norm"][2], device["interfaces"][1]["bbox_norm"][2])
        self.assertGreater(cabinet["bbox_norm"][3], device["interfaces"][0]["bbox_norm"][3])
        self.assertEqual(summary["links"][0]["route_points_norm"], [[0.48, 0.53], [0.9, 0.53]])
        self.assertEqual(summary["annotations"][0]["text"], "VLAN 150")
        self.assertEqual(summary["annotations"][0]["bbox_norm"], [0.42, 0.24, 0.52, 0.27])
        self.assertFalse(scheme_builder._boxes_overlap_xy(
            cabinet["title_bbox_norm"], summary["annotations"][0]["bbox_norm"],
            0.08 / 20.0, 0.08 / 10.0))

    def test_summary_builder_reflows_zone_boundary_and_downstream_site(self) -> None:
        summary = {
            "canvas_size_in": [20.0, 10.0],
            "objects": [
                {"id": "site", "title": "Site", "bbox_norm": [0.1, 0.1, 0.9, 0.7],
                 "title_bbox_norm": [0.15, 0.12, 0.65, 0.25]},
                {"id": "lower_site", "title": "Lower", "bbox_norm": [0.1, 0.7, 0.5, 0.95],
                 "title_bbox_norm": [0.12, 0.71, 0.35, 0.74]},
            ],
            "subobjects": [{"id": "cabinet", "parent_id": "site", "title": "Cabinet",
                            "bbox_norm": [0.2, 0.2, 0.4, 0.6],
                            "title_bbox_norm": [0.21, 0.21, 0.39, 0.25]}],
            "elements": [
                {"id": "device", "object_id": "site", "subobject_id": "cabinet", "label": "Device",
                 "frame_bbox_norm": [0.22, 0.3, 0.38, 0.5], "icon_bbox_norm": [0.24, 0.32, 0.36, 0.4],
                 "label_bbox_norm": [0.23, 0.42, 0.37, 0.48],
                 "interfaces": [{"id": "port", "side": "right", "text": "GE 0/1",
                                 "bbox_norm": [0.38, 0.38, 0.4, 0.4]}]},
                {"id": "lower_device", "object_id": "lower_site", "label": "Lower device",
                 "frame_bbox_norm": [0.2, 0.75, 0.4, 0.87], "icon_bbox_norm": [0.22, 0.77, 0.38, 0.82],
                 "label_bbox_norm": [0.22, 0.83, 0.38, 0.86],
                 "interfaces": [{"id": "lower_port", "side": "left", "text": "GE 0/2",
                                 "bbox_norm": [0.18, 0.79, 0.2, 0.81]}]},
            ],
            "links": [{"id": "link", "from": "port", "to": "lower_port",
                       "route_points_norm": [[0.4, 0.4], [0.18, 0.8]]}],
            "annotations": [
                {"id": "zone_rdu_label", "kind": "text", "text": "RDU zone",
                 "bbox_norm": [0.15, 0.62, 0.35, 0.64]},
                {"id": "zone_spmes_label", "kind": "text", "text": "SPMES zone",
                 "bbox_norm": [0.4, 0.62, 0.6, 0.64]},
                {"id": "zone_rdu_boundary_arrow", "kind": "line",
                 "points_norm": [[0.1, 0.66], [0.4, 0.66]]},
                {"id": "zone_spmes_boundary_arrow", "kind": "line",
                 "points_norm": [[0.4, 0.66], [0.8, 0.66]]},
                {"id": "lower_note", "kind": "text", "text": "Lower note",
                 "bbox_norm": [0.2, 0.8, 0.35, 0.82]},
                {"id": "zone_spmes_lower_label", "kind": "text", "text": "Lower zone",
                 "bbox_norm": [0.35, 0.9, 0.55, 0.92]},
                {"id": "zone_spmes_lower_arrow", "kind": "line",
                 "points_norm": [[0.0, 0.94], [0.9, 0.94]]},
            ],
        }

        corrections = scheme_builder.repair_embedded_title_collisions(summary)

        self.assertEqual(summary["subobjects"][0]["bbox_norm"][1], 0.2)
        self.assertTrue(any(item["kind"] == "object_title_reposition" for item in corrections))
        title_box = summary["objects"][0]["title_bbox_norm"]
        cabinet_box = summary["subobjects"][0]["bbox_norm"]
        self.assertFalse(scheme_builder._boxes_overlap_xy(
            title_box, cabinet_box, 0.08 / 20.0, 0.08 / 10.0))
        self.assertEqual(summary["objects"][1]["bbox_norm"][1], 0.7)
        self.assertEqual(summary["annotations"][0]["bbox_norm"][1], 0.62)
        self.assertEqual(summary["annotations"][2]["points_norm"][0][1], 0.66)

    def test_qa_detects_auxiliary_line_crossing_a_wire(self) -> None:
        crossing = qa_rules.segment_intersection_point(
            (0.0, 1.0), (3.0, 1.0), (1.5, 0.0), (1.5, 2.0))
        self.assertIsNotNone(crossing)
        self.assertAlmostEqual(crossing[0], 1.5)
        self.assertAlmostEqual(crossing[1], 1.0)
        self.assertIsNone(qa_rules.segment_intersection_point(
            (0.0, 1.0), (3.0, 1.0), (0.0, 1.1), (3.0, 1.1)))
        self.assertIsNotNone(qa_rules.segment_intersection_point(
            (0.0, 1.0), (3.0, 1.0), (1.0, 1.0), (2.0, 1.0)))

    def test_text_notes_do_not_push_standalone_device_across_page(self) -> None:
        element = {
            "scene_id": "ttk_cloud",
            "element_frame_bbox_page_in": [7.491, 6.742, 9.7095, 7.4524],
            "icon_bbox_page_in": [7.549, 7.2044, 9.6515, 7.4214],
            "label_bbox_page_in": [7.5345, 6.773, 9.666, 7.0959],
            "interfaces": [
                {"scene_id": "ttk_top", "side": "top", "width_in": 0.311,
                 "height_in": 0.14, "offset_in": 0.0},
                {"scene_id": "ttk_left", "side": "left", "width_in": 0.311,
                 "height_in": 0.14, "offset_in": 0.0},
            ],
        }
        objects = [
            {"scene_id": "upper", "bbox_page_in": [1.318, 7.841, 12.497, 14.592]},
            {"scene_id": "lower", "bbox_page_in": [1.318, 3.9334, 8.4956, 7.042]},
        ]
        annotations = [{"scene_id": "movable_note", "kind": "text",
                        "bbox_page_in": [9.9, 6.89, 11.55, 7.24]}]

        interface_fixes = server._auto_place_interface_labels(
            [element], objects, [], [], annotations)
        fixes = server._auto_place_standalone_elements(
            [element], objects, [], [], annotations)

        self.assertEqual(len(fixes), 1)
        self.assertTrue(interface_fixes)
        self.assertLessEqual(
            (fixes[0]["delta_x_in"] ** 2 + fixes[0]["delta_y_in"] ** 2) ** 0.5,
            1.5,
        )
        self.assertEqual(fixes[0]["cleared_blockers"], ["lower"])

    def test_owned_device_moves_inside_parent_without_expanding_parent(self) -> None:
        owner = {"scene_id": "site", "bbox_page_in": [0.0, 0.0, 10.0, 10.0]}
        original_owner = owner["bbox_page_in"][:]
        element = {
            "scene_id": "device",
            "object_id": "site",
            "element_frame_bbox_page_in": [4.0, 0.2, 5.0, 1.2],
            "icon_bbox_page_in": [4.1, 0.4, 4.9, 0.8],
            "label_bbox_page_in": [4.1, 0.85, 4.9, 1.05],
            "interfaces": [{"scene_id": "port", "side": "bottom", "width_in": 0.3,
                            "height_in": 0.14, "offset_in": 0.0}],
        }

        fixes = server._fit_elements_to_owner_bounds(
            [element], [owner], [], [], [])

        self.assertEqual(len(fixes), 1)
        self.assertAlmostEqual(fixes[0]["delta_y_in"], 0.12, places=5)
        self.assertEqual(owner["bbox_page_in"], original_owner)
        interface_bbox = server._element_group_geometry(element)[1]["bbox"]
        self.assertGreaterEqual(interface_bbox[1], 0.02 - 1e-8)

    def test_standalone_device_fails_when_no_local_clearance_exists(self) -> None:
        element = {
            "scene_id": "trapped",
            "element_frame_bbox_page_in": [4.0, 4.0, 6.0, 6.0],
            "icon_bbox_page_in": [4.2, 4.2, 5.8, 5.2],
            "label_bbox_page_in": [4.2, 5.3, 5.8, 5.8],
            "interfaces": [],
        }
        objects = [
            {"scene_id": "lower_wall", "bbox_page_in": [0.0, 0.0, 10.0, 5.95]},
            {"scene_id": "upper_wall", "bbox_page_in": [0.0, 6.05, 10.0, 10.0]},
        ]

        with self.assertRaisesRegex(ValueError, "local 1.5 in search radius"):
            server._auto_place_standalone_elements([element], objects, [], [], [])

        self.assertEqual(element["element_frame_bbox_page_in"], [4.0, 4.0, 6.0, 6.0])

    def test_route_clearance_is_never_reduced_below_visible_floor(self) -> None:
        _, used_clearance, _ = server._orthogonal_route_with_clearance_search(
            (0.0, 0.0), (3.0, 2.0), [], requested_clearance=0.01)

        self.assertEqual(used_clearance, 0.04)

    def test_direct_orthogonal_route_skips_visibility_graph(self) -> None:
        with patch.object(server.heapq, "heappop", side_effect=AssertionError("graph search used")):
            route = server._orthogonal_route_around_boxes(
                (0.0, 0.0), (4.0, 3.0), [(1.0, 1.0, 3.0, 2.0)],
                clearance=0.06, bounds=(0.0, 0.0, 10.0, 10.0))

        self.assertEqual(route, [[0.0, 0.0], [0.0, 3.0], [4.0, 3.0]])

    def test_wire_detour_stays_inside_page_bounds(self) -> None:
        route = server._orthogonal_route_around_boxes(
            (2.0, 5.0), (8.0, 5.0), [(4.0, 0.0, 6.0, 6.0)],
            clearance=0.06, bounds=(0.0, 0.0, 10.0, 10.0))

        self.assertTrue(all(0.0 <= x <= 10.0 and 0.0 <= y <= 10.0 for x, y in route))
        self.assertTrue(any(y > 6.0 for _, y in route))

    def test_wire_route_does_not_use_false_lane_at_page_edge_of_blocker(self) -> None:
        obstacle = (4.0, -5.0, 6.0, 1.9)
        route = server._orthogonal_route_around_boxes(
            (2.0, 1.0), (8.0, 1.0), [obstacle], clearance=0.06,
            bounds=(0.0, 0.0, 10.0, 10.0))

        self.assertTrue(any(y > 1.9 for _, y in route))
        expanded = (obstacle[0] - 0.06, obstacle[1] - 0.06,
                    obstacle[2] + 0.06, obstacle[3] + 0.06)
        for first, last in zip(route, route[1:]):
            self.assertFalse(server._segment_enters_bbox(first, last, expanded))

    def test_endpoint_stubs_are_recomputed_for_each_clearance_candidate(self) -> None:
        stub_clearances = []
        route_clearances = []

        def stub(point, _port, _scene_id, _obstacles, clearance, bounds=None):
            stub_clearances.append(clearance)
            return [[point[0], point[1]], [point[0] + clearance, point[1]]]

        def route(start, end, _boxes, clearance, bounds=None):
            route_clearances.append(clearance)
            if clearance > 0.04:
                raise ValueError("route requires the minimum clear lane")
            return [[start[0], start[1]], [end[0], end[1]]]

        with patch.object(server, "_find_clear_endpoint_stub_path", side_effect=stub), \
                patch.object(server, "_orthogonal_route_around_boxes", side_effect=route):
            points, used_clearance, attempts = server._orthogonal_route_with_endpoint_clearance_search(
                (0.0, 0.0), (3.0, 2.0), {"side": "right"}, "source",
                {"side": "left"}, "target", [], requested_clearance=0.08)

        self.assertEqual(used_clearance, 0.04)
        self.assertEqual(route_clearances, [0.08, 0.06, 0.05, 0.04])
        self.assertEqual(stub_clearances, [0.08, 0.08, 0.06, 0.06, 0.05, 0.05, 0.04, 0.04])
        self.assertEqual(len(points), 4)
        self.assertEqual(attempts[-1]["result"], "routed")

    def test_unflagged_annotation_lines_are_routed_around_device_frames(self) -> None:
        annotations = [{
            "scene_id": "zone_boundary",
            "kind": "line",
            "points_page_in": [[0.0, 0.0], [4.0, 0.0]],
            "line_width_pt": 1.0,
        }]
        obstacles = [{"scene_id": "device_frame", "kind": "element_frame",
                      "bbox_page_in": [1.0, -0.5, 2.0, 0.5]}]

        repairs = server._route_auto_line_annotations(
            annotations, obstacles, {}, {}, {}, {})

        self.assertEqual(len(repairs), 1)
        self.assertTrue(annotations[0]["_auto_routed_by_builder"])
        self.assertGreater(len(annotations[0]["points_page_in"]), 2)
        for a, b in zip(annotations[0]["points_page_in"], annotations[0]["points_page_in"][1:]):
            self.assertFalse(server._segment_enters_bbox(a, b, (1.0, -0.5, 2.0, 0.5)))
        self.assertTrue(any(item["kind"] == "annotation_line" for item in obstacles))

    def test_annotation_leader_avoids_connected_wire_exit_corridors(self) -> None:
        interface_meta = {
            "port_right": {"side": "right", "center_x_page_in": 1.0,
                           "center_y_page_in": 0.0, "width_in": 0.4,
                           "height_in": 0.1, "rotation_deg": 0.0},
        }
        connected_wires = [{"scene_id": "wire_1", "source_interface_id": "port_right",
                            "source_side": "right", "target_interface_id": "other_port",
                            "target_side": "left", "route_clearance_in": 0.08}]
        annotations = [{"scene_id": "leader", "kind": "line",
                        "points_page_in": [[1.25, -0.5], [1.25, 0.5]],
                        "line_width_pt": 1.0}]

        repairs = server._route_auto_line_annotations(
            annotations, [], {}, {}, {}, interface_meta=interface_meta,
            connected_wires=connected_wires)

        self.assertEqual(len(repairs), 1)
        exit_box = (1.2 - 0.04, -0.006 - 0.04,
                    1.2 + 0.08 + 0.012 + 0.04, 0.006 + 0.04)
        for first, last in zip(annotations[0]["points_page_in"],
                               annotations[0]["points_page_in"][1:]):
            self.assertFalse(server._segment_enters_bbox(first, last, exit_box))

    def test_annotation_route_stays_inside_page_bounds(self) -> None:
        annotations = [{"scene_id": "leader", "kind": "line",
                        "points_page_in": [[1.0, 2.0], [4.0, 2.0]],
                        "line_width_pt": 1.0}]
        obstacles = [{"scene_id": "blocked_center", "kind": "icon",
                      "bbox_page_in": [2.0, 1.5, 3.0, 2.5]}]

        server._route_auto_line_annotations(
            annotations, obstacles, {}, {}, {},
            page_bounds={"page_width_in": 5.0, "page_height_in": 5.0})

        route = annotations[0]["points_page_in"]
        self.assertGreater(len(route), 2)
        for x, y in route:
            self.assertGreaterEqual(x, 0.0)
            self.assertLessEqual(x, 5.0)
            self.assertGreaterEqual(y, 0.0)
            self.assertLessEqual(y, 5.0)

    def test_annotation_lines_relocate_blocked_start_and_end_anchors(self) -> None:
        obstacle = {"scene_id": "device_frame", "kind": "element_frame",
                    "bbox_page_in": [1.0, -0.5, 2.0, 0.5]}
        for points, endpoint_index, adjustment_name in (
            ([[1.5, 0.0], [4.0, 0.0]], 0, "start_anchor_adjustment"),
            ([[0.0, 0.0], [1.5, 0.0]], 1, "end_anchor_adjustment"),
        ):
            with self.subTest(endpoint=adjustment_name):
                annotations = [{"scene_id": "zone_boundary", "kind": "line",
                               "points_page_in": points[:], "line_width_pt": 1.0}]
                repairs = server._route_auto_line_annotations(
                    annotations, [obstacle.copy()], {}, {}, {}, {})

                self.assertEqual(len(repairs), 1)
                adjustment = repairs[0][adjustment_name]
                self.assertIsNotNone(adjustment)
                moved = annotations[0]["points_page_in"][endpoint_index]
                self.assertEqual(moved, adjustment["to"])
                left, bottom, right, top = obstacle["bbox_page_in"]
                self.assertFalse(left < moved[0] < right and bottom < moved[1] < top)

    def test_target_leader_tries_another_text_edge_when_nearest_approach_is_blocked(self) -> None:
        annotations = [
            {"scene_id": "note", "kind": "text", "bbox_page_in": [5.0, 4.0, 6.0, 5.0]},
            {"scene_id": "note_leader", "kind": "line", "target_text_id": "note",
             "points_page_in": [[5.5, 7.0], [5.5, 4.5]], "line_width_pt": 1.0},
        ]
        obstacles = [{"scene_id": "ceiling_frame", "kind": "object",
                      "bbox_page_in": [4.5, 5.1, 6.5, 6.5]}]

        repairs = server._route_auto_line_annotations(annotations, obstacles, {}, {}, {}, {})

        self.assertEqual(len(repairs), 1)
        self.assertNotEqual(repairs[0]["target_approach_side"], "top")
        for first, last in zip(annotations[1]["points_page_in"], annotations[1]["points_page_in"][1:]):
            self.assertFalse(server._segment_enters_bbox(first, last, obstacles[0]["bbox_page_in"]))

    def test_target_leader_scores_the_route_from_approach_to_text(self) -> None:
        annotations = [
            {"scene_id": "note", "kind": "text", "bbox_page_in": [4.0, 4.0, 6.0, 5.0]},
            {"scene_id": "note_leader", "kind": "line", "target_text_id": "note",
             "points_page_in": [[7.0, 7.0], [5.0, 6.0]], "line_width_pt": 1.0},
        ]
        obstacles = [{"scene_id": "top_barrier", "kind": "text",
                      "bbox_page_in": [3.9, 5.04, 6.1, 5.08]}]

        routes = server._route_auto_line_annotations(
            annotations, obstacles, {}, {}, {},
            page_bounds={"page_width_in": 10.0, "page_height_in": 10.0})

        leader = annotations[1]
        route_length = sum(math.dist(first, last)
                           for first, last in zip(leader["points_page_in"],
                                                  leader["points_page_in"][1:]))
        self.assertNotEqual(routes[0]["target_approach_side"], "top")
        self.assertLess(route_length, 4.0)
        for first, last in zip(leader["points_page_in"], leader["points_page_in"][1:]):
            self.assertFalse(server._segment_enters_bbox(
                first, last, obstacles[0]["bbox_page_in"], clearance=0.02))

    def test_target_leader_relocates_text_when_every_approach_is_blocked(self) -> None:
        annotations = [
            {"scene_id": "target", "kind": "text", "text": "Target label",
             "bbox_page_in": [4.0, 4.0, 6.0, 4.2]},
            {"scene_id": "upper_note", "kind": "text", "text": "Upper note",
             "bbox_page_in": [3.5, 4.3, 6.5, 4.5]},
            {"scene_id": "lower_note", "kind": "text", "text": "Lower note",
             "bbox_page_in": [3.5, 3.7, 6.5, 3.9]},
            {"scene_id": "leader", "kind": "line", "target_text_id": "target",
             "points_page_in": [[5.0, 7.0], [5.0, 6.0]], "allowed_obstacle_ids": ["site"]},
        ]
        obstacles = [
            {"scene_id": "site", "kind": "object", "bbox_page_in": [0.0, 0.0, 10.0, 10.0]},
            {"scene_id": "top_approach", "kind": "text", "bbox_page_in": [3.0, 4.3, 7.0, 4.34]},
            {"scene_id": "bottom_approach", "kind": "text", "bbox_page_in": [3.0, 3.86, 7.0, 3.9]},
            {"scene_id": "left_approach", "kind": "icon", "bbox_page_in": [3.84, 4.0, 3.92, 4.2]},
            {"scene_id": "right_approach", "kind": "icon", "bbox_page_in": [6.08, 4.0, 6.16, 4.2]},
        ]

        routes = server._route_auto_line_annotations(
            annotations, obstacles, {}, {}, {}, interface_meta={})

        target = next(item for item in annotations if item["scene_id"] == "target")
        self.assertNotEqual(target["bbox_page_in"], [4.0, 4.0, 6.0, 4.2])
        self.assertIsNotNone(routes[0]["target_text_reposition"])
        target_point = routes[0]["target_point_page_in"]
        left, bottom, right, top = target["bbox_page_in"]
        self.assertTrue(left <= target_point[0] <= right)
        self.assertTrue(bottom <= target_point[1] <= top)

    def test_near_owner_search_retries_offsets_rejected_by_owner_bounds(self) -> None:
        annotations = [
            {"scene_id": "target", "kind": "text", "text": "Cable note",
             "bbox_page_in": [4.0, 3.8, 6.0, 4.0]},
            {"scene_id": "leader", "kind": "line", "target_text_id": "target",
             "points_page_in": [[5.0, 5.7], [5.0, 4.5]], "allowed_obstacle_ids": ["site"]},
        ]
        obstacles = [
            {"scene_id": "site", "kind": "object", "bbox_page_in": [1.0, 1.0, 9.0, 5.0]},
            {"scene_id": "wall", "kind": "subobject", "bbox_page_in": [1.0, 4.2, 9.0, 5.0]},
        ]

        routes = server._route_auto_line_annotations(
            annotations, obstacles, {}, {}, {},
            page_bounds={"page_width_in": 10.0, "page_height_in": 10.0})

        target = annotations[0]
        leader = annotations[1]
        self.assertIsNotNone(routes[0]["target_text_reposition"])
        self.assertGreater(target["bbox_page_in"][1], 5.0)
        self.assertLess(target["bbox_page_in"][3], 5.5)
        route_length = sum(math.dist(first, last)
                           for first, last in zip(leader["points_page_in"],
                                                  leader["points_page_in"][1:]))
        self.assertLess(route_length, 2.0)

    def test_target_leader_relocates_when_only_route_is_an_excessive_detour(self) -> None:
        annotations = [
            {"scene_id": "target", "kind": "text", "text": "Cable note",
             "bbox_page_in": [3.8, 4.0, 4.8, 4.2]},
            {"scene_id": "leader", "kind": "line", "target_text_id": "target",
             "points_page_in": [[7.8, 4.1], [7.8, 4.5]], "allowed_obstacle_ids": ["site"]},
        ]
        obstacles = [
            {"scene_id": "site", "kind": "object", "bbox_page_in": [0.0, 0.0, 10.0, 10.0]},
            {"scene_id": "wall", "kind": "subobject", "bbox_page_in": [5.3, 0.2, 6.3, 8.0]},
        ]

        routes = server._route_auto_line_annotations(
            annotations, obstacles, {}, {}, {},
            page_bounds={"page_width_in": 10.0, "page_height_in": 10.0})

        target = next(item for item in annotations if item["scene_id"] == "target")
        leader = next(item for item in annotations if item["scene_id"] == "leader")
        route_length = sum(math.dist(first, last)
                           for first, last in zip(leader["points_page_in"],
                                                  leader["points_page_in"][1:]))
        self.assertNotEqual(target["bbox_page_in"], [3.8, 4.0, 4.8, 4.2])
        self.assertLess(route_length, 3.0)
        self.assertIsNotNone(routes[0]["target_text_reposition"])


if __name__ == "__main__":
    unittest.main()
