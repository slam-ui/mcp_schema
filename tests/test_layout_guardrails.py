from __future__ import annotations

import sys
import unittest
from pathlib import Path
from unittest.mock import patch


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import server  # noqa: E402
from pipeline import qa_visio_rules as qa_rules  # noqa: E402


class LayoutGuardrailTests(unittest.TestCase):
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

    def test_endpoint_stubs_are_recomputed_for_each_clearance_candidate(self) -> None:
        stub_clearances = []
        route_clearances = []

        def stub(point, _port, _scene_id, _obstacles, clearance):
            stub_clearances.append(clearance)
            return [[point[0], point[1]], [point[0] + clearance, point[1]]]

        def route(start, end, _boxes, clearance):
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


if __name__ == "__main__":
    unittest.main()
