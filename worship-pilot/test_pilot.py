import copy
import json
import os
import unittest
from unittest.mock import patch

from bridge import render_event
from worship import HERE, load, make_batch, make_pages


class WorshipPilotTest(unittest.TestCase):
    def setUp(self):
        self.theme = load(HERE / "theme.json")
        self.font = os.environ["FONT_FILE"]
        self.joint = load(HERE / "fictional-joint.json")
        self.draft = load(HERE / "fictional-presentation.json")

    def test_joint_preserves_order_and_paginates(self):
        pages = make_pages(self.joint, self.theme, {}, self.font)
        self.assertEqual([page["item"] for page in pages], [1, 2, 2, 3, 3, 4, 5, 6, 6, 6, 7])
        self.assertEqual([region["lang"] for region in pages[0]["regions"]], ["en", "ko"])
        batch = make_batch(pages, self.theme, self.draft, "f" * 64)["requests"]
        styles = [r["updateTextStyle"]["style"]["fontSize"] for r in batch if "updateTextStyle" in r]
        texts = [r["insertText"]["text"] for r in batch if "insertText" in r]
        self.assertTrue(all(style == {"magnitude": 50, "unit": "PT"} for style in styles))
        self.assertIn("[REVIEW] Verify wording.", texts)
        self.assertFalse(any("Sermon" in text for text in texts))
        self.assertTrue(all(r["updateShapeProperties"]["fields"] == "autofit.autofitType,contentAlignment" for r in batch if "updateShapeProperties" in r))
        self.assertEqual(batch[-1], {"deleteObject": {"objectId": "fictional_seed"}})

    def test_em_only_and_unknown_review(self):
        plan = load(HERE / "fictional-em.json")
        pages = make_pages(plan, self.theme, {}, self.font)
        self.assertTrue(all(r["lang"] == "en" for p in pages for r in p["regions"]))
        self.assertTrue(any("Sermon" in text for p in pages for r in p["regions"] for text in r["lines"]))
        plan["service"] = "UNKNOWN"
        self.assertIn("[REVIEW]", make_pages(plan, self.theme, {}, self.font)[0]["regions"][0]["lines"][0])

    def test_unsafe_layout_or_unresolved_variables_fail(self):
        plan = copy.deepcopy(self.joint)
        plan["items"][0]["en"] = "{{speaker}}"
        with self.assertRaises(ValueError):
            make_pages(plan, self.theme, {}, self.font)
        pages = make_pages(self.joint, self.theme, {}, self.font)
        with self.assertRaises(ValueError):
            make_batch(pages, {**self.theme, "width": 960}, self.draft, "f" * 64)

    def test_bridge_is_fictional_only_and_requires_revision(self):
        event = {"client_payload": {
            "job": "e" * 32, "plan": self.joint,
            "draft": {**self.draft, "presentationId": "fictional_draft", "revisionId": "revision_1"},
        }}
        result = render_event(event, self.font)
        self.assertEqual(len(result["slideIds"]), 11)
        self.assertEqual(json.loads(result["batchJson"])["writeControl"]["requiredRevisionId"], "revision_1")
        del event["client_payload"]["draft"]["revisionId"]
        with self.assertRaises(ValueError):
            render_event(event, self.font)
        event["client_payload"]["draft"]["revisionId"] = "revision_1"
        event["client_payload"]["plan"] = load(HERE / "fictional-em.json")
        with self.assertRaises(ValueError):
            render_event(event, self.font)

    def test_bridge_rejects_empty_or_ambiguous_slide_ids(self):
        event = {"client_payload": {"job": "e" * 32, "plan": self.joint,
                 "draft": {**self.draft, "presentationId": "fictional_draft", "revisionId": "revision_1"}}}
        with patch("bridge.make_batch", return_value={"requests": []}):
            with self.assertRaises(ValueError):
                render_event(event, self.font)


if __name__ == "__main__":
    unittest.main()
