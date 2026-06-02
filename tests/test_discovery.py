import importlib.util
import json
import sys
import unittest
from pathlib import Path
from unittest.mock import patch


def load_main_module():
    module_path = Path(__file__).resolve().parents[1] / "main.py"
    spec = importlib.util.spec_from_file_location("gmaps_main_test", module_path)
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


class FakeElement:
    def __init__(self, text: str = "", aria_label: str = ""):
        self.text = text
        self._aria_label = aria_label

    def get_attribute(self, name: str) -> str:
        if name == "aria-label":
            return self._aria_label
        return ""


class DiscoveryPlanTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.mod = load_main_module()

    def test_selected_manual_queries_preserve_order_and_skip_blanks(self):
        with patch.object(
            self.mod,
            "MANUAL_SEARCH_QUERIES",
            [" Fotografo Torino ", "", "Wedding Torino", "  ", "Brand Milano"],
        ):
            self.assertEqual(
                self.mod.selected_manual_queries(),
                ["Fotografo Torino", "Wedding Torino", "Brand Milano"],
            )

    def test_select_queries_for_run_uses_cli_queries(self):
        self.assertEqual(
            self.mod.select_queries_for_run([" Fotografo Torino ", "", "Wedding Torino"]),
            ["Fotografo Torino", "Wedding Torino"],
        )

    def test_select_queries_for_run_uses_query_file_then_cli_queries(self):
        query_file = Path(__file__).resolve().parents[1] / ".tmp-tests" / "queries.txt"
        query_file.parent.mkdir(parents=True, exist_ok=True)
        query_file.write_text("# ignored\nFotografo Torino\n\nWedding Torino\n", encoding="utf-8")

        try:
            queries = self.mod.select_queries_for_run(["Brand Milano"], query_file)
        finally:
            if query_file.exists():
                query_file.unlink()

        self.assertEqual(queries, ["Fotografo Torino", "Wedding Torino", "Brand Milano"])

    def test_parse_args_rejects_removed_positional_query(self):
        with self.assertRaises(SystemExit):
            self.mod.parse_args(["Psicologo Milano"])

    def test_parse_search_target_keeps_exact_manual_query(self):
        search_target = self.mod.parse_search_target("Psicologo Milano")

        self.assertEqual(search_target.raw_query, "Psicologo Milano")
        self.assertEqual(search_target.discovery_query, "Psicologo Milano")
        self.assertEqual(search_target.topic, "")
        self.assertEqual(search_target.city, "")
        self.assertEqual(search_target.parser_mode, "manual_exact")
        self.assertEqual(search_target.frontier_mode, "raw_only")

    def test_build_discovery_query_pool_stays_raw_only_even_with_candidates(self):
        search_target = self.mod.parse_search_target("Psicologo Milano")
        metro_candidates = [
            self.mod.MetroLocationCandidate(name="Milano Centro", kind="district", distance_km=2.0, relevance=9.0)
        ]
        expansion = self.mod.DiscoveryExpansion(
            district_candidates=("Milano Centro",),
            municipality_candidates=("Sesto San Giovanni",),
            maps_query_variants=("Psicologo Milano centro",),
        )

        query_pool = self.mod.build_discovery_query_pool(search_target, metro_candidates, expansion)

        self.assertEqual(len(query_pool), 1)
        self.assertEqual(query_pool[0].query, "Psicologo Milano")
        self.assertEqual(query_pool[0].source_type, "base")
        self.assertEqual(query_pool[0].family, "raw")

    def test_prepare_discovery_campaign_returns_single_manual_query(self):
        search_target, query_pool, locality_phrases = self.mod.prepare_discovery_campaign("Psicologo Milano")

        self.assertEqual(search_target.raw_query, "Psicologo Milano")
        self.assertEqual(locality_phrases, [])
        self.assertEqual(len(query_pool), 1)
        self.assertEqual(query_pool[0].query, "Psicologo Milano")
        self.assertEqual(query_pool[0].source_type, "manual")
        self.assertEqual(query_pool[0].family, "manual")

    def test_build_listing_search_query_falls_back_to_business_name_when_city_is_missing(self):
        query = self.mod.build_listing_search_query(
            {
                "name": "Studio One",
                "search_query_seed": "Psicologo Milano",
                "search_city": "",
            }
        )

        self.assertEqual(query, "Studio One")

    def test_build_listing_search_query_uses_explicit_city_when_present(self):
        query = self.mod.build_listing_search_query(
            {
                "name": "Studio One",
                "search_city": "Milano",
            }
        )

        self.assertEqual(query, "Studio One Milano")

    def test_write_phase1_checkpoint_uses_manual_diagnostics_and_roundtrips_runtime(self):
        mod = self.mod
        query_pool = [
            mod.DiscoveryQueryPlan(
                query="Psicologo Milano",
                source_type="manual",
                family="manual",
                score=100.0,
            )
        ]
        runtime = mod.DiscoveryQueryRuntime(
            base_results_url="https://example.com/maps",
            cumulative_unique_gain=12,
            tile_retry_counts={"z10 (+0,+1)": 2},
            stop_reasons=["tile_skipped_after_retries"],
        )
        search_target = mod.parse_search_target("Psicologo Milano")
        checkpoint_path = Path(__file__).resolve().parents[1] / ".tmp-tests" / "manual_phase1_checkpoint.json"
        checkpoint_path.parent.mkdir(parents=True, exist_ok=True)
        if checkpoint_path.exists():
            checkpoint_path.unlink()

        try:
            mod.write_phase1_checkpoint(
                checkpoint_path,
                search_target=search_target,
                query_pool=query_pool,
                locality_phrases=[],
                completed_query_indices={1},
                all_listings=[{"id": "listing-1", "name": "Studio One"}],
                seen_ids={"listing-1"},
                reason="unit-test",
                active_query_index=1,
                query_runtimes={1: runtime},
            )

            payload = json.loads(checkpoint_path.read_text(encoding="utf-8"))
            self.assertEqual(payload["manual_query_inputs"], ["Psicologo Milano"])
            self.assertNotIn("locality_lookup_results", payload)
            self.assertEqual(
                payload["diagnostics"],
                {
                    "query_mode": "manual_exact",
                    "raw_query": "Psicologo Milano",
                    "discovery_query": "Psicologo Milano",
                    "query_count": 1,
                    "frontier_mode": "raw_only",
                },
            )

            loaded = mod.load_phase1_checkpoint(checkpoint_path, query_pool)
        finally:
            if checkpoint_path.exists():
                checkpoint_path.unlink()

        loaded_listings, loaded_seen_ids, completed_indices, query_runtimes, active_query_index = loaded
        self.assertEqual(len(loaded_listings), 1)
        self.assertEqual(loaded_seen_ids, {"listing-1"})
        self.assertEqual(completed_indices, {1})
        self.assertEqual(active_query_index, 1)
        self.assertIn(1, query_runtimes)
        self.assertEqual(query_runtimes[1].cumulative_unique_gain, 12)
        self.assertEqual(query_runtimes[1].tile_retry_counts["z10 (+0,+1)"], 2)

    def test_load_phase1_checkpoint_accepts_legacy_payload_shape(self):
        mod = self.mod
        query_pool = [
            mod.DiscoveryQueryPlan(
                query="Psicologo Milano",
                source_type="manual",
                family="manual",
                score=100.0,
            )
        ]
        checkpoint_path = Path(__file__).resolve().parents[1] / ".tmp-tests" / "legacy_phase1_checkpoint.json"
        checkpoint_path.parent.mkdir(parents=True, exist_ok=True)
        legacy_payload = {
            "diagnostics": {
                "parser_mode": "heuristic",
                "validated_city": "Milano",
                "frontier_mode": "metro_expansion",
            },
            "query_pool": [
                {
                    "query": "Psicologo Milano",
                    "source_type": "base",
                    "family": "city",
                    "location_label": "Milano",
                    "score": 100.0,
                }
            ],
            "locality_lookup_results": ["Brera"],
            "completed_query_indices": [1],
            "query_runtimes": {
                "1": {
                    "base_results_url": "https://example.com/legacy",
                    "cumulative_unique_gain": 7,
                }
            },
            "deduped_discovered_listings": [{"id": "legacy-1", "name": "Legacy Studio"}],
            "seen_ids": ["legacy-1"],
            "active_query_index": 1,
        }
        checkpoint_path.write_text(json.dumps(legacy_payload, indent=2), encoding="utf-8")

        try:
            loaded = mod.load_phase1_checkpoint(checkpoint_path, query_pool)
        finally:
            if checkpoint_path.exists():
                checkpoint_path.unlink()

        loaded_listings, loaded_seen_ids, completed_indices, query_runtimes, active_query_index = loaded
        self.assertEqual(len(loaded_listings), 1)
        self.assertEqual(loaded_seen_ids, {"legacy-1"})
        self.assertEqual(completed_indices, {1})
        self.assertEqual(active_query_index, 1)
        self.assertEqual(query_runtimes[1].cumulative_unique_gain, 7)

    def test_main_uses_cli_query_list_only(self):
        run_context = self.mod.RunContext(
            queries=("Manual Query", "Second Query"),
            main_query="Manual Query",
            started_at=self.mod.datetime(2026, 4, 22, 10, 30, 0),
            output_dir=Path("results/manual_query_2026-04-22_10-30-00"),
        )
        batch_result = self.mod.BatchRunResult(
            run_context=run_context,
            combined_records=[],
            combined_output_path=run_context.output_dir / "manual_query_combined.xlsx",
        )

        with patch.object(
            self.mod,
            "parse_args",
            return_value=self.mod.argparse.Namespace(
                max_workers=2,
                max_results=10,
                discovery_target=10,
                country_prefix="",
                queries=[" Manual Query ", "", "Second Query"],
                queries_file=None,
                output_dir=None,
            ),
        ), patch.object(
            self.mod,
            "ensure_runtime_preflight",
            return_value="/usr/bin/google-chrome",
        ), patch.object(
            self.mod,
            "create_run_context",
            return_value=run_context,
        ) as create_run_context_mock, patch.object(
            self.mod,
            "run_queries_sequentially",
            return_value=batch_result,
        ) as run_queries_mock, patch.object(self.mod, "log"):
            self.mod.main()

        create_run_context_mock.assert_called_once_with(["Manual Query", "Second Query"])
        run_queries_mock.assert_called_once_with(
            ["Manual Query", "Second Query"],
            max_workers=2,
            run_context=run_context,
        )

    def test_parse_address_components_keeps_italian_unit_fragments_in_street(self):
        cases = [
            (
                "Via Milano, 12/A, 20062 Cassano d'Adda MI, Italië",
                {
                    "street": "Via Milano, 12/A",
                    "city": "Cassano d'Adda",
                    "state": "MI",
                    "country": "Italië",
                },
            ),
            (
                "Centro di Psicologia, Via Torino, 24/11, 20063 Cernusco sul Naviglio MI, Italië",
                {
                    "street": "Centro di Psicologia, Via Torino, 24/11",
                    "city": "Cernusco sul Naviglio",
                    "state": "MI",
                    "country": "Italië",
                },
            ),
            (
                "Via Giuseppe Mussi, 4/scala B piano terra, 20154 Milano MI, Italië",
                {
                    "street": "Via Giuseppe Mussi, 4/scala B piano terra",
                    "city": "Milano",
                    "state": "MI",
                    "country": "Italië",
                },
            ),
            (
                "Studio Dott. Landolfi, viale Europa, 25 c/o, 20041 Bussero MI, Italië",
                {
                    "street": "Studio Dott. Landolfi, viale Europa, 25 c/o",
                    "city": "Bussero",
                    "state": "MI",
                    "country": "Italië",
                },
            ),
            (
                "c/o Spazio Enea, Via Lario, 30, 20138 Milano MI, Italië",
                {
                    "street": "c/o Spazio Enea, Via Lario, 30",
                    "city": "Milano",
                    "state": "MI",
                    "country": "Italië",
                },
            ),
        ]

        for address, expected in cases:
            with self.subTest(address=address):
                self.assertEqual(self.mod.parse_address_components(address), expected)

    def test_category_validation_accepts_psychology_labels_and_rejects_name_like_noise(self):
        self.assertEqual(self.mod.extract_valid_category_and_tags("psicologo", strict=True), ("psicologo", ""))
        self.assertEqual(self.mod.extract_valid_category_and_tags("psicologa", strict=True), ("psicologa", ""))
        self.assertEqual(
            self.mod.extract_valid_category_and_tags("Psicoterapeuta EMDR", strict=True),
            ("Psicoterapeuta EMDR", ""),
        )
        self.assertEqual(
            self.mod.extract_valid_category_and_tags("Euriclinique (già Key Clinic)", strict=True),
            ("", ""),
        )

    def test_extract_category_and_tags_prefers_explicit_maps_category_and_preserves_exact_text(self):
        with patch.object(self.mod, "find_all_elements", return_value=[FakeElement(text="psicologa")]), patch.object(
            self.mod,
            "extract_detail_text_lines",
            return_value=["Euriclinique (già Key Clinic)", "Psychologist"],
        ):
            category, tags = self.mod.extract_category_and_tags(object(), "Studio Example")

        self.assertEqual(category, "psicologa")
        self.assertEqual(tags, "")

    def test_extract_category_and_tags_uses_strict_fallback_for_detail_lines(self):
        with patch.object(self.mod, "find_all_elements", return_value=[]), patch.object(
            self.mod,
            "extract_detail_text_lines",
            return_value=["Euriclinique (già Key Clinic)", "psicologa"],
        ):
            category, tags = self.mod.extract_category_and_tags(object(), "Studio Example")

        self.assertEqual(category, "psicologa")
        self.assertEqual(tags, "")

    def test_prepare_directory_dataframe_preserves_corrected_address_and_category_fields(self):
        address = "Centro di Psicologia, Via Torino, 24/11, 20063 Cernusco sul Naviglio MI, Italië"
        address_parts = self.mod.parse_address_components(address)
        raw_dataframe = self.mod.pd.DataFrame(
            [
                {
                    "Name": "Psicologia e psicoterapia - Dott.ssa Kraslavski Alexandra",
                    "Category": "psicologa",
                    "Tags": "Psychotherapist",
                    "Address": address,
                    "Street Address": address_parts["street"],
                    "City": address_parts["city"],
                    "State/Province": address_parts["state"],
                    "Website": "https://www.alexandrapsicologa.it/",
                },
                {
                    "Name": "No Explicit Category Studio",
                    "Category": "",
                    "Tags": "psicologo",
                    "Address": "Via Milano, 12/A, 20062 Cassano d'Adda MI, Italië",
                    "Street Address": "Via Milano, 12/A",
                    "City": "Cassano d'Adda",
                    "State/Province": "MI",
                    "Website": "",
                },
            ]
        )

        directory_dataframe = self.mod.prepare_directory_dataframe(raw_dataframe)

        first_row = directory_dataframe.iloc[0].to_dict()
        self.assertEqual(first_row["Category"], "psicologa")
        self.assertEqual(first_row["Address"], "Centro di Psicologia, Via Torino, 24/11")
        self.assertEqual(first_row["City"], "Cernusco sul Naviglio")
        self.assertEqual(first_row["State"], "MI")
        self.assertEqual(first_row["ZIP"], "20063")

        second_row = directory_dataframe.iloc[1].to_dict()
        self.assertEqual(second_row["Category"], "")
        self.assertEqual(second_row["Address"], "Via Milano, 12/A")
        self.assertEqual(second_row["City"], "Cassano d'Adda")
        self.assertEqual(second_row["State"], "MI")


if __name__ == "__main__":
    unittest.main()
