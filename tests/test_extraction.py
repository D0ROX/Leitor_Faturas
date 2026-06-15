from __future__ import annotations

import unittest

from app import (
    extract_services,
    fill_missing_service_counts,
    period_dates_from_text,
    quantity_from_cost,
    report_month_line,
    service_description,
    target_month,
    validate_extraction,
)


class ServiceCountInferenceTest(unittest.TestCase):
    def test_quantity_from_cost_uses_invoice_rounding(self) -> None:
        self.assertEqual(quantity_from_cost(0.1223, 119.24), 975)
        self.assertEqual(quantity_from_cost(0.1223, 25.44), 208)
        self.assertEqual(quantity_from_cost(0.7570, 55.26), 73)
        self.assertEqual(quantity_from_cost(0.0804, 0.0), 0)

    def test_quantity_from_cost_rejects_inconsistent_values(self) -> None:
        self.assertIsNone(quantity_from_cost(3.0, 10.0))
        self.assertIsNone(quantity_from_cost(0.0, 10.0))
        self.assertIsNone(quantity_from_cost(None, 10.0))
        self.assertIsNone(quantity_from_cost(1.0, None))

    def test_fill_missing_counts_prefers_costs_over_ambiguous_text(self) -> None:
        services = [
            {
                "tipo": "Tipo I",
                "descricao": "Impressoes e copias e P/B A4",
                "impresso_no_mes": None,
                "custo_unitario": 0.1223,
                "total": 119.24,
            },
            {
                "tipo": "Tipo III",
                "descricao": "Impressoes e copias e P/B A4",
                "impresso_no_mes": None,
                "custo_unitario": 0.1223,
                "total": 25.44,
            },
        ]

        fill_missing_service_counts("Impressoes e copias e P/B A4 208", services)

        self.assertEqual(services[0]["impresso_no_mes"], 975)
        self.assertEqual(services[1]["impresso_no_mes"], 208)

    def test_fill_missing_counts_uses_unique_description_text(self) -> None:
        services = [
            {
                "tipo": "Tipo III",
                "descricao": "Impressoes e copias e COLOR A3",
                "impresso_no_mes": None,
                "custo_unitario": None,
                "total": None,
            },
        ]

        fill_missing_service_counts("Impressoes e copias e COLOR A3 73", services)

        self.assertEqual(services[0]["impresso_no_mes"], 73)

    def test_fill_missing_counts_ignores_duplicate_description_text_without_cost(self) -> None:
        services = [
            {
                "tipo": "Tipo I",
                "descricao": "Impressoes e copias e P/B A4",
                "impresso_no_mes": None,
                "custo_unitario": None,
                "total": None,
            },
            {
                "tipo": "Tipo III",
                "descricao": "Impressoes e copias e P/B A4",
                "impresso_no_mes": None,
                "custo_unitario": None,
                "total": None,
            },
        ]

        fill_missing_service_counts("Impressoes e copias e P/B A4 208", services)

        self.assertIsNone(services[0]["impresso_no_mes"])
        self.assertIsNone(services[1]["impresso_no_mes"])

    def test_extract_services_reads_raw_table_layout(self) -> None:
        raw_text = """
        TIPO II Impressoes e copias e P/B A4 R$ 0,0804 599.489
        48.198,92R$
        Tipo IV Impressoes e copias e P/B A4 R$ 0,0804 1.744.618
        140.267,29R$
        Tipo V Impressoes e copias e COLOR A4 R$ 0,3769 8.606
        3.243,60R$
        Tipo III Impressoes e copias e MONO A4 R$ 0,1222 387
        47,29R$
        """

        services = extract_services(raw_text, [])

        self.assertEqual(
            [
                (service["tipo"], service["descricao"], service["impresso_no_mes"])
                for service in services
            ],
            [
                ("Tipo II", "Impressoes e copias e P/B A4", 599489),
                ("Tipo IV", "Impressoes e copias e P/B A4", 1744618),
                ("Tipo V", "Impressoes e copias e COLOR A4", 8606),
                ("Tipo III", "Impressoes e copias e MONO A4", 387),
            ],
        )

    def test_period_dates_from_text_accepts_short_dates(self) -> None:
        self.assertEqual(
            period_dates_from_text("PERIODO 09/04 A 30/04/2025"),
            ("09/04/2025", "30/04/2025"),
        )
        self.assertEqual(
            period_dates_from_text("PERIODO 09/04/2025 A 30/4/2025"),
            ("09/04/2025", "30/04/2025"),
        )
        self.assertEqual(
            period_dates_from_text("PERÍODO DO RELATÓRIO - 01/02/2026 À 28 /02/2026"),
            ("01/02/2026", "28/02/2026"),
        )

    def test_service_description_uses_cost_when_visual_text_conflicts(self) -> None:
        service = {"custo_unitario": 0.3785}

        self.assertEqual(
            service_description(service, "Impressoes e copias e P/B A4"),
            "Impressões e cópias e COLOR A4",
        )

    def test_target_month_prefers_invoice_competence(self) -> None:
        self.assertEqual(
            target_month(
                {
                    "texto": "PERÍODO DO RELATÓRIO - 01/07/2025 À 31/07/2025",
                    "competencia": "Agosto 2025",
                    "fim": "31/07/2025",
                }
            ),
            (8, 2025),
        )

    def test_report_month_line_reads_standalone_month(self) -> None:
        self.assertEqual(
            report_month_line("PERÍODO DO RELATÓRIO - 01/07/2025 À 31/07/2025\nAgosto 2025", []),
            "Agosto 2025",
        )

    def test_validate_extraction_confirms_line_and_invoice_totals(self) -> None:
        services = [
            {
                "tipo": "Tipo II",
                "descricao": "Impressoes e copias e P/B A4",
                "impresso_no_mes": 599489,
                "custo_unitario": 0.0804,
                "total": 48198.92,
            },
            {
                "tipo": "Tipo III",
                "descricao": "Impressoes e copias e COLOR A3",
                "impresso_no_mes": 88,
                "custo_unitario": 0.7538,
                "total": 66.33,
            },
        ]

        result = validate_extraction("Total 599.577 48.265,25R$", services)

        self.assertEqual(result["status"], "ok")
        self.assertEqual(result["resumo"]["atencao"], 0)

    def test_validate_extraction_warns_when_line_total_diverges(self) -> None:
        services = [
            {
                "tipo": "Tipo II",
                "descricao": "Impressoes e copias e P/B A4",
                "impresso_no_mes": 10,
                "custo_unitario": 0.0804,
                "total": 10.00,
            },
        ]

        result = validate_extraction("Total 10 10,00R$", services)

        self.assertEqual(result["status"], "atencao")
        self.assertGreater(result["resumo"]["atencao"], 0)


if __name__ == "__main__":
    unittest.main()
