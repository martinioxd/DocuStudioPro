"""Tests del filtro anti-IA y del módulo de privacidad de DocuStudio Pro.

Ejecutar con:
    uv run python -m unittest tests/test_anti_ia_and_privacy.py -v
"""

from __future__ import annotations

import os
import shutil
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from core import ai_engine, anti_ia, privacy
from core.models import Brief


def demo_brief(**overrides: object) -> Brief:
    data: dict[str, object] = dict(
        topic="Plataforma de inventarios para pymes",
        audience="dirección general",
        objective="reducir un 30% el tiempo de gestión",
        tone="ejecutivo",
        focus="pack",
        palette="Corporativo Azul",
        num_sections=6,
    )
    data.update(overrides)
    return Brief(**data)  # type: ignore[arg-type]


class AntiIATests(unittest.TestCase):
    def test_clean_text_quita_cliches(self) -> None:
        dirty = "Es crucial potenciar sinergias robustas en el dinámico mundo actual"
        cleaned = anti_ia.clean_text(dirty)
        self.assertTrue(cleaned)
        self.assertEqual(anti_ia.find_banned(cleaned), [])
        for term in ("crucial", "potenciar", "robustas", "sinergias"):
            self.assertNotIn(term, cleaned.lower())

    def test_apply_anti_ia_es_idempotente_y_deja_auditoria_limpia(self) -> None:
        doc = ai_engine.generate(demo_brief())
        section = next(s for s in doc.sections if s.kind == "content")
        section.title = "Es crucial potenciar sinergias robustas"
        section.bullets = [
            "Esta es una viñeta larguísima con muchísimas palabras que nadie va a leer en una diapositiva jamás de los jamases",
            "Segunda idea",
            "Tercera idea",
            "Cuarta idea sobrante",
            "Quinta idea sobrante",
        ]
        first = ai_engine.apply_anti_ia(doc)
        self.assertTrue(first)
        self.assertEqual(anti_ia.find_banned(section.title), [])
        self.assertLessEqual(len(section.bullets), anti_ia.MAX_BULLETS)
        for bullet in section.bullets:
            self.assertLessEqual(len(bullet.split()), anti_ia.MAX_BULLET_WORDS)
        second = ai_engine.apply_anti_ia(doc)
        self.assertEqual(second, [])
        self.assertEqual(anti_ia.audit_document(doc), [])

    def test_documento_manual_sale_limpio(self) -> None:
        for tone in ("simple", "ejecutivo", "natural", "persuasivo"):
            doc = ai_engine.generate(demo_brief(tone=tone, num_sections=5))
            self.assertGreaterEqual(len(doc.sections), 3)
            self.assertEqual(anti_ia.audit_document(doc), [], f"tono {tone}")

    def test_process_free_text_modos(self) -> None:
        raw = (
            "En el dinámico mundo actual, es crucial potenciar nuestras sinergias "
            "para llevar el proyecto al siguiente nivel.\n\n"
            "Cabe destacar que una plataforma robusta reduce costes un 25% y "
            "acelera las entregas al cliente en menos de 48 horas."
        )
        res_clean = anti_ia.process_free_text(raw, mode="clean")
        self.assertTrue(res_clean["detected_cliches"])
        self.assertEqual(res_clean["remaining_issues"], [])
        self.assertTrue(res_clean["changes"])
        self.assertIn("25%", res_clean["cleaned_text"])

        res_exec = anti_ia.process_free_text(raw, mode="executive")
        self.assertLessEqual(len(res_exec["bullets"]), anti_ia.MAX_BULLETS)
        self.assertEqual(res_exec["remaining_issues"], [])
        for b in res_exec["bullets"]:
            self.assertLessEqual(len(b.split()), anti_ia.MAX_BULLET_WORDS)

        res_sum = anti_ia.process_free_text(raw, mode="summary")
        self.assertTrue(res_sum["title"])
        self.assertEqual(res_sum["remaining_issues"], [])

    def test_detector_ia_en_cuento(self) -> None:
        story = (
            "Había una vez, en un pequeño pueblo, una joven que miraba el cielo bajo un cielo estrellado. "
            "Sin dudarlo, siguió el misterioso resplandor que susurraba su nombre en lo más profundo del bosque. "
            "Con el paso del tiempo, su corazón latía con fuerza y sus ojos brillaron al descubrir una valiosa lección. "
            "Y así fue como entendió el verdadero significado de la amistad."
        )
        sig = anti_ia.analyze_ai_signals(story)
        self.assertGreaterEqual(sig["score"], 55)
        self.assertEqual(sig["level"], "Alto")
        self.assertTrue(sig["detected_cliches"])

        res = anti_ia.process_free_text(story, mode="clean")
        self.assertLess(res["signals_after"]["score"], sig["score"])
        self.assertEqual(res["remaining_issues"], [])

    def test_calibracion_natural_vs_robotico_ia(self) -> None:
        natural = (
            "Ayer tuvimos que reiniciar el router de la oficina porque se cayó dos veces seguidas. "
            "Al principio pensé que era el cable de red, pero no. "
            "Llamamos a soporte técnico y nos dijeron que había una falla en la zona. "
            "A las tres volvió la conexión y pudimos enviar los pedidos pendientes."
        )
        robotico = (
            "En el dinámico entorno tecnológico actual, es fundamental destacar que la adopción "
            "de herramientas digitales constituye un factor determinante para asegurar una ventaja "
            "competitiva sostenible frente a los desafíos del mercado contemporáneo. "
            "Cabe señalar que, a través de un enfoque integral y sólido, las organizaciones logran "
            "transformar sus paradigmas tradicionales, permitiendo optimizar los flujos de trabajo "
            "y garantizando así una eficiencia operativa sin precedentes. "
            "Por otro lado, resulta imperativo subrayar que la era digital exige soluciones de "
            "vanguardia, asegurando la continuidad del negocio. "
            "En última instancia, en conclusión, estas estrategias marcan la diferencia."
        )
        sig_natural = anti_ia.analyze_ai_signals(natural)
        self.assertLessEqual(sig_natural["score"], 25)
        self.assertEqual(sig_natural["level"], "Bajo")

        sig_robotico = anti_ia.analyze_ai_signals(robotico)
        self.assertGreaterEqual(sig_robotico["score"], 80)
        self.assertEqual(sig_robotico["level"], "Alto")

        res = anti_ia.process_free_text(robotico, mode="clean")
        self.assertLessEqual(res["signals_after"]["score"], 25)
        self.assertNotIn("en el dinámico entorno", res["cleaned_text"].lower())
        self.assertNotIn("cabe señalar que", res["cleaned_text"].lower())
        self.assertNotIn("resulta imperativo subrayar", res["cleaned_text"].lower())
        self.assertNotIn("en última instancia", res["cleaned_text"].lower())
        self.assertNotIn("en conclusión", res["cleaned_text"].lower())


class PrivacyTests(unittest.TestCase):
    def test_claves_recuerdo_opcional(self) -> None:
        tmp = Path(tempfile.mkdtemp(prefix="docustudio_privacy_"))
        try:
            with mock.patch.dict(os.environ, {"APPDATA": str(tmp)}):
                self.assertEqual(privacy.load_remembered_keys(), {})
                self.assertTrue(privacy.save_remembered_keys({"gemini": "  clave-123  ", "inventada": "x"}))
                self.assertEqual(privacy.load_remembered_keys(), {"gemini": "clave-123"})
                self.assertTrue(privacy.has_remembered_keys())
                self.assertTrue(privacy.clear_remembered_keys())
                self.assertEqual(privacy.load_remembered_keys(), {})
                self.assertFalse(privacy.has_remembered_keys())
                self.assertFalse(privacy.settings_file().exists())
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_sesion_temporal_se_borra(self) -> None:
        tmp = Path(tempfile.mkdtemp(prefix="docustudio_ses_"))
        try:
            with mock.patch.object(privacy.tempfile, "gettempdir", return_value=str(tmp)), mock.patch.object(privacy, "_session_dir", None):
                session = privacy.start_session()
                self.assertTrue(session.exists())
                self.assertIn(str(tmp), str(session))
                (session / "prueba.bin").write_bytes(b"x" * 2048)
                self.assertGreaterEqual(privacy.session_size_bytes(), 2048)
                privacy.cleanup_session()
                self.assertFalse(session.exists())
                self.assertEqual(privacy.session_size_bytes(), 0)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_autodestruccion_solo_congelado(self) -> None:
        script = privacy.build_erase_script(r"C:\Apps\DocuStudioPro\DocuStudioPro.exe")
        self.assertIn("DocuStudioPro.exe", script)
        self.assertIn("del /f /q", script)
        self.assertFalse(privacy.is_frozen_exe())
        self.assertIsNone(privacy.schedule_self_delete())


if __name__ == "__main__":
    unittest.main(verbosity=2)
