import contextlib
import importlib.util
import io
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import numpy as np
import pandas as pd


MODULE_PATH = Path(__file__).resolve().parent / "20260904_Comprehensive_1018.py"
SPEC = importlib.util.spec_from_file_location("comprehensive_1018", MODULE_PATH)
source = importlib.util.module_from_spec(SPEC)
assert SPEC.loader is not None
SPEC.loader.exec_module(source)


class BedsideExportTests(unittest.TestCase):
    def setUp(self):
        self.features = ["Age", "Sex, F0 M1", "BBS1", "Gait_Speed_1_Imputed"]
        self.x = pd.DataFrame(
            [[40, 0, 10, 0.2], [50, 1, np.nan, 0.4], [60, 0, 30, np.nan],
             [70, 1, 40, 0.8], [80, 0, 50, 1.0], [90, 1, 60, 1.2]],
            columns=self.features,
        )
        self.pipe = source._build_lasso_pipeline(self.features)
        self.pipe.set_params(model__n_jobs=1)
        self.pipe.fit(self.x, np.array([80, 90, 130, 170, 190, 220]))

    def test_artifact_fields_and_inference_match_fitted_pipeline(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "model.json"
            source.export_bedside_lasso(self.pipe, path)
            artifact = json.loads(path.read_text(encoding="utf-8"))

        self.assertEqual(set(artifact), {
            "schema_version", "model_id", "model_version", "target", "feature_names",
            "intercept", "coefficients", "imputer_medians", "scaler_means",
            "scaler_scales", "inference_formula",
        })
        self.assertEqual((artifact["schema_version"], artifact["model_id"], artifact["model_version"], artifact["target"]),
                         (1, "BEDSIDE", "20260904_Comprehensive_1018", "6MWT4"))
        self.assertEqual(artifact["feature_names"], self.features)
        numeric = self.pipe.named_steps["prep"].named_transformers_["num"]
        np.testing.assert_array_equal(artifact["imputer_medians"], numeric.named_steps["imputer"].statistics_)
        np.testing.assert_array_equal(artifact["scaler_means"], numeric.named_steps["scaler"].mean_)
        np.testing.assert_array_equal(artifact["scaler_scales"], numeric.named_steps["scaler"].scale_)
        np.testing.assert_array_equal(artifact["coefficients"], self.pipe.named_steps["model"].coef_)
        self.assertEqual(artifact["intercept"], self.pipe.named_steps["model"].intercept_)
        self.assertIn("imputer_medians", artifact["inference_formula"])
        self.assertIn("coefficients", artifact["inference_formula"])

        examples = pd.DataFrame(
            [[55, 1, 22, 0.3], [np.nan, np.nan, np.nan, np.nan], [65, 0, np.nan, 0.9]],
            columns=self.features,
        )
        values = examples.to_numpy()
        imputed = np.where(np.isnan(values), artifact["imputer_medians"], values)
        transformed = (imputed - artifact["scaler_means"]) / artifact["scaler_scales"]
        predictions = artifact["intercept"] + transformed @ artifact["coefficients"]
        np.testing.assert_allclose(predictions, self.pipe.predict(examples), rtol=1e-12, atol=1e-12)

    def test_rejects_mismatched_or_invalid_pipeline_without_writing(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "model.json"
            reordered = source._build_lasso_pipeline(self.features[::-1])
            reordered.set_params(model__n_jobs=1)
            reordered.fit(self.x, np.arange(len(self.x)))
            with self.assertRaises(ValueError):
                source.export_bedside_lasso(reordered, path)
            self.pipe.named_steps["prep"].named_transformers_["num"].named_steps["imputer"].statistics_[0] = np.nan
            with self.assertRaises(ValueError):
                source.export_bedside_lasso(self.pipe, path)
            self.assertFalse(path.exists())

    def test_main_exports_only_when_requested(self):
        frame = self.x.assign(**{"6MWT4": np.arange(len(self.x))})
        result = {
            "base_pipe": self.pipe, "n_patients": len(frame), "n_input_variables": 4,
            "n_final_nonzero_base": 4, "n_stable_selected": 4,
            "cv_r2": 0.0, "cv_mae": 0.0, "train_r2": 0.0, "train_mae": 0.0,
        }
        with tempfile.TemporaryDirectory() as directory:
            input_path = Path(directory) / "placeholder"
            input_path.touch()
            output_path = Path(directory) / "model.json"
            with patch.object(source, "INPUT_XLSX", input_path), \
                 patch.object(source.pd, "read_excel", return_value=frame), \
                 patch.object(source, "extract_fuglsen_outliers"), \
                 patch.object(source, "apply_manual_patient_corrections", return_value=(frame, pd.DataFrame())), \
                 patch.object(source, "audit_and_clean_t1t2_data", return_value=(frame, {"summary_df": pd.DataFrame()})), \
                 patch.object(source, "RETAINED_MODEL_ORDER", [source.BEDSIDE_MODEL]), \
                 patch.object(source, "fit_bootstrap_lasso", return_value=result), \
                 patch.object(source, "compute_ipcw_weights_single_model", side_effect=RuntimeError("stop after Part 1")), \
                 contextlib.redirect_stdout(io.StringIO()):
                with self.assertRaisesRegex(RuntimeError, "stop after Part 1"):
                    source.main()
                self.assertFalse(output_path.exists())
                with self.assertRaisesRegex(RuntimeError, "stop after Part 1"):
                    source.main(export_bedside_path=output_path)
                self.assertTrue(output_path.exists())


if __name__ == "__main__":
    unittest.main()
