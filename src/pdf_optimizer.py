# pdf_optimizer.py
import logging
import os
import shutil
import tempfile
from pathlib import Path

import pikepdf

from constants import ProcessingError
from utils import resource_path, run_command

logger = logging.getLogger(__name__)

# Ghostscript needs an explicit OutputIntent to embed the PDF/A color profile.
_PDFA_OUTPUT_INTENT = """
[/_objdef {pdfa_icc} /type /stream /OBJ pdfmark
[{pdfa_icc} << /N 3 >> /PUT pdfmark
[{pdfa_icc} OutputICCProfile (r) file /PUT pdfmark
[/_objdef {pdfa_intent} /type /dict /OBJ pdfmark
[{pdfa_intent} <<
    /Type /OutputIntent /S /GTS_PDFA1
    /DestOutputProfile {pdfa_icc} /OutputConditionIdentifier (sRGB)
>> /PUT pdfmark
[{Catalog} << /OutputIntents [{pdfa_intent}] >> /PUT pdfmark
"""


class PdfOptimizer:
    _blank_image_data = b"\xff\xff\xff"

    def _log_status(self, msg):
        if self.q:
            self.q.put(("status", msg))

    def __init__(self, gs_path, cpdf_path, q=None, **kwargs):
        self.gs_path = gs_path
        self.cpdf_path = cpdf_path
        self.ect_path = kwargs.get("ect_path")
        self.q = q
        self.darken_text = kwargs.get("darken_text")
        self.remove_open_action = kwargs.get("remove_open_action")
        self.linearize = kwargs.get("fast_web_view", False)
        self.fast_mode = kwargs.get("fast_mode", False)
        self.safe_mode = kwargs.get("safe_mode", False)
        self.lossless_encoding = kwargs.get("lossless_encoding", False)
        self.preserve_ocr = kwargs.get("preserve_ocr", True)
        self.convert_to_grayscale = kwargs.get("convert_to_grayscale", False)
        self.convert_to_cmyk = kwargs.get("convert_to_cmyk", False)
        self.downsample_threshold_enabled = kwargs.get(
            "downsample_threshold_enabled", False
        )
        self.detect_duplicate_images = kwargs.get("detect_duplicate_images", True)
        self.quantize_colors = kwargs.get("quantize_colors", False)
        self.quantize_level = kwargs.get("quantize_level", 4)
        self.pdfa_compression = kwargs.get("pdfa_compression", False)
        self.pdfa_dpi = kwargs.get("pdfa_dpi", 300)

    def _replace_image_stream(self, obj):
        try:
            if not isinstance(obj, pikepdf.Stream) or obj.get("/Subtype") != "/Image":
                return

            essential_keys = {
                pikepdf.Name.Type,
                pikepdf.Name.Subtype,
                pikepdf.Name.Width,
                pikepdf.Name.Height,
                pikepdf.Name.ColorSpace,
                pikepdf.Name.BitsPerComponent,
            }
            for key in list(obj.keys()):
                if key not in essential_keys:
                    del obj[key]

            obj.Width = 1
            obj.Height = 1
            obj.ColorSpace = pikepdf.Name.DeviceRGB
            obj.BitsPerComponent = 8
            if pikepdf.Name.Filter in obj:
                del obj[pikepdf.Name.Filter]
            if pikepdf.Name.DecodeParms in obj:
                del obj[pikepdf.Name.DecodeParms]

            obj.write(self._blank_image_data)
            logger.info(f"Replaced image {obj.objgen} with a blank pixel.")
        except Exception as e:  # noqa: BLE001
            logger.warning(f"Could not replace image {obj.objgen}: {e}")

    def _optimize_jpeg_stream(self, obj, temp_dir):
        try:
            original_data = obj.read_raw_bytes()
            if not original_data.startswith(b"\xff\xd8"):
                return 0

            temp_jpeg = temp_dir / f"img_{obj.objgen[0]}_{obj.objgen[1]}.jpg"
            temp_jpeg.write_bytes(original_data)
            result = run_command(
                [self.ect_path, "-quiet", "-progressive", "-3", str(temp_jpeg)]
            )
            if result.stderr.strip():
                return 0

            optimized_data = temp_jpeg.read_bytes()
            saved_bytes = len(original_data) - len(optimized_data)
            if (
                saved_bytes <= 0
                or not optimized_data.startswith(b"\xff\xd8")
                or not optimized_data.endswith(b"\xff\xd9")
            ):
                return 0

            # Keep the PDF image dictionary and the JPEG color markers intact.
            obj.write(
                optimized_data, filter=obj.Filter, decode_parms=obj.get("/DecodeParms")
            )
            logger.info("Optimized JPEG %s, saved %d bytes.", obj.objgen, saved_bytes)
            return saved_bytes
        except (OSError, ProcessingError, pikepdf.PdfError, TypeError, ValueError):
            logger.warning("Failed to optimize JPEG stream %s", obj.objgen, exc_info=True)
            return 0

    def _optimize_jpeg_images(self, pdf, temp_dir):
        self._log_status("Optimizing embedded JPEGs with ECT...")
        optimized_bytes = 0
        for obj in pdf.objects:
            if not isinstance(obj, pikepdf.Stream) or obj.get("/Subtype") != "/Image":
                continue
            image_filter = obj.get("/Filter")
            if isinstance(image_filter, pikepdf.Array) and len(image_filter) == 1:
                image_filter = image_filter[0]
            if image_filter == pikepdf.Name.DCTDecode and "/F" not in obj:
                optimized_bytes += self._optimize_jpeg_stream(obj, temp_dir)
        return optimized_bytes

    def _post_process_pdf(self, pdf_path_in, pdf_path_out, strip_metadata=False):
        if not self.cpdf_path:
            logger.warning("cpdf not found, skipping post-processing.")
            if pdf_path_in != pdf_path_out:
                shutil.copy2(pdf_path_in, pdf_path_out)
            return

        final_in_path = Path(pdf_path_in)
        final_out_path = Path(pdf_path_out)

        cmd = [self.cpdf_path]
        if self.linearize:
            cmd.append("-l")

        cmd.append(str(final_in_path))

        operations = []
        if self.darken_text:
            operations.append(["-blacktext"])
        if self.remove_open_action:
            operations.append(["-remove-dict-entry", "/OpenAction"])
        if strip_metadata:
            operations.append(["-remove-metadata"])

        operations.append(["-squeeze", "-create-objstm"])

        is_first_op = not self.linearize
        for op in operations:
            if not is_first_op:
                cmd.append("AND")
            cmd.extend(op)
            is_first_op = False

        cmd.extend(["-o", str(final_out_path)])

        try:
            run_command(cmd)
            if not final_out_path.exists() or final_out_path.stat().st_size == 0:
                logger.error(
                    "cpdf processing failed to create output file or file is empty."
                )
                if pdf_path_in != pdf_path_out:
                    shutil.copy2(pdf_path_in, pdf_path_out)
                raise ProcessingError("cpdf post-processing failed.")
        except ProcessingError as e:
            logger.error(f"cpdf processing step failed: {e}")
            if pdf_path_in != pdf_path_out:
                try:
                    shutil.copy2(pdf_path_in, pdf_path_out)
                    logger.info(
                        f"Copied original file to {pdf_path_out} due to cpdf failure."
                    )
                except OSError as copy_err:
                    logger.error(
                        f"Failed to copy original file after cpdf failure: {copy_err}"
                    )
            raise
        except Exception as e:
            logger.exception("Unexpected error during cpdf post-processing")
            if pdf_path_in != pdf_path_out:
                try:
                    shutil.copy2(pdf_path_in, pdf_path_out)
                except OSError as copy_err:
                    logger.error(f"Failed to copy original file: {copy_err}")
            raise ProcessingError(f"Unexpected cpdf error: {e}")

    def _process_with_pikepdf(
        self,
        input_file,
        temp_output_path,
        strip_metadata,
        process_func,
        status_msg,
    ):
        """Handle temporary files, pikepdf processing, finalization, and fallback copying."""
        try:
            with tempfile.TemporaryDirectory() as temp_dir_str:
                temp_dir = Path(temp_dir_str)
                internal_temp_pdf = temp_dir / "working.pdf"
                shutil.copy2(input_file, internal_temp_pdf)

                self._log_status(status_msg)
                with pikepdf.open(
                    internal_temp_pdf,
                    allow_overwriting_input=True,
                ) as pdf:
                    if process_func is not None:
                        process_func(pdf, temp_dir)
                    self._log_status("Recompressing streams...")
                    pdf.save(
                        internal_temp_pdf,
                        object_stream_mode=pikepdf.ObjectStreamMode.generate,
                        recompress_flate=True,
                    )

                self._log_status("Finalizing with cpdf...")
                self._post_process_pdf(
                    internal_temp_pdf,
                    temp_output_path,
                    strip_metadata,
                )
        except Exception:
            logger.exception("Optimization failed")
            try:
                shutil.copy2(input_file, temp_output_path)
            except OSError as copy_err:
                logger.error(f"Failed to copy original on error: {copy_err}")
            raise

    def _run_lossless_optimization(
        self,
        input_file,
        temp_output_path,
        strip_metadata,
        true_lossless=False,
    ):
        opening_msg = (
            "Opening PDF for true lossless..."
            if true_lossless
            else "Opening PDF for lossless..."
        )
        optimize_jpegs = self.ect_path and not (self.fast_mode or true_lossless)
        self._process_with_pikepdf(
            input_file,
            temp_output_path,
            strip_metadata,
            self._optimize_jpeg_images if optimize_jpegs else None,
            opening_msg,
        )

    def optimize_lossless(self, input_file, temp_output_path, strip_metadata=False):
        self._run_lossless_optimization(
            input_file, temp_output_path, strip_metadata, true_lossless=False
        )

    def optimize_true_lossless(
        self, input_file, temp_output_path, strip_metadata=False
    ):
        self._run_lossless_optimization(
            input_file, temp_output_path, strip_metadata, true_lossless=True
        )

    def optimize_text_only(self, input_file, temp_output_path, strip_metadata=False):
        def processor(pdf, temp_dir):
            self._log_status("Finding images to replace...")
            image_objects = [
                obj
                for obj in pdf.objects
                if isinstance(obj, pikepdf.Stream) and obj.get("/Subtype") == "/Image"
            ]
            self._log_status(f"Replacing {len(image_objects)} images...")
            for obj in image_objects:
                self._replace_image_stream(obj)

        self._process_with_pikepdf(
            input_file,
            temp_output_path,
            strip_metadata,
            processor,
            "Opening PDF to remove images...",
        )

    def _optimize_lossy_gs_preset_fallback(
        self,
        input_file,
        temp_output_path,
        dpi,
        strip_metadata,
        remove_interactive,
        use_bicubic,
    ):
        self._log_status("Fallback: Using GS preset mode...")
        gs_output_temp_pdf = None

        try:
            with tempfile.NamedTemporaryFile(
                suffix=".pdf", delete=False
            ) as temp_out_gs:
                gs_output_temp_pdf = Path(temp_out_gs.name)

            if dpi <= 72:
                preset = "/screen"
            elif dpi <= 150:
                preset = "/ebook"
            elif dpi <= 300:
                preset = "/printer"
            else:
                preset = "/prepress"

            cmd = [
                self.gs_path,
                "-sDEVICE=pdfwrite",
                "-dCompatibilityLevel=1.4",
                "-dNOPAUSE",
                "-dBATCH",
                "-dQUIET",
                "-dSAFER",
                f"-dPDFSETTINGS={preset}",
                f"-dPreserveMarkedContent={'true' if self.preserve_ocr else 'false'}",
                "-dPreserveEPSInfo=false",
                "-dPreserveOPIComments=false",
                "-dPreserveHalftoneInfo=false",
                "-dOptimize=true",
                "-dMonoImageDownsampleType=/Subsample",
                "-dColorImageDownsampleThreshold=1.0",
                "-dGrayImageDownsampleThreshold=1.0",
                f"-dColorImageResolution={dpi}",
                f"-dGrayImageResolution={dpi}",
                f"-dMonoImageResolution={dpi}",
                f"-dDownsampleType=/{'Bicubic' if use_bicubic else 'Average'}",
                "-dSubsetFonts=true",
                "-dCompressFonts=true",
            ]

            if self.preserve_ocr:
                cmd.append("-dEmbedAllFonts=true")
            if self.linearize:
                cmd.append("-dFastWebView=true")
            if remove_interactive:
                cmd.extend(["-dShowAnnots=false", "-dShowAcroForm=false"])
            if self.convert_to_grayscale:
                cmd.append("-sColorConversionStrategy=Gray")
            else:
                cmd.append("-sColorConversionStrategy=LeaveColorUnchanged")
            cmd.extend([f"-sOutputFile={gs_output_temp_pdf}", str(input_file)])

            run_command(cmd)

            if (
                not gs_output_temp_pdf.exists()
                or gs_output_temp_pdf.stat().st_size == 0
            ):
                raise ProcessingError(
                    "Ghostscript preset fallback failed: Output file empty or not created."
                )

            self._log_status("Fallback: Finalizing...")
            try:
                with pikepdf.open(
                    gs_output_temp_pdf, allow_overwriting_input=True
                ) as pdf:
                    if strip_metadata and pdf.docinfo:
                        for key in list(pdf.docinfo.keys()):
                            del pdf.docinfo[key]
                    if strip_metadata and pdf.Root.Metadata:
                        del pdf.Root.Metadata
                    pdf.save(gs_output_temp_pdf)
            except Exception:
                logger.warning("Pikepdf finalization in fallback failed", exc_info=True)

            self._post_process_pdf(gs_output_temp_pdf, temp_output_path, strip_metadata)

        except Exception:
            logger.exception("GS preset fallback mode failed")
            try:
                shutil.copy2(input_file, temp_output_path)
            except OSError as copy_err:
                logger.error(f"Failed to copy original on fallback error: {copy_err}")
            raise
        finally:
            if gs_output_temp_pdf and gs_output_temp_pdf.exists():
                os.remove(gs_output_temp_pdf)

    def optimize_lossy(
        self,
        input_file,
        temp_output_path,
        dpi,
        strip_metadata=False,
        remove_interactive=False,
        use_bicubic=False,
    ):
        gs_output_temp_pdf = None

        try:
            self._log_status("Attempting high-compression mode...")
            with tempfile.NamedTemporaryFile(
                suffix=".pdf", delete=False
            ) as temp_out_gs:
                gs_output_temp_pdf = Path(temp_out_gs.name)

            cmd = [
                self.gs_path,
                "-dSAFER",
                f"-sOutputFile={gs_output_temp_pdf}",
                "-sDEVICE=pdfwrite",
                "-dCompatibilityLevel=1.7",
                "-dNOPAUSE",
                "-dQUIET",
                "-dBATCH",
                f"-dPreserveMarkedContent={'true' if self.preserve_ocr else 'false'}",
                "-dPreserveEPSInfo=false",
                "-dPreserveOPIComments=false",
                "-dPreserveHalftoneInfo=false",
                "-dSubsetFonts=true",
                "-dCompressFonts=true",
                "-dOptimize=true",
                "-dMonoImageDownsampleType=/Subsample",
                f"-dDetectDuplicateImages={'true' if self.detect_duplicate_images else 'false'}",
                "-dDownsampleGrayImages=true",
                "-dDownsampleMonoImages=true",
                "-dDownsampleColorImages=true",
                f"-dColorImageResolution={dpi}",
                f"-dGrayImageResolution={dpi}",
                f"-dMonoImageResolution={dpi}",
            ]

            if self.preserve_ocr:
                cmd.append("-dEmbedAllFonts=true")

            if not self.lossless_encoding:
                cmd.append("-dMonoImageFilter=/CCITTFaxEncode")

            if self.quantize_colors:
                cmd.append(f"-dPosterize={self.quantize_level}")

            if self.downsample_threshold_enabled:
                cmd.extend(
                    [
                        "-dColorImageDownsampleThreshold=1.0",
                        "-dGrayImageDownsampleThreshold=1.0",
                        "-dMonoImageDownsampleThreshold=1.0",
                    ]
                )

            jpeg_quality = (
                "50"
                if self.fast_mode
                else ("60" if dpi <= 100 else ("75" if dpi <= 200 else "85"))
            )

            if self.convert_to_grayscale:
                cmd.extend(
                    [
                        "-sColorConversionStrategy=Gray",
                        "-dProcessColorModel=/DeviceGray",
                        "-dOverrideICC",
                        f"-dJPEGQ={jpeg_quality}",
                    ]
                )
            else:
                cmd.extend(
                    [
                        "-sColorConversionStrategy=sRGB",
                        "-dProcessColorModel=/DeviceRGB",
                        f"-dJPEGQ={jpeg_quality}",
                    ]
                )

            if self.lossless_encoding:
                cmd.extend(
                    [
                        "-dAutoFilterColorImages=false",
                        "-dAutoFilterGrayImages=false",
                        "-sColorImageFilter=FlateEncode",
                        "-sGrayImageFilter=FlateEncode",
                        "-sMonoImageFilter=FlateEncode",
                    ]
                )
            elif self.safe_mode:
                cmd.extend(
                    ["-dAutoFilterColorImages=true", "-dAutoFilterGrayImages=true"]
                )
            else:
                cmd.extend(
                    ["-dColorImageFilter=/DCTEncode", "-dGrayImageFilter=/DCTEncode"]
                )

            cmd.append("-dApplyTrCF=true")

            if use_bicubic:
                cmd.extend(
                    [
                        "-dColorImageDownsampleType=/Bicubic",
                        "-dGrayImageDownsampleType=/Bicubic",
                    ]
                )
            if remove_interactive:
                cmd.extend(["-dShowAnnots=false", "-dShowAcroForm=false"])

            cmd.append(str(input_file))

            run_command(cmd)

            if (
                not gs_output_temp_pdf.exists()
                or gs_output_temp_pdf.stat().st_size == 0
            ):
                raise ProcessingError(
                    "Ghostscript high-compression failed: Output file empty or not created."
                )

            if self.ect_path and not self.fast_mode:
                try:
                    with (
                        tempfile.TemporaryDirectory() as jpeg_dir,
                        pikepdf.open(
                            gs_output_temp_pdf, allow_overwriting_input=True
                        ) as pdf,
                    ):
                        if self._optimize_jpeg_images(pdf, Path(jpeg_dir)):
                            pdf.save(gs_output_temp_pdf, recompress_flate=True)
                except Exception:
                    logger.warning("Post-Ghostscript JPEG optimization failed", exc_info=True)

            self._log_status("Finalizing with cpdf...")
            self._post_process_pdf(gs_output_temp_pdf, temp_output_path, strip_metadata)

        except Exception:
            logger.warning(
                "High-compression mode failed. Switching to preset fallback mode.",
                exc_info=True,
            )
            self._log_status("High-compression failed, switching to preset mode...")
            try:
                self._optimize_lossy_gs_preset_fallback(
                    input_file,
                    temp_output_path,
                    dpi,
                    strip_metadata,
                    remove_interactive,
                    use_bicubic,
                )
            except Exception as fallback_e:
                logger.error(f"Fallback optimization also failed: {fallback_e}")
                try:
                    shutil.copy2(input_file, temp_output_path)
                except OSError as copy_err:
                    logger.error(
                        f"Failed to copy original on fallback error: {copy_err}"
                    )
                raise
        finally:
            if gs_output_temp_pdf and gs_output_temp_pdf.exists():
                os.remove(gs_output_temp_pdf)

    def _find_pdfa_profile(self):
        gs_executable = Path(shutil.which(self.gs_path) or self.gs_path).resolve()
        install_dir = gs_executable.parent.parent
        candidates = (
            install_dir / "iccprofiles" / "default_rgb.icc",
            install_dir / "lib" / "srgb.icc",
            install_dir / "share" / "ghostscript" / "iccprofiles" / "srgb.icc",
            resource_path("iccprofiles/default_rgb.icc"),
            resource_path("lib/srgb.icc"),
        )
        return next((path for path in candidates if path.is_file()), None)

    def optimize_pdfa(self, input_file, temp_output_path):
        self._log_status("Converting to PDF/A...")
        gs_output_temp_pdf = None

        try:
            profile = self._find_pdfa_profile()
            profile_path = (
                profile.resolve().as_posix()
                if profile is not None
                else "%rom%iccprofiles/default_rgb.icc"
            )

            with tempfile.NamedTemporaryFile(
                suffix=".pdf", delete=False
            ) as temp_out_gs:
                gs_output_temp_pdf = Path(temp_out_gs.name)

            cmd = [
                self.gs_path,
                "-dPDFA=2",
                "-dBATCH",
                "-dNOPAUSE",
                "-dQUIET",
                "-dSAFER",
                "-sDEVICE=pdfwrite",
                "-dPDFACompatibilityPolicy=1",
                "-sColorConversionStrategy=RGB",
                f"-sOutputICCProfile={profile_path}",
            ]
            if profile is not None:
                cmd.append(f"--permit-file-read={profile_path}")

            if self.pdfa_compression:
                cmd.extend(
                    [
                        "-dDownsampleColorImages=true",
                        "-dDownsampleGrayImages=true",
                        "-dDownsampleMonoImages=true",
                        f"-dColorImageResolution={self.pdfa_dpi}",
                        f"-dGrayImageResolution={self.pdfa_dpi}",
                        f"-dMonoImageResolution={self.pdfa_dpi}",
                    ]
                )
                if self.downsample_threshold_enabled:
                    cmd.extend(
                        [
                            "-dColorImageDownsampleThreshold=1.0",
                            "-dGrayImageDownsampleThreshold=1.0",
                            "-dMonoImageDownsampleThreshold=1.0",
                        ]
                    )
                jpeg_quality = (
                    "70" if self.fast_mode else ("70" if self.pdfa_dpi <= 100 else "85")
                )

                cmd.extend(
                    [
                        "-dColorImageFilter=/DCTEncode",
                        "-dGrayImageFilter=/DCTEncode",
                        f"-dJPEGQ={jpeg_quality}",
                    ]
                )
                cmd.extend(
                    [
                        "-dColorImageDownsampleType=/Bicubic",
                        "-dGrayImageDownsampleType=/Bicubic",
                    ]
                )

            cmd.extend(
                [
                    f"-sOutputFile={gs_output_temp_pdf}",
                    "-c",
                    _PDFA_OUTPUT_INTENT,
                    "-f",
                    str(input_file),
                ]
            )

            run_command(cmd)

            if (
                not gs_output_temp_pdf.exists()
                or gs_output_temp_pdf.stat().st_size == 0
            ):
                raise ProcessingError(
                    "Ghostscript PDF/A conversion failed: Output file empty or not created."
                )

            try:
                with pikepdf.open(
                    gs_output_temp_pdf, allow_overwriting_input=True
                ) as pdf:
                    changed_meta = False
                    with pdf.open_metadata(set_pikepdf_as_editor=False) as meta:
                        if "pdf:Producer" not in meta:
                            meta["pdf:Producer"] = "Unknown"
                        meta["pdf:Producer"] += "; MinimalPDF Optimizer"
                        meta["xmp:CreatorTool"] = "MinimalPDF Optimizer"
                        changed_meta = True
                    if changed_meta:
                        pdf.save(
                            gs_output_temp_pdf,
                            object_stream_mode=pikepdf.ObjectStreamMode.generate,
                            recompress_flate=True,
                        )
            except Exception:
                logger.warning("Pikepdf metadata step for PDF/A failed", exc_info=True)

            self._post_process_pdf(
                gs_output_temp_pdf, temp_output_path, strip_metadata=False
            )

        except Exception:
            logger.exception("PDF/A optimization failed")
            try:
                shutil.copy2(input_file, temp_output_path)
            except OSError as copy_err:
                logger.error(f"Failed to copy original on PDF/A error: {copy_err}")
            raise
        finally:
            if gs_output_temp_pdf and gs_output_temp_pdf.exists():
                os.remove(gs_output_temp_pdf)
