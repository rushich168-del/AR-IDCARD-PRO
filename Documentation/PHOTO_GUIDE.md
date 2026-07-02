# Photo Guide

AR-IDCARD-PRO v1.0 uses one photo per generated front-side ID card.

## Location

Place all source photos in:

```text
Photos/
```

The Excel `PhotoFileName` value must match the file name exactly, for example:

```text
student_001.jpg
```

## Accepted Formats

- `.jpg`
- `.jpeg`
- `.png`

## Recommended Size

Use portrait photos with a clean ID-card crop.

Recommended preparation:

- Aspect ratio near `3:4`.
- Minimum size around `600 x 800` pixels.
- Clear face, centered subject, neutral background.
- Good lighting with no heavy shadows.
- Avoid group photos, screenshots, and low-resolution images.

## Naming Convention

Use stable, simple file names:

```text
student_001.jpg
employee_027.png
```

Avoid spaces, punctuation, and duplicate names.

## Missing Photo Behavior

If a photo file is missing, blank, or unsupported, AR-IDCARD-PRO logs a warning and continues processing. The generated card uses `Photo not available` in the photo area.

## Professional Tips

- Crop all photos consistently before running the batch.
- Use the same background color or school/office standard.
- Keep files small enough for fast Word/PDF generation.
- Verify photo names against `Excel/Sample_IDCard_Data.xlsx` before the final run.
