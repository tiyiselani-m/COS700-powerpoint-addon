/* global Office, PowerPoint */

const GEMINI_MODEL = "gemini-2.5-flash";

const GEMINI_API_KEY = "AQ.Ab8RN6LHIFAEbEwm5tBuLoVowipQIt5PLj7SP3Pon6btMb";



/**
 * Main function.
 *
 * Goes through:
 * Presentation
 *   → Slide 1
 *      → Image 1
 *      → Image 2
 *   → Slide 2
 *      → Image 1
 *      → ...
 */
export async function generateAltTextForPresentation(): Promise<void> {

  const statusElement = document.getElementById("status");

  try {

    updateStatus(
      statusElement,
      "Starting presentation scan..."
    );

    let totalSlides = 0;
    let totalImages = 0;
    let processedImages = 0;
    let failedImages = 0;

    await PowerPoint.run(async (context) => {

      // Get all slides
      const slides = context.presentation.slides;

      slides.load("items");

      await context.sync();

      totalSlides = slides.items.length;

      updateStatus(
        statusElement,
        `Found ${totalSlides} slide(s).`
      );

      /*
       * Go through every slide.
       */
      for (
        let slideIndex = 0;
        slideIndex < slides.items.length;
        slideIndex++
      ) {

        const slide = slides.items[slideIndex];

        // Get all shapes on this slide
        const shapes = slide.shapes;

        shapes.load("items/type,name,id");

        await context.sync();

        /*
         * Find image shapes.
         */
        const imageShapes = shapes.items.filter(
          (shape) =>
            shape.type === PowerPoint.ShapeType.image
        );

        totalImages += imageShapes.length;

        updateStatus(
          statusElement,
          `Slide ${slideIndex + 1}/${totalSlides}: ` +
          `${imageShapes.length} image(s) found.`
        );

        /*
         * Process every image on the slide.
         */
        for (
          let imageIndex = 0;
          imageIndex < imageShapes.length;
          imageIndex++
        ) {

          const image = imageShapes[imageIndex];

          try {

            updateStatus(
              statusElement,
              `Slide ${slideIndex + 1}/${totalSlides} - ` +
              `Processing image ${imageIndex + 1}/${imageShapes.length}...`
            );

            /*
             * Get image as Base64.
             *
             * PowerPoint renders the shape as a PNG.
             */
            const imageResult =
              image.getImageAsBase64({
                format:
                  PowerPoint.ShapeGetImageFormatType.png
              });

            await context.sync();

            const base64Image = imageResult.value;

            /*
             * Send image to Gemini.
             */
            const altText =
              await generateAltTextWithGemini(
                base64Image
              );

            /*
             * Write generated alternative text
             * back to the PowerPoint image.
             */
            image.altTextDescription = altText;

            /*
             * Optional title.
             */
            image.altTextTitle =
              `Slide ${slideIndex + 1} Image ${imageIndex + 1}`;

            await context.sync();

            processedImages++;

            updateStatus(
              statusElement,
              `Processed ${processedImages} image(s)...`
            );

          } catch (error) {

            failedImages++;

            console.error(
              `Failed to process image ${imageIndex + 1} ` +
              `on slide ${slideIndex + 1}`,
              error
            );

            updateStatus(
              statusElement,
              `Error on slide ${slideIndex + 1}, ` +
              `image ${imageIndex + 1}. Continuing...`
            );
          }
        }
      }
    });

    updateStatus(
      statusElement,
      `Finished! ${processedImages} of ${totalImages} ` +
      `image(s) processed. ` +
      `${failedImages} failed.`
    );

  } catch (error) {

    console.error(error);

    updateStatus(
      statusElement,
      `Error: ${getErrorMessage(error)}`
    );
  }
}


/**
 * Sends an image to Google Gemini
 * and asks Gemini to generate alternative text.
 */
async function generateAltTextWithGemini(
  base64Image: string
): Promise<string> {

  if (
    !GEMINI_API_KEY ||
    GEMINI_API_KEY === "AQ.Ab8RN6LHIFAEbEwm5tBuLoVowipQIt5PLj7SP3Pon6btMb_qCA"
  ) {
    throw new Error(
      "Gemini API key has not been configured."
    );
  }

  const url =
    `https://generativelanguage.googleapis.com/v1beta/models/` +
    `${GEMINI_MODEL}:generateContent?key=${GEMINI_API_KEY}`;

  const prompt = `
You are an accessibility assistant helping make
PowerPoint presentations accessible to visually
impaired students.

Analyze the provided image and generate meaningful
alternative text.

Requirements:

1. Describe the main visual information.
2. Focus on information that is important for
   understanding the presentation.
3. If the image contains a chart, diagram, graph,
   table, or process, describe its important meaning
   and relationships.
4. If important text appears inside the image,
   include that text where appropriate.
5. Do not say "Image of" or "Picture of".
6. Do not describe unnecessary decorative details.
7. Keep the description concise but informative.
8. Return ONLY the alternative text.
`;

  const requestBody = {

    contents: [
      {
        parts: [

          {
            text: prompt
          },

          {
            inline_data: {
              mime_type: "image/png",
              data: base64Image
            }
          }

        ]
      }
    ],

    generationConfig: {
      temperature: 0.2,
      maxOutputTokens: 500
    }
  };

  const response = await fetch(
    url,
    {
      method: "POST",

      headers: {
        "Content-Type": "application/json"
      },

      body: JSON.stringify(requestBody)
    }
  );

  if (!response.ok) {

    const errorText =
      await response.text();

    throw new Error(
      `Gemini API error ${response.status}: ${errorText}`
    );
  }

  const result = await response.json();

  /*
   * Make sure Gemini returned content.
   */
  if (
    !result.candidates ||
    result.candidates.length === 0
  ) {
    throw new Error(
      "Gemini returned no candidates."
    );
  }

  const parts =
    result.candidates[0]?.content?.parts;

  if (!parts || parts.length === 0) {
    throw new Error(
      "Gemini returned no text."
    );
  }

  const text = parts
    .map((part: any) => part.text || "")
    .join("")
    .trim();

  if (!text) {
    throw new Error(
      "Gemini returned an empty alternative text."
    );
  }

  return text;
}


/**
 * Update task pane status.
 */
function updateStatus(
  element: HTMLElement | null,
  message: string
): void {

  if (element) {
    element.textContent = message;
  }

  console.log(message);
}


/**
 * Convert unknown errors into readable messages.
 */
function getErrorMessage(
  error: unknown
): string {

  if (error instanceof Error) {
    return error.message;
  }

  return String(error);
}
