// OPUS-MT English–Tagalog (University of Helsinki), quantized by HackitzLabs.
// Only the runtime and model files are downloaded. Inference runs in this worker.
import { env, pipeline } from 'https://cdn.jsdelivr.net/npm/@xenova/transformers@2.17.2/dist/transformers.min.js';
env.allowLocalModels = false;
env.backends.onnx.wasm.numThreads = 1;
env.backends.onnx.wasm.wasmPaths = 'https://cdn.jsdelivr.net/npm/@xenova/transformers@2.17.2/dist/';
let translator;
self.onmessage = async ({data: {texts}}) => {
  try {
    translator ??= await pipeline('translation', 'HackitzLabs/opus-mt-en-tl', {
      revision: 'd41e954482d27dd129179d20ca680bcbae84866c',
      quantized: true,
      progress_callback: event => {
        if (event.status === 'progress' && Number.isFinite(event.progress)) {
          self.postMessage({download: Math.floor(event.progress)});
        }
      }
    });
    const result = await translator(texts, {num_beams: 2, max_new_tokens: 240});
    self.postMessage({translations: result.map(item => item.translation_text)});
  } catch (error) {
    console.warn('Tagalog language pack:', error.message);
    self.postMessage({error: true});
  }
};
