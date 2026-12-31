import os
os.environ.setdefault("PYTORCH_CUDA_ALLOC_CONF","expandable_segments:True")
import time, json, torch, urllib.request, gc, traceback
from PIL import Image
from diffusers import AutoencoderKLWan, WanImageToVideoPipeline
from diffusers.utils import export_to_video

MODEL = "Wan-AI/Wan2.2-TI2V-5B-Diffusers"
BASE = os.environ.get("V3_BASE", "")
NEG = ("blurry, ghosting, double exposure, cross-fade, flicker, distorted face, deformed hands, extra fingers, "
       "extra limbs, morphing, text, watermark, subtitles, static, overexposed, low quality, jpeg artifacts")
pipe = None
EMB = {}

def encode_all(jobs):
    """Stage 1: only the text encoder lives in memory (GPU), prompts -> disk."""
    global EMB
    p = WanImageToVideoPipeline.from_pretrained(MODEL, transformer=None, vae=None, torch_dtype=torch.bfloat16)
    p.to("cuda")
    for j in jobs:
        with torch.no_grad():
            pe, ne = p.encode_prompt(prompt=j["prompt"], negative_prompt=j.get("neg", NEG), do_classifier_free_guidance=True, device="cuda")
        EMB[j["name"]] = (pe.cpu().to(torch.float16), ne.cpu().to(torch.float16))
        print("encoded", j["name"], flush=True)
    torch.save(EMB, "/kaggle/temp_emb.pt")
    del p
    gc.collect(); torch.cuda.empty_cache()

def load(dtype="fp16"):
    """Stage 2: transformer fp16 + vae fp32, no text encoder."""
    global pipe
    vae = AutoencoderKLWan.from_pretrained(MODEL, subfolder="vae", torch_dtype=torch.float32)
    pipe = WanImageToVideoPipeline.from_pretrained(MODEL, vae=vae, text_encoder=None, torch_dtype=torch.float16)
    pipe.enable_model_cpu_offload()
    try:
        pipe.vae.enable_tiling()
    except Exception as e:
        print("no vae tiling:", e)
    print("loaded", flush=True)
    return pipe

def fetch(name):
    p = f"/kaggle/temp/{name}"
    os.makedirs("/kaggle/temp", exist_ok=True)
    if not os.path.exists(p):
        urllib.request.urlretrieve(f"{BASE}/{name}", p)
    return p

def cover(img, W, H):
    s = max(W / img.width, H / img.height)
    img = img.resize((round(img.width * s), round(img.height * s)), Image.LANCZOS)
    l = (img.width - W) // 2; t = (img.height - H) // 2
    return img.crop((l, t, l + W, t + H))

def run(job):
    t0 = time.time()
    W, H = job.get("w", 832), job.get("h", 480)
    img = cover(Image.open(fetch(job["img"])).convert("RGB"), W, H)
    g = torch.Generator("cpu").manual_seed(job.get("seed", 1))
    kw = {"prompt_embeds": EMB[job["name"]][0].to("cuda"), "negative_prompt_embeds": EMB[job["name"]][1].to("cuda")} if job["name"] in EMB else {"prompt": job["prompt"], "negative_prompt": job.get("neg", NEG)}
    out = pipe(image=img, **kw, height=H, width=W,
               num_frames=job.get("frames", 49), guidance_scale=job.get("cfg", 5.0),
               num_inference_steps=job.get("steps", 25), generator=g).frames[0]
    os.makedirs("/kaggle/working/out", exist_ok=True)
    name = job["name"]
    export_to_video(out, f"/kaggle/working/out/{name}.mp4", fps=24, quality=9)
    img.save(f"/kaggle/working/out/{name}_src.png")
    for i in (0, len(out) // 2, len(out) - 1):
        out[i].save(f"/kaggle/working/out/{name}_f{i}.png") if hasattr(out[i], "save") else Image.fromarray((out[i] * 255).astype("uint8")).save(f"/kaggle/working/out/{name}_f{i}.png")
    print(name, "done", round(time.time() - t0), "s", "peak GB", round(torch.cuda.max_memory_allocated() / 1e9, 1))


def run_all(jobs):
    encode_all(jobs)
    load()
    for j in jobs:
        try:
            run(j)
        except Exception:
            traceback.print_exc()
        gc.collect(); torch.cuda.empty_cache()
