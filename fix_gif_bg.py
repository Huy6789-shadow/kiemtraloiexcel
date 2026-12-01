
import math
from pathlib import Path
from PIL import Image, ImageDraw


def _to_transparent_gif_frame(rgba: Image.Image) -> Image.Image:
    alpha = rgba.split()[3]
    pal = rgba.convert("RGB").convert("P", palette=Image.ADAPTIVE, colors=255)
    mask = Image.eval(alpha, lambda a: 255 if a < 128 else 0)
    pal.paste(255, mask)
    pal.info["transparency"] = 255
    return pal


def make_running_pet_gif(
    out_gif: str = "waiting_pet.gif",
    width: int = 160,
    height: int = 96,
    n_frames: int = 16,
    duration_ms: int = 65,
) -> None:
    """Vẽ con thú nhỏ đang chạy nước kiệu với chân, tai, đuôi và vệt gió trên nền trong suốt."""
    frames: list[Image.Image] = []
    pet_color = (37, 99, 235, 255)
    accent_color = (14, 165, 233, 255)
    ear_inner = (191, 219, 254, 255)

    for i in range(n_frames):
        phase = 2 * math.pi * (i / n_frames)
        rgba = Image.new("RGBA", (width, height), (0, 0, 0, 0))
        draw = ImageDraw.Draw(rgba)

        # Nhịp nhấp nhô thân theo bước chạy
        bob_y = int(-5 * abs(math.sin(phase)))
        tilt_x = int(2 * math.cos(phase))

        cx = width // 2 + 8 + tilt_x
        cy = height // 2 + 4 + bob_y

        # Vệt gió chuyển động phía sau
        for lane, y_off in enumerate((-12, 0, 12)):
            shift = ((i * 11 + lane * 19) % 36)
            x2 = cx - 34 - shift
            x1 = x2 - (16 + lane * 4)
            y_line = cy + y_off
            if x1 > 6:
                draw.line(
                    (x1, y_line, x2, y_line),
                    fill=(100, 116, 139, 135),
                    width=2,
                )

        # Đuôi vẫy nhẹ
        tail_ang = -0.55 + 0.35 * math.sin(phase + 0.8)
        tail_x0, tail_y0 = cx - 22, cy - 2
        tail_x1 = tail_x0 - int(18 * math.cos(tail_ang))
        tail_y1 = tail_y0 + int(18 * math.sin(tail_ang))
        draw.line((tail_x0, tail_y0, tail_x1, tail_y1), fill=pet_color, width=5)

        # 4 chân (2 cặp chân trước/sau chuyển động ngược pha)
        leg_pairs = [
            (cx - 14, cy + 10, phase),
            (cx - 9, cy + 10, phase + 0.9),
            (cx + 11, cy + 10, phase + math.pi),
            (cx + 16, cy + 10, phase + math.pi + 0.9),
        ]
        for lx0, ly0, ang in leg_pairs:
            lx1 = lx0 + int(11 * math.sin(ang))
            ly1 = ly0 + int(12 * abs(math.cos(ang))) + 4
            draw.line((lx0, ly0, lx1, ly1), fill=accent_color, width=4)

        # Thân hình bầu dục gọn gàng
        draw.ellipse((cx - 24, cy - 11, cx + 18, cy + 13), fill=pet_color)

        # Đầu tròn phía trước
        hx, hy = cx + 18, cy - 8
        hr = 13
        draw.ellipse((hx - hr, hy - hr, hx + hr, hy + hr), fill=pet_color)

        # Hai tai vểnh và nhún theo nhịp
        ear_bob = int(-2 * math.cos(phase))
        draw.polygon(
            [(hx - 9, hy - 8), (hx - 12, hy - 22 + ear_bob), (hx - 2, hy - 12)],
            fill=pet_color,
        )
        draw.polygon(
            [(hx - 8, hy - 10), (hx - 10, hy - 18 + ear_bob), (hx - 4, hy - 12)],
            fill=ear_inner,
        )
        draw.polygon(
            [(hx + 1, hy - 11), (hx + 5, hy - 22 + ear_bob), (hx + 9, hy - 9)],
            fill=pet_color,
        )

        # Mắt nhỏ và má hồng nhẹ
        draw.ellipse((hx + 3, hy - 3, hx + 7, hy + 1), fill=(255, 255, 255, 255))
        draw.ellipse((hx + 4, hy - 2, hx + 6, hy), fill=(15, 23, 42, 255))
        draw.ellipse((hx + 7, hy + 2, hx + 11, hy + 5), fill=(244, 114, 182, 180))

        frames.append(_to_transparent_gif_frame(rgba))

    Path(out_gif).parent.mkdir(parents=True, exist_ok=True)
    frames[0].save(
        out_gif,
        save_all=True,
        append_images=frames[1:],
        loop=0,
        duration=duration_ms,
        disposal=2,
        transparency=255,
    )


if __name__ == "__main__":
    make_running_pet_gif("waiting_pet.gif")
    print("Da tao anh GIF con vat dang chay: waiting_pet.gif")
