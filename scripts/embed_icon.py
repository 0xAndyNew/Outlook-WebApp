import ctypes
import os
import struct
import sys
import time

RT_ICON = 3
RT_GROUP_ICON = 14
LANG_EN_US = 0x0409

kernel32 = ctypes.windll.kernel32
kernel32.BeginUpdateResourceW.argtypes = [ctypes.c_wchar_p, ctypes.c_int]
kernel32.BeginUpdateResourceW.restype = ctypes.c_void_p
kernel32.UpdateResourceW.argtypes = [
    ctypes.c_void_p,
    ctypes.c_void_p,
    ctypes.c_void_p,
    ctypes.c_uint16,
    ctypes.c_void_p,
    ctypes.c_uint32,
]
kernel32.UpdateResourceW.restype = ctypes.c_int
kernel32.EndUpdateResourceW.argtypes = [ctypes.c_void_p, ctypes.c_int]
kernel32.EndUpdateResourceW.restype = ctypes.c_int


def embed_ico(exe_path: str, ico_path: str) -> None:
    exe_path = os.path.abspath(exe_path)
    ico_path = os.path.abspath(ico_path)
    with open(ico_path, "rb") as f:
        ico_data = f.read()

    reserved, icon_type, count = struct.unpack_from("<HHH", ico_data, 0)
    if reserved != 0 or icon_type != 1 or count == 0:
        raise ValueError("Invalid ICO header")

    entries = []
    offset = 6
    for i in range(count):
        width, height, color_count, res, planes, bit_count, bytes_in_res, img_offset = (
            struct.unpack_from("<BBBBHHII", ico_data, offset)
        )
        offset += 16
        img_bytes = ico_data[img_offset : img_offset + bytes_in_res]
        entries.append(
            (i + 1, width, height, color_count, res, planes, bit_count, bytes_in_res, img_bytes)
        )

    last_err = None
    for attempt in range(8):
        handle = kernel32.BeginUpdateResourceW(exe_path, 0)
        if not handle:
            last_err = ctypes.WinError()
            time.sleep(0.4)
            continue

        try:
            # Write each RT_ICON entry
            grp_header = bytearray(struct.pack("<HHH", 0, 1, count))
            for res_id, w, h, cc, res, planes, bpp, size, img_bytes in entries:
                ok = kernel32.UpdateResourceW(
                    handle,
                    ctypes.c_void_p(RT_ICON),
                    ctypes.c_void_p(res_id),
                    LANG_EN_US,
                    ctypes.c_char_p(img_bytes),
                    size,
                )
                if not ok:
                    raise ctypes.WinError()
                grp_header += struct.pack("<BBBBHHIH", w, h, cc, res, planes, bpp, size, res_id)

            grp_bytes = bytes(grp_header)
            ok = kernel32.UpdateResourceW(
                handle,
                ctypes.c_void_p(RT_GROUP_ICON),
                ctypes.c_void_p(1),
                LANG_EN_US,
                ctypes.c_char_p(grp_bytes),
                len(grp_bytes),
            )
            if not ok:
                raise ctypes.WinError()

            if not kernel32.EndUpdateResourceW(handle, 0):
                raise ctypes.WinError()

            print(f"Embedded {count} icon sizes into {exe_path}")
            return
        except OSError as e:
            last_err = e
            kernel32.EndUpdateResourceW(handle, 1)
            time.sleep(0.5)

    raise last_err if last_err else RuntimeError("Failed to embed icon")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: embed_icon.py <exe_path> <ico_path>")
        sys.exit(1)
    embed_ico(sys.argv[1], sys.argv[2])
