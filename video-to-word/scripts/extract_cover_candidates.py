#!/usr/bin/env python3

import argparse
import json
import shutil
import subprocess
from pathlib import Path


def probe_duration(video_path, ffprobe):
    result = subprocess.run(
        [
            ffprobe,
            "-v",
            "error",
            "-show_entries",
            "format=duration",
            "-of",
            "default=noprint_wrappers=1:nokey=1",
            str(video_path),
        ],
        check=True,
        capture_output=True,
        text=True,
    )
    duration = float(result.stdout.strip())
    if duration <= 0:
        raise ValueError("video duration must be positive")
    return duration


def timestamp_label(seconds):
    total = max(0, int(round(seconds)))
    hours, remainder = divmod(total, 3600)
    minutes, seconds = divmod(remainder, 60)
    return f"{hours:02d}h{minutes:02d}m{seconds:02d}s"


def extract_candidates(
    video_path,
    output_dir,
    count=6,
    start_ratio=0.08,
    end_ratio=0.88,
    max_width=1600,
    intro_seconds=12.0,
):
    video_path = Path(video_path).expanduser().resolve()
    output_dir = Path(output_dir).expanduser().resolve()
    if not video_path.is_file():
        raise FileNotFoundError(video_path)
    if count < 3:
        raise ValueError("count must be at least 3")
    if not 0 <= start_ratio < end_ratio <= 1:
        raise ValueError("ratios must satisfy 0 <= start_ratio < end_ratio <= 1")

    ffmpeg = shutil.which("ffmpeg")
    ffprobe = shutil.which("ffprobe")
    if not ffmpeg or not ffprobe:
        raise RuntimeError("ffmpeg and ffprobe are required")

    duration = probe_duration(video_path, ffprobe)
    output_dir.mkdir(parents=True, exist_ok=True)
    early_seconds = min(intro_seconds, max(0.5, duration * 0.02), duration * 0.2)
    distributed_count = count - 1
    interval = (end_ratio - start_ratio) / (distributed_count - 1)
    positions = [(early_seconds, "intro")]
    positions.extend(
        (duration * (start_ratio + interval * index), "distributed")
        for index in range(distributed_count)
    )
    results = []
    for index, (seconds, source) in enumerate(positions):
        ratio = seconds / duration
        output = output_dir / f"candidate-{index + 1:02d}-{timestamp_label(seconds)}.jpg"
        subprocess.run(
            [
                ffmpeg,
                "-hide_banner",
                "-loglevel",
                "error",
                "-ss",
                f"{seconds:.3f}",
                "-i",
                str(video_path),
                "-frames:v",
                "1",
                "-vf",
                f"scale=min({max_width}\\,iw):-2",
                "-q:v",
                "2",
                "-y",
                str(output),
            ],
            check=True,
        )
        results.append(
            {
                "index": index + 1,
                "ratio": round(ratio, 4),
                "seconds": round(seconds, 3),
                "timestamp": timestamp_label(seconds),
                "source": source,
                "path": str(output),
            }
        )
    return results


def main():
    parser = argparse.ArgumentParser(description="Extract evenly distributed video frames for manual cover selection.")
    parser.add_argument("video", type=Path)
    parser.add_argument("--output-dir", required=True, type=Path)
    parser.add_argument("--count", type=int, default=6)
    parser.add_argument("--start-ratio", type=float, default=0.08)
    parser.add_argument("--end-ratio", type=float, default=0.88)
    parser.add_argument("--max-width", type=int, default=1600)
    parser.add_argument("--intro-seconds", type=float, default=12.0)
    args = parser.parse_args()
    results = extract_candidates(
        args.video,
        args.output_dir,
        count=args.count,
        start_ratio=args.start_ratio,
        end_ratio=args.end_ratio,
        max_width=args.max_width,
        intro_seconds=args.intro_seconds,
    )
    print(json.dumps(results, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
