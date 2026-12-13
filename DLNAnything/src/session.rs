use crate::ts::Muxer;
use bytes::Bytes;
use std::{
    collections::VecDeque,
    fmt::Write,
    io,
    sync::{Arc, Mutex},
    time::Duration,
};
use tokio::{
    sync::watch,
    time::{sleep_until, Instant},
};

/// The default canvas produces one frame and one segment per half second.
pub const TARGET_SEGMENT_DURATION: Duration = Duration::from_millis(500);
const CLOCK: u64 = 90_000;
const MAX_SEGMENT_BYTES: usize = 12 * 1024 * 1024;

#[derive(Clone, Copy, Debug)]
pub struct StreamConfig {
    fps: u8,
    pub(crate) direct: bool,
}
impl Default for StreamConfig {
    fn default() -> Self {
        Self {
            fps: 2,
            direct: false,
        }
    }
}
impl StreamConfig {
    pub fn new(fps: u8) -> io::Result<Self> {
        if !(2..=30).contains(&fps) {
            return Err(io::Error::new(
                io::ErrorKind::InvalidInput,
                "fps must be between 2 and 30",
            ));
        }
        Ok(Self { fps, direct: false })
    }
    /// A continuous MPEG-TS response. Each input picture must be independently decodable.
    pub fn direct(fps: u8) -> io::Result<Self> {
        Ok(Self {
            direct: true,
            ..Self::new(fps)?
        })
    }
    pub fn fps(self) -> u8 {
        self.fps
    }
    fn segment(self, frame: u64) -> u64 {
        if self.direct {
            return frame;
        }
        frame * 2 / u64::from(self.fps)
    }
    fn first_frame(self, seq: u64) -> u64 {
        if self.direct {
            return seq;
        }
        (seq * u64::from(self.fps)).div_ceil(2)
    }
    fn clock(self, frame: u64) -> u64 {
        frame * CLOCK / u64::from(self.fps)
    }
}
pub const MAX_FRAME_BYTES: usize = 4 * 1024 * 1024;
pub(crate) const WINDOW: usize = 8;
const RETAIN: usize = 20;
// Three one-second target durations at two independent pictures per second.
pub(crate) const PART_WINDOW: u64 = 6;

#[derive(Clone)]
pub(crate) struct Segment {
    pub seq: u64,
    pub due: Instant,
    pub duration: Duration,
    pub bytes: Bytes,
}

#[derive(Default)]
struct History {
    mux: Muxer,
    frame: u64,
    pending: Vec<u8>,
    segments: VecDeque<Segment>,
    closed: bool,
}

#[derive(Default)]
pub(crate) struct Timeline {
    pub(crate) config: StreamConfig,
    history: Mutex<History>,
    change: watch::Sender<u64>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Missing {
    Expired,
    Future,
    Closed,
    Timeout,
}

/// Give this handle to the host IPC callback. Frames must arrive in capture order.
#[derive(Clone)]
pub struct FrameSink(pub(crate) Arc<Timeline>);

impl FrameSink {
    /// Accept one WebCodecs Annex B picture. The first picture of each segment must be a keyframe. The returned sequence identifies its .ts segment.
    pub fn push_annex_b(&self, frame: &[u8]) -> io::Result<u64> {
        if frame.len() > MAX_FRAME_BYTES {
            return Err(io::Error::new(
                io::ErrorKind::InvalidInput,
                "H.264 frame exceeds 4 MiB",
            ));
        }
        let mut h = self.0.history.lock().unwrap();
        if h.closed {
            return Err(io::Error::new(io::ErrorKind::BrokenPipe, "cast ended"));
        }
        let now = Instant::now();
        let config = self.0.config;
        let frame_no = h.frame;
        let seq = config.segment(frame_no);
        let start = frame_no == config.first_frame(seq);
        let due = h
            .segments
            .back()
            .map_or(now, |s| (s.due + s.duration).max(now));
        if due > now + TARGET_SEGMENT_DURATION * 3 {
            return Err(io::Error::new(
                io::ErrorKind::WouldBlock,
                "capture is more than three segments ahead",
            ));
        }
        // Bound the segment even when a caller submits several very large access units.
        let max_added = frame.len().div_ceil(176) * 188 + 4096;
        if h.pending.len() + max_added > MAX_SEGMENT_BYTES {
            return Err(io::Error::new(
                io::ErrorKind::InvalidInput,
                "segment exceeds 12 MiB",
            ));
        }
        let clock = config.clock(frame_no);
        let next_clock = config.clock(frame_no + 1);
        let History { mux, pending, .. } = &mut *h;
        mux.picture(pending, frame, clock, next_clock - clock, start)?;
        h.frame += 1;
        if config.segment(h.frame) == seq {
            return Ok(seq);
        }
        let ticks = next_clock - config.clock(config.first_frame(seq));
        let duration = Duration::from_nanos(ticks * 1_000_000_000 / CLOCK);
        let bytes = Bytes::from(std::mem::take(&mut h.pending));
        h.segments.push_back(Segment {
            seq,
            due,
            duration,
            bytes,
        });
        if h.segments.len() > RETAIN {
            h.segments.pop_front();
        }
        drop(h);
        self.0.wake();
        Ok(seq)
    }
}

impl Timeline {
    pub fn new(config: StreamConfig) -> Self {
        Self {
            config,
            ..Self::default()
        }
    }
    // At 2 fps a single IDR is both the smallest playable part and the entire
    // segment. Faster encoders can produce dependent pictures within a segment.
    pub fn single_picture_parts(&self) -> bool {
        cfg!(feature = "experimental-ll-hls") && self.config.fps == 2
    }
    fn wake(&self) {
        self.change.send_modify(|n| *n = n.wrapping_add(1));
    }

    pub fn close(&self) {
        self.history.lock().unwrap().closed = true;
        self.wake();
    }

    pub fn latest(&self) -> Option<u64> {
        let now = Instant::now();
        self.history
            .lock()
            .unwrap()
            .segments
            .iter()
            .rev()
            .find(|s| s.due <= now)
            .map(|s| s.seq)
    }

    pub fn lookup(&self, seq: u64) -> Result<Option<Segment>, Missing> {
        let h = self.history.lock().unwrap();
        if h.closed {
            return Err(Missing::Closed);
        }
        let first = h.segments.front().map_or(0, |s| s.seq);
        if seq < first {
            return Err(Missing::Expired);
        }
        if seq > self.config.segment(h.frame).saturating_add(1) {
            return Err(Missing::Future);
        }
        Ok(h.segments.get((seq - first) as usize).cloned())
    }

    pub async fn wait(&self, seq: u64, deadline: Instant) -> Result<Segment, Missing> {
        // Subscribe before checking the state so a producer cannot wake us between those steps.
        let mut changes = self.change.subscribe();
        loop {
            let segment = self.lookup(seq)?;
            let now = Instant::now();
            if let Some(s) = segment.as_ref() {
                if s.due <= now {
                    return Ok(s.clone());
                }
            }
            if now >= deadline {
                return Err(Missing::Timeout);
            }
            let wake_at = segment.map_or(deadline, |s| s.due.min(deadline));
            tokio::select! {
                _ = sleep_until(wake_at) => (),
                _ = changes.changed() => (),
            }
        }
    }

    pub fn playlist(&self) -> Option<(u64, String)> {
        let now = Instant::now();
        let h = self.history.lock().unwrap();
        let last = h.segments.iter().rev().find(|s| s.due <= now)?.seq;
        let first = last
            .saturating_sub(WINDOW as u64 - 1)
            .max(h.segments.front()?.seq);
        let parts = self.single_picture_parts();
        let version = if parts { 6 } else { 3 };
        let mut text = format!(
            "#EXTM3U\n#EXT-X-VERSION:{version}\n#EXT-X-TARGETDURATION:1\n#EXT-X-INDEPENDENT-SEGMENTS\n"
        );
        if parts {
            // Prefer two pictures of headroom for interactive casting. The
            // ordinary segment hold-back must be at least three target durations.
            text.push_str(
                "#EXT-X-START:TIME-OFFSET=-1.0,PRECISE=YES\n\
                 #EXT-X-PART-INF:PART-TARGET=0.5\n\
                 #EXT-X-SERVER-CONTROL:CAN-BLOCK-RELOAD=YES,HOLD-BACK=3.0,PART-HOLD-BACK=1.0\n",
            );
        } else {
            text.push_str("#EXT-X-SERVER-CONTROL:CAN-BLOCK-RELOAD=YES\n");
        }
        writeln!(text, "#EXT-X-MEDIA-SEQUENCE:{first}").unwrap();
        for segment in h
            .segments
            .iter()
            .filter(|s| (first..=last).contains(&s.seq))
        {
            let seq = segment.seq;
            let duration = segment.duration.as_secs_f64();
            if parts && last - seq < PART_WINDOW {
                writeln!(
                    text,
                    "#EXT-X-PART:DURATION={duration:.6},URI=\"{seq}.part.ts\",INDEPENDENT=YES"
                )
                .unwrap();
            }
            writeln!(text, "#EXTINF:{duration:.6},\n{seq}.ts").unwrap();
        }
        if parts {
            writeln!(
                text,
                "#EXT-X-PRELOAD-HINT:TYPE=PART,URI=\"{}.part.ts\"",
                last + 1
            )
            .unwrap();
        }
        Some((last, text))
    }
}
