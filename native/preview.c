// Optional selected-video decoder. No FFmpeg headers or link step in cargo builds.
#include <stdint.h>
#include <stdlib.h>
#include <stdio.h>
#include <string.h>
#include <libavformat/avformat.h>
#include <libavcodec/avcodec.h>
#include <libavutil/time.h>
#include <libavutil/log.h>
#include <libswscale/swscale.h>

#ifdef _WIN32
#define EXPORT __declspec(dllexport)
#else
#define EXPORT __attribute__((visibility("default")))
#endif

// Initialized once by Rust before any decoding worker sees the bridge.
static int trace_enabled;
EXPORT void fi_set_debug_v1(int enabled) {
    trace_enabled = enabled;
    av_log_set_level(enabled ? AV_LOG_WARNING : AV_LOG_QUIET);
}

enum { EDGE = 440, ALIGNMENT = 64, RGB_STRIDE = (EDGE * 3 + ALIGNMENT - 1) & ~(ALIGNMENT - 1) };

typedef struct {
    AVFormatContext *format;
    AVCodecContext *decoder;
    AVPacket *packet;
    AVFrame *frame;
    struct SwsContext *scale;
    uint8_t *scratch;
    int stream;
    int64_t deadline;
    int (*cancelled)(const void *);
    const void *token;
} Preview;

static int interrupted(void *opaque) {
    Preview *p = opaque;
    return p->cancelled(p->token) || av_gettime_relative() >= p->deadline;
}

EXPORT void fi_close_v1(Preview *p) {
    if (!p) return;
    sws_freeContext(p->scale);
    free(p->scratch);
    av_packet_free(&p->packet);
    av_frame_free(&p->frame);
    avcodec_free_context(&p->decoder);
    avformat_close_input(&p->format);
    free(p);
}

EXPORT int fi_compatible_v1(void) {
    return (avformat_version() >> 16) == LIBAVFORMAT_VERSION_MAJOR &&
           (avcodec_version() >> 16) == LIBAVCODEC_VERSION_MAJOR &&
           (avutil_version() >> 16) == LIBAVUTIL_VERSION_MAJOR &&
           (swscale_version() >> 16) == LIBSWSCALE_VERSION_MAJOR;
}

EXPORT Preview *fi_open_v1(const char *path, int (*cancelled)(const void *),
                           const void *token, double *seconds) {
    if (!fi_compatible_v1()) return NULL;

    Preview *p = calloc(1, sizeof(*p));
    if (!p) return NULL;
    p->cancelled = cancelled;
    p->token = token;
    p->deadline = av_gettime_relative() + 6000000;
    p->format = avformat_alloc_context();
    if (!p->format) goto fail;
    p->format->interrupt_callback.callback = interrupted;
    p->format->interrupt_callback.opaque = p;
    AVDictionary *opts = NULL;
    av_dict_set(&opts, "protocol_whitelist", "file", 0);
    av_dict_set(&opts, "format_whitelist", "mov,matroska,avi,asf,mpeg,mpegts,flv,ogg", 0);
    int status = avformat_open_input(&p->format, path, NULL, &opts);
    av_dict_free(&opts);
    if (status < 0 || avformat_find_stream_info(p->format, NULL) < 0) goto fail;
    AVStream *video = NULL;
    for (unsigned i = 0; i < p->format->nb_streams; ++i) {
        AVStream *s = p->format->streams[i];
        if (!video && s->codecpar->codec_type == AVMEDIA_TYPE_VIDEO &&
            !(s->disposition & (AV_DISPOSITION_ATTACHED_PIC | AV_DISPOSITION_TIMED_THUMBNAILS))) {
            video = s;
            p->stream = i;
        } else {
            s->discard = AVDISCARD_ALL;
        }
    }
    if (!video || video->time_base.num <= 0 || video->time_base.den <= 0) goto fail;
    // Let the CLI handle automatic rotation for phone videos.
#if LIBAVFORMAT_VERSION_MAJOR < 61
    if (av_stream_get_side_data(video, AV_PKT_DATA_DISPLAYMATRIX, NULL)) goto fail;
#else
    if (av_packet_side_data_get(video->codecpar->coded_side_data,
            video->codecpar->nb_coded_side_data, AV_PKT_DATA_DISPLAYMATRIX)) goto fail;
#endif
    *seconds = video->duration > 0 ? video->duration * av_q2d(video->time_base)
                                  : (double)p->format->duration / AV_TIME_BASE;
    if (!(*seconds > 0 && *seconds < 1e9)) goto fail;
    const AVCodec *codec = avcodec_find_decoder(video->codecpar->codec_id);
    if (!codec) goto fail;
    p->decoder = avcodec_alloc_context3(codec);
    if (!p->decoder || avcodec_parameters_to_context(p->decoder, video->codecpar) < 0) goto fail;
    p->decoder->thread_count = 1;
    p->decoder->max_pixels = 8192 * 8192;
    p->decoder->pkt_timebase = video->time_base;
    if (avcodec_open2(p->decoder, codec, NULL) < 0) goto fail;
    p->packet = av_packet_alloc();
    p->frame = av_frame_alloc();
    if (!p->packet || !p->frame) goto fail;
    return p;
fail:
    fi_close_v1(p);
    return NULL;
}

// Reuse one demuxer, decoder and scaling context for every seek, including retries.
EXPORT int fi_read_v1(Preview *p, double seconds, double tolerance, uint8_t *rgb,
                      size_t capacity, int *width, int *height) {
    AVStream *s = p->format->streams[p->stream];
    p->deadline = av_gettime_relative() + 6000000;
    int64_t offset = av_rescale_q((int64_t)(seconds * AV_TIME_BASE), AV_TIME_BASE_Q, s->time_base);
    int64_t start = s->start_time == AV_NOPTS_VALUE ? 0 : s->start_time;
    if (offset < 0 || start > INT64_MAX - offset) return 0;
    int64_t target = start + offset;
    if (av_seek_frame(p->format, p->stream, target, AVSEEK_FLAG_BACKWARD) < 0) return 0;
    avcodec_flush_buffers(p->decoder);
    AVFrame *f = p->frame;
    int draining = 0;
    while (!interrupted(p)) {
        int status = avcodec_receive_frame(p->decoder, f);
        if (status == AVERROR(EAGAIN) && !draining) {
            status = av_read_frame(p->format, p->packet);
            if (status == AVERROR_EOF) {
                draining = 1;
                if (avcodec_send_packet(p->decoder, NULL) < 0) return 0;
            } else if (status < 0) {
                return 0;
            } else {
                if (p->packet->stream_index == p->stream)
                    status = avcodec_send_packet(p->decoder, p->packet);
                av_packet_unref(p->packet);
                if (status < 0) return 0;
            }
            continue;
        }
        if (status < 0) return 0;
        // A keyframe is useful only if it belongs to the requested section.
        // Advance past an unusually long GOP, or up to the target on a retry.
        if (f->best_effort_timestamp != AV_NOPTS_VALUE) {
            double pts = ((double)f->best_effort_timestamp - start) * av_q2d(s->time_base);
            if (pts + tolerance + 0.000001 < seconds) continue;
            if (trace_enabled) fprintf(stderr, "[native] target=%.3f actual=%.3f\n", seconds, pts);
        }
        if (f->width <= 0 || f->height <= 0 || f->width > 16384 || f->height > 16384) return 0;
        int edge = f->width > f->height ? f->width : f->height;
        int w = (EDGE * f->width + edge/2) / edge;
        int h = (EDGE * f->height + edge/2) / edge;
        if (!w || !h || capacity < (size_t)w*h*3 + 64) return 0;
        p->scale = sws_getCachedContext(p->scale, f->width, f->height, f->format,
                w, h, AV_PIX_FMT_RGB24, SWS_BILINEAR, NULL, NULL, NULL);
        if (!p->scale) return 0;
        // Keep every destination row aligned, even for portrait or odd widths.
        // Reserve space for the alignment offset and a final SIMD overrun guard.
        if (!p->scratch) {
            p->scratch = malloc(RGB_STRIDE * EDGE + ALIGNMENT - 1 + AV_INPUT_BUFFER_PADDING_SIZE);
            if (!p->scratch) return 0;
        }
        size_t offset_bytes = (0 - (uintptr_t)p->scratch) & (ALIGNMENT - 1);
        uint8_t *aligned = p->scratch + offset_bytes;
        uint8_t *planes[4] = {aligned};
        int strides[4] = {RGB_STRIDE};
        if (sws_scale(p->scale, (const uint8_t *const *)f->data, f->linesize,
                      0, f->height, planes, strides) != h) return 0;
        // The v1 Rust caller expects tightly packed RGB without row padding.
        size_t row_bytes = (size_t)w * 3;
        for (int y = 0; y < h; ++y)
            memcpy(rgb + y * row_bytes, aligned + y * RGB_STRIDE, row_bytes);
        *width = w;
        *height = h;
        return 1;
    }
    return 0;
}
