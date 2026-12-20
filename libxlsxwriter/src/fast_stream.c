#ifndef _POSIX_C_SOURCE
#define _POSIX_C_SOURCE 200809L
#endif
#include <stdlib.h>
#include <stdio.h>
#include <string.h>
#include <ctype.h>
#include <math.h>
#include <pthread.h>
#include <zlib.h>
#ifdef _WIN32
#include <process.h>
#else
#include <fcntl.h>
#include <unistd.h>
#endif

#include "xlsxwriter/fast_stream.h"
#include "xlsxwriter/xmlwriter.h"
#include "xlsxwriter/utility.h"

static int64_t
fs_current_pid(void)
{
#ifdef _WIN32
    return (int64_t)_getpid();
#else
    return (int64_t)getpid();
#endif
}

__extension__ typedef unsigned __int128 lxw_u128_t;

/* Precomputed 2-digit decimal table */
static const char FS_DIGITS2[201] =
    "00010203040506070809"
    "10111213141516171819"
    "20212223242526272829"
    "30313233343536373839"
    "40414243444546474849"
    "50515253545556575859"
    "60616263646566676869"
    "70717273747576777879"
    "80818283848586878889"
    "90919293949596979899";

/* Precomputed Excel column names A..XFD (16,384 columns) */
static char    FS_COL_NAMES[16384][4];
static uint8_t FS_COL_LENS[16384];

/* Precomputed 128-bit binary approximations of 10^k for fast exact %.16G */
typedef struct {
    uint64_t hi;
    uint64_t lo;
    int32_t  exp2;
} fs_u128_pow10_t;

#define FS_POW10_MIN (-30)
#define FS_POW10_MAX (30)
static fs_u128_pow10_t FS_POW10_TBL[FS_POW10_MAX - FS_POW10_MIN + 1];

/* Precomputed 128-bit truncated power-of-5 table for Eisel-Lemire exact dec128->double */
#define FS_EL_MIN_EXP (-342)
#define FS_EL_MAX_EXP (308)
#define FS_EL_TBL_LEN (FS_EL_MAX_EXP - FS_EL_MIN_EXP + 1)
static fs_u128_pow10_t FS_EL_POW5[FS_EL_TBL_LEN];

static pthread_mutex_t fs_tmpfile_bytes_mu = PTHREAD_MUTEX_INITIALIZER;
static uint64_t fs_last_closed_tmpfile_bytes = 0;

uint64_t
lxw_fast_stream_last_closed_tmpfile_bytes(void)
{
    uint64_t bytes;
    pthread_mutex_lock(&fs_tmpfile_bytes_mu);
    bytes = fs_last_closed_tmpfile_bytes;
    pthread_mutex_unlock(&fs_tmpfile_bytes_mu);
    return bytes;
}

void
lxw_fast_stream_reset_tmpfile_bytes(void)
{
    pthread_mutex_lock(&fs_tmpfile_bytes_mu);
    fs_last_closed_tmpfile_bytes = 0;
    pthread_mutex_unlock(&fs_tmpfile_bytes_mu);
}

void
lxw_fast_stream_record_tmpfile_bytes(uint64_t bytes)
{
    pthread_mutex_lock(&fs_tmpfile_bytes_mu);
    fs_last_closed_tmpfile_bytes += bytes;
    pthread_mutex_unlock(&fs_tmpfile_bytes_mu);
}

static void
fs_init_el_pow5_table(void)
{
    int q;
    for (q = FS_EL_MIN_EXP; q <= FS_EL_MAX_EXP; q++) {
        uint64_t num[16], den[16];
        int i;
        memset(num, 0, sizeof(num));
        memset(den, 0, sizeof(den));
        if (q >= 0) {
            int top = 0, hbit, b;
            lxw_u128_t val = 0;
            num[0] = 1;
            for (i = 0; i < q; i++) {
                lxw_u128_t carry = 0;
                int j;
                for (j = 0; j <= top; j++) {
                    lxw_u128_t v = (lxw_u128_t)num[j] * 5 + carry;
                    num[j] = (uint64_t)v;
                    carry = v >> 64;
                }
                if (carry) num[++top] = (uint64_t)carry;
            }
            hbit = top * 64 + (63 - __builtin_clzll(num[top]));
            for (b = 0; b < 128; b++) {
                int bit_pos = hbit - b;
                val <<= 1;
                if (bit_pos >= 0 && ((num[bit_pos / 64] >> (bit_pos % 64)) & 1ULL))
                    val |= 1;
            }
            FS_EL_POW5[q - FS_EL_MIN_EXP].hi   = (uint64_t)(val >> 64);
            FS_EL_POW5[q - FS_EL_MIN_EXP].lo   = (uint64_t)val;
            FS_EL_POW5[q - FS_EL_MIN_EXP].exp2 = q + hbit - 127;
        } else {
            int aq = -q, top = 0, dbits, shift, step;
            uint64_t rem[16];
            lxw_u128_t quo = 0;
            den[0] = 1;
            for (i = 0; i < aq; i++) {
                lxw_u128_t carry = 0;
                int j;
                for (j = 0; j <= top; j++) {
                    lxw_u128_t v = (lxw_u128_t)den[j] * 5 + carry;
                    den[j] = (uint64_t)v;
                    carry = v >> 64;
                }
                if (carry) den[++top] = (uint64_t)carry;
            }
            dbits = top * 64 + (64 - __builtin_clzll(den[top]));
            shift = dbits;
            memset(rem, 0, sizeof(rem));
            rem[shift / 64] = 1ULL << (shift % 64);
            for (step = 0; step < 128; step++) {
                int ge = 1, j;
                uint64_t carry = 0;
                for (j = 15; j >= 0; j--) {
                    if (rem[j] != den[j]) { ge = (rem[j] > den[j]); break; }
                }
                quo <<= 1;
                if (ge) {
                    uint64_t borrow = 0;
                    quo |= 1;
                    for (j = 0; j < 16; j++) {
                        uint64_t sub = den[j] + borrow;
                        uint64_t nb = (sub < den[j]) || (rem[j] < sub);
                        rem[j] -= sub;
                        borrow = nb;
                    }
                }
                for (j = 0; j < 16; j++) {
                    uint64_t nc = rem[j] >> 63;
                    rem[j] = (rem[j] << 1) | carry;
                    carry = nc;
                }
            }
            FS_EL_POW5[q - FS_EL_MIN_EXP].hi   = (uint64_t)(quo >> 64);
            FS_EL_POW5[q - FS_EL_MIN_EXP].lo   = (uint64_t)quo;
            FS_EL_POW5[q - FS_EL_MIN_EXP].exp2 = q - shift - 127;
        }
    }
}

static pthread_once_t fs_tables_once = PTHREAD_ONCE_INIT;

static void
fs_init_tables(void)
{
    uint32_t c;
    int k, j, b;

    /* 1. Precompute column names A..XFD */
    for (c = 0; c < 16384; c++) {
        uint32_t n = c + 1;
        char tmp[4];
        int len = 0;
        while (n > 0) {
            uint32_t rem = (n - 1) % 26;
            tmp[len++] = (char)('A' + rem);
            n = (n - 1) / 26;
        }
        FS_COL_LENS[c] = (uint8_t)len;
        for (j = 0; j < len; j++) {
            FS_COL_NAMES[c][j] = tmp[len - 1 - j];
        }
    }

    /* 2. Precompute 128-bit exact 10^k table for k in [-30, 30] */
    {
        lxw_u128_t cur = ((lxw_u128_t)1) << 127;
        FS_POW10_TBL[0 - FS_POW10_MIN].hi = (uint64_t)(cur >> 64);
        FS_POW10_TBL[0 - FS_POW10_MIN].lo = (uint64_t)cur;
        FS_POW10_TBL[0 - FS_POW10_MIN].exp2 = -127;
    }

    for (k = 1; k <= FS_POW10_MAX; k++) {
        lxw_u128_t p5 = 1;
        int lz;
        lxw_u128_t norm;
        for (j = 0; j < k; j++) p5 *= 5;
        lz = (p5 >> 64) ? __builtin_clzll((uint64_t)(p5 >> 64))
                        : (64 + __builtin_clzll((uint64_t)p5));
        norm = p5 << lz;
        FS_POW10_TBL[k - FS_POW10_MIN].hi = (uint64_t)(norm >> 64);
        FS_POW10_TBL[k - FS_POW10_MIN].lo = (uint64_t)norm;
        FS_POW10_TBL[k - FS_POW10_MIN].exp2 = k - lz;
    }

    for (k = -1; k >= FS_POW10_MIN; k--) {
        int ak = -k;
        lxw_u128_t p5 = 1;
        int bits, shift;
        lxw_u128_t rem, q;
        for (j = 0; j < ak; j++) p5 *= 5;
        bits = 128 - ((p5 >> 64) ? __builtin_clzll((uint64_t)(p5 >> 64))
                                 : (64 + __builtin_clzll((uint64_t)p5)));
        shift = bits;
        rem = ((lxw_u128_t)1) << shift;
        if (rem < p5) {
            shift++;
            rem <<= 1;
        }
        q = 0;
        for (b = 127; b >= 0; b--) {
            if (rem >= p5) {
                q |= ((lxw_u128_t)1) << b;
                rem -= p5;
            }
            rem <<= 1;
        }
        FS_POW10_TBL[k - FS_POW10_MIN].hi = (uint64_t)(q >> 64);
        FS_POW10_TBL[k - FS_POW10_MIN].lo = (uint64_t)q;
        FS_POW10_TBL[k - FS_POW10_MIN].exp2 = k - shift - 127;
    }

    /* 3. Precompute 651-entry 128-bit power-of-5 table for Eisel-Lemire (<1ms once) */
    fs_init_el_pow5_table();
}

static int
fs_u64_to_digits(char *out, uint64_t v)
{
    char tmp[24];
    int n = 0, i;
    while (v >= 100) {
        uint64_t q = v / 100;
        uint32_t r = (uint32_t)(v - q * 100);
        v = q;
        tmp[n++] = FS_DIGITS2[r * 2 + 1];
        tmp[n++] = FS_DIGITS2[r * 2];
    }
    if (v >= 10) {
        uint32_t r = (uint32_t)v;
        tmp[n++] = FS_DIGITS2[r * 2 + 1];
        tmp[n++] = FS_DIGITS2[r * 2];
    } else {
        tmp[n++] = (char)('0' + v);
    }
    for (i = 0; i < n; i++) out[i] = tmp[n - 1 - i];
    return n;
}

int
lxw_fast_u32_to_str(char *buf, uint32_t v)
{
    int n = fs_u64_to_digits(buf, (uint64_t)v);
    buf[n] = '\0';
    return n;
}

/*
 * Exact %.16G formatter (0/1,000,033 byte diffs vs libc snprintf("%.16G")).
 * Preserves -0.0 -> "-0" and +0.0 -> "0".
 */
int
lxw_fast_fmt_g16(char *buf, double v)
{
    uint64_t bits, abs_bits, sig, int_part;
    int neg, raw_exp, exp2, exp10, k, sh, dlen, pos, z, ae;
    uint32_t frac16;
    double av;
    fs_u128_pow10_t p;
    lxw_u128_t prod_hi, prod_lo, prod, shifted;
    char digs[20];

    pthread_once(&fs_tables_once, fs_init_tables);

    memcpy(&bits, &v, 8);
    neg = (int)(bits >> 63);
    abs_bits = bits & 0x7FFFFFFFFFFFFFFFULL;

    if (abs_bits == 0) {
        if (neg) {
            buf[0] = '-'; buf[1] = '0'; buf[2] = '\0';
            return 2;
        }
        buf[0] = '0'; buf[1] = '\0';
        return 1;
    }

    raw_exp = (int)(abs_bits >> 52);
    if (raw_exp == 0 || raw_exp == 2047) {
        return sprintf(buf, "%.16G", v);
    }

    av = fabs(v);
    if (av >= 1.0 && av < 1e15) {
        uint64_t iv = (uint64_t)av;
        if ((double)iv == av) {
            pos = 0;
            if (neg) buf[pos++] = '-';
            pos += fs_u64_to_digits(buf + pos, iv);
            buf[pos] = '\0';
            return pos;
        }
    }

    exp2 = raw_exp - 1023 - 52;
    sig = (abs_bits & 0x000FFFFFFFFFFFFFULL) | 0x0010000000000000ULL;
    exp10 = ((raw_exp - 1023) * 78913) >> 18;
    k = 15 - exp10;
    if (k < FS_POW10_MIN || k > FS_POW10_MAX) {
        return sprintf(buf, "%.16G", v);
    }

    p = FS_POW10_TBL[k - FS_POW10_MIN];
    prod_hi = (lxw_u128_t)sig * (lxw_u128_t)p.hi;
    prod_lo = (lxw_u128_t)sig * (lxw_u128_t)p.lo;
    prod = prod_hi + (prod_lo >> 64);
    sh = exp2 + p.exp2 + 64 + 16;
    if (sh >= 0) {
        if (sh > 64) return sprintf(buf, "%.16G", v);
        shifted = prod << sh;
    } else {
        int rsh = -sh;
        if (rsh >= 128) return sprintf(buf, "%.16G", v);
        shifted = prod >> rsh;
    }
    int_part = (uint64_t)(shifted >> 16);
    frac16   = (uint32_t)(shifted & 0xFFFF);

    if (int_part >= 10000000000000000ULL) {
        exp10++;
        k = 15 - exp10;
        if (k < FS_POW10_MIN || k > FS_POW10_MAX) return sprintf(buf, "%.16G", v);
        p = FS_POW10_TBL[k - FS_POW10_MIN];
        prod_hi = (lxw_u128_t)sig * (lxw_u128_t)p.hi;
        prod_lo = (lxw_u128_t)sig * (lxw_u128_t)p.lo;
        prod = prod_hi + (prod_lo >> 64);
        sh = exp2 + p.exp2 + 64 + 16;
        if (sh >= 0) {
            if (sh > 64) return sprintf(buf, "%.16G", v);
            shifted = prod << sh;
        } else {
            int rsh = -sh;
            if (rsh >= 128) return sprintf(buf, "%.16G", v);
            shifted = prod >> rsh;
        }
        int_part = (uint64_t)(shifted >> 16);
        frac16   = (uint32_t)(shifted & 0xFFFF);
    } else if (int_part < 1000000000000000ULL) {
        exp10--;
        k = 15 - exp10;
        if (k < FS_POW10_MIN || k > FS_POW10_MAX) return sprintf(buf, "%.16G", v);
        p = FS_POW10_TBL[k - FS_POW10_MIN];
        prod_hi = (lxw_u128_t)sig * (lxw_u128_t)p.hi;
        prod_lo = (lxw_u128_t)sig * (lxw_u128_t)p.lo;
        prod = prod_hi + (prod_lo >> 64);
        sh = exp2 + p.exp2 + 64 + 16;
        if (sh >= 0) {
            if (sh > 64) return sprintf(buf, "%.16G", v);
            shifted = prod << sh;
        } else {
            int rsh = -sh;
            if (rsh >= 128) return sprintf(buf, "%.16G", v);
            shifted = prod >> rsh;
        }
        int_part = (uint64_t)(shifted >> 16);
        frac16   = (uint32_t)(shifted & 0xFFFF);
    }

    if ((frac16 >= 0x7FF0 && frac16 <= 0x8010) ||
        int_part < 1000000000000000ULL || int_part >= 10000000000000000ULL) {
        return sprintf(buf, "%.16G", v);
    }

    if (frac16 > 0x8000) {
        int_part++;
        if (int_part == 10000000000000000ULL) {
            int_part = 1000000000000000ULL;
            exp10++;
        }
    }

    dlen = fs_u64_to_digits(digs, int_part);
    while (dlen > 1 && digs[dlen - 1] == '0') dlen--;

    pos = 0;
    if (neg) buf[pos++] = '-';

    if (exp10 >= -4 && exp10 < 16) {
        if (exp10 < 0) {
            buf[pos++] = '0';
            buf[pos++] = '.';
            for (z = 0; z < (-exp10 - 1); z++) buf[pos++] = '0';
            memcpy(buf + pos, digs, (size_t)dlen);
            pos += dlen;
        } else if (exp10 + 1 >= dlen) {
            memcpy(buf + pos, digs, (size_t)dlen);
            pos += dlen;
            for (z = 0; z < (exp10 + 1 - dlen); z++) buf[pos++] = '0';
        } else {
            int int_d = exp10 + 1;
            memcpy(buf + pos, digs, (size_t)int_d);
            pos += int_d;
            buf[pos++] = '.';
            memcpy(buf + pos, digs + int_d, (size_t)(dlen - int_d));
            pos += (dlen - int_d);
        }
    } else {
        buf[pos++] = digs[0];
        if (dlen > 1) {
            buf[pos++] = '.';
            memcpy(buf + pos, digs + 1, (size_t)(dlen - 1));
            pos += (dlen - 1);
        }
        buf[pos++] = 'E';
        ae = exp10;
        if (ae < 0) { buf[pos++] = '-'; ae = -ae; }
        else        { buf[pos++] = '+'; }
        if (ae < 100) {
            buf[pos++] = FS_DIGITS2[ae * 2];
            buf[pos++] = FS_DIGITS2[ae * 2 + 1];
        } else {
            pos += fs_u64_to_digits(buf + pos, (uint64_t)ae);
        }
    }
    buf[pos] = '\0';
    return pos;
}

static int
fs_u128_to_dec(char *buf, lxw_u128_t v)
{
    char tmp[40];
    int n = 0, i;
    if (v == 0) {
        buf[0] = '0';
        return 1;
    }
    while (v >= 1000000000ULL) {
        uint64_t rem = (uint64_t)(v % 1000000000ULL);
        v /= 1000000000ULL;
        for (i = 0; i < 9; i++) {
            tmp[n++] = (char)('0' + (rem % 10));
            rem /= 10;
        }
    }
    {
        uint64_t lo = (uint64_t)v;
        while (lo > 0) {
            tmp[n++] = (char)('0' + (lo % 10));
            lo /= 10;
        }
    }
    for (i = 0; i < n; i++) buf[i] = tmp[n - 1 - i];
    return n;
}

/*
 * Exact 128-bit decimal product -> nearest IEEE-754 double via 128-bit Eisel-Lemire
 * with exact strtod fallback for subnormals, overflows, and ambiguous midpoints.
 * Proven 0 / 2,500,000 bit differences vs Ruby (BigDecimal(m, 0) * (p)).to_f.
 */
static double
fs_strtod_fallback(int sign, lxw_u128_t q, int64_t exp10)
{
    char buf[80];
    int pos = 0;
    if (exp10 > 1000)
        return sign < 0 ? -HUGE_VAL : HUGE_VAL;
    if (exp10 < -1000)
        return sign < 0 ? -0.0 : 0.0;
    if (sign < 0) buf[pos++] = '-';
    pos += fs_u128_to_dec(buf + pos, q);
    if (exp10 != 0) {
        char eb[24];
        int en = 0, i;
        int64_t ae = exp10;
        buf[pos++] = 'e';
        if (ae < 0) {
            buf[pos++] = '-';
            ae = -ae;
        }
        while (ae > 0) {
            eb[en++] = (char)('0' + (ae % 10));
            ae /= 10;
        }
        for (i = en - 1; i >= 0; i--) buf[pos++] = eb[i];
    }
    buf[pos] = '\0';
    return strtod(buf, NULL);
}

double
lxw_fast_exact_dec128_mul(int sign, uint64_t m_sig, int m_exp,
                          uint64_t p_sig, int p_exp)
{
    lxw_u128_t q = (lxw_u128_t)m_sig * (lxw_u128_t)p_sig;
    int64_t exp10 = (int64_t)m_exp + (int64_t)p_exp;
    uint64_t q_hi, q_lo, a1, a0, b1, b0, sig53, bits;
    int lz, top_bit, rsh, ieee_exp, biased_exp;
    lxw_u128_t qn, p11, p10, p01, mid_hi, p00_hi, mid_lo_sum, top, half, mask, rem;
    fs_u128_pow10_t p;
    double out;

    pthread_once(&fs_tables_once, fs_init_tables);

    if (q == 0) {
        return sign < 0 ? -0.0 : 0.0;
    }

    if (exp10 < FS_EL_MIN_EXP || exp10 > FS_EL_MAX_EXP) {
        return fs_strtod_fallback(sign, q, exp10);
    }

    q_hi = (uint64_t)(q >> 64);
    q_lo = (uint64_t)q;
    lz = q_hi ? __builtin_clzll(q_hi) : (64 + __builtin_clzll(q_lo));
    qn = q << lz;
    a1 = (uint64_t)(qn >> 64);
    a0 = (uint64_t)qn;

    p  = FS_EL_POW5[(int)exp10 - FS_EL_MIN_EXP];
    b1 = p.hi;
    b0 = p.lo;

    p11 = (lxw_u128_t)a1 * (lxw_u128_t)b1;
    p10 = (lxw_u128_t)a1 * (lxw_u128_t)b0;
    p01 = (lxw_u128_t)a0 * (lxw_u128_t)b1;
    mid_hi = (p10 >> 64) + (p01 >> 64);
    p00_hi = ((lxw_u128_t)a0 * (lxw_u128_t)b0) >> 64;
    mid_lo_sum = (lxw_u128_t)(uint64_t)p10 + (lxw_u128_t)(uint64_t)p01 + p00_hi;
    top = p11 + mid_hi + (mid_lo_sum >> 64);

    top_bit = (top >> 127) ? 1 : 0;
    rsh = 74 + top_bit;
    ieee_exp = p.exp2 - lz + 128 + 126 + top_bit;
    biased_exp = ieee_exp + 1023;

    if (biased_exp <= 0 || biased_exp >= 2047) {
        return fs_strtod_fallback(sign, q, exp10);
    }

    half = ((lxw_u128_t)1) << (rsh - 1);
    mask = (((lxw_u128_t)1) << rsh) - 1;
    rem  = top & mask;

    if (rem >= half - 8 && rem <= half + 8) {
        return fs_strtod_fallback(sign, q, exp10);
    }

    sig53 = (uint64_t)(top >> rsh);
    if (rem > half) {
        sig53++;
        if (sig53 == (1ULL << 53)) {
            sig53 >>= 1;
            biased_exp++;
            if (biased_exp >= 2047) {
                return fs_strtod_fallback(sign, q, exp10);
            }
        }
    }

    bits = ((uint64_t)(sign < 0 ? 1 : 0) << 63)
         | ((uint64_t)biased_exp << 52)
         | (sig53 & 0x000FFFFFFFFFFFFFULL);
    memcpy(&out, &bits, 8);
    return out;
}

int
lxw_fast_stream_has_io_error(lxw_fast_stream *fs)
{
    int err;
    if (!fs) return 0;
    if (fs->owner_pid != fs_current_pid()) {
        fs->async_active = 0;
        fs->io_error = 1;
        return 1;
    }
    if (fs->async_active) {
        pthread_mutex_lock(&fs->mu);
        err = fs->io_error;
        pthread_mutex_unlock(&fs->mu);
        return err;
    }
    return fs->io_error;
}

void
lxw_fast_stream_set_io_error(lxw_fast_stream *fs)
{
    if (!fs) return;
    if (fs->owner_pid != fs_current_pid()) {
        fs->async_active = 0;
        fs->io_error = 1;
        return;
    }
    if (fs->async_active) {
        pthread_mutex_lock(&fs->mu);
        fs->io_error = 1;
        pthread_mutex_unlock(&fs->mu);
        return;
    }
    fs->io_error = 1;
}

/* Deflate one buffer into tmpfile (single-owner: worker while async_active, foreground otherwise) */
static int
fs_deflate_chunk(lxw_fast_stream *fs, const char *buf, size_t len, int flush_mode)
{
    int ret;

    if (len > 0) {
        fs->crc = crc32(fs->crc, (const Bytef *)buf, (uInt)len);
        fs->uncompressed_len += (uint64_t)len;
    }

    fs->zs.next_in  = (Bytef *)buf;
    fs->zs.avail_in = (uInt)len;

    do {
        size_t have;
        fs->zs.next_out  = fs->z_out;
        fs->zs.avail_out = (uInt)LXW_FS_Z_OUT_SIZE;
        ret = deflate(&fs->zs, flush_mode);
        if (ret == Z_STREAM_ERROR) {
            return -1;
        }
        have = (size_t)LXW_FS_Z_OUT_SIZE - (size_t)fs->zs.avail_out;
        if (have > 0) {
            if (fwrite(fs->z_out, 1, have, fs->tmpfile) != have) {
                return -1;
            }
            fs->tmpfile_bytes += (uint64_t)have;
        }
    } while (fs->zs.avail_out == 0);

    return 0;
}

static void *
fs_worker_main(void *arg)
{
    lxw_fast_stream *fs = (lxw_fast_stream *)arg;
    pthread_mutex_lock(&fs->mu);
    for (;;) {
        while (fs->pending_buf < 0 && !fs->shutdown) {
            pthread_cond_wait(&fs->cv_work, &fs->mu);
        }
        if (fs->pending_buf >= 0) {
            int b = fs->pending_buf;
            size_t len = fs->pending_len;
            int already_err = fs->io_error;
            int rc = 0;
            pthread_mutex_unlock(&fs->mu);

            if (!already_err) {
                rc = fs_deflate_chunk(fs, fs->xml_bufs[b], len, Z_NO_FLUSH);
            }

            pthread_mutex_lock(&fs->mu);
            if (rc != 0)
                fs->io_error = 1;
            fs->pending_buf = -1;
            fs->pending_len = 0;
            pthread_cond_signal(&fs->cv_done);
        } else if (fs->shutdown) {
            break;
        }
    }
    pthread_mutex_unlock(&fs->mu);
    return NULL;
}

static void
fs_maybe_start_worker(lxw_fast_stream *fs)
{
    int mu_ok = 0, cw_ok = 0, cd_ok = 0;
    if (fs->async_attempted || fs->async_active) return;
    if (fs->owner_pid != fs_current_pid()) return;
    fs->async_attempted = 1;

    fs->xml_bufs[1] = (char *)malloc(LXW_FS_XML_BUF_SIZE);
    if (!fs->xml_bufs[1])
        return;

    if (pthread_mutex_init(&fs->mu, NULL) == 0) {
        mu_ok = 1;
        if (pthread_cond_init(&fs->cv_work, NULL) == 0) {
            cw_ok = 1;
            if (pthread_cond_init(&fs->cv_done, NULL) == 0) {
                cd_ok = 1;
                if (pthread_create(&fs->worker, NULL, fs_worker_main, fs) == 0) {
                    fs->async_active = 1;
                    return;
                }
            }
        }
    }

    if (cd_ok) pthread_cond_destroy(&fs->cv_done);
    if (cw_ok) pthread_cond_destroy(&fs->cv_work);
    if (mu_ok) pthread_mutex_destroy(&fs->mu);
    free(fs->xml_bufs[1]);
    fs->xml_bufs[1] = NULL;
    fs->async_active = 0;
}

static void
fs_stop_worker(lxw_fast_stream *fs)
{
    if (!fs->async_active) return;
    if (fs->owner_pid != fs_current_pid()) {
        /* Inherited across fork(): worker thread does not exist in child. */
        fs->async_active = 0;
        fs->io_error = 1;
        return;
    }
    pthread_mutex_lock(&fs->mu);
    while (fs->pending_buf >= 0) {
        pthread_cond_wait(&fs->cv_done, &fs->mu);
    }
    fs->shutdown = 1;
    pthread_cond_signal(&fs->cv_work);
    pthread_mutex_unlock(&fs->mu);
    pthread_join(fs->worker, NULL);
    pthread_mutex_destroy(&fs->mu);
    pthread_cond_destroy(&fs->cv_work);
    pthread_cond_destroy(&fs->cv_done);
    fs->async_active = 0;
}

/* Flush current xml_buf into background deflate worker (or synchronously) */
static int
fs_flush_deflate(lxw_fast_stream *fs, int flush_mode)
{
    if (fs->owner_pid != fs_current_pid()) {
        fs->async_active = 0;
        fs->io_error = 1;
        return -1;
    }
    if (lxw_fast_stream_has_io_error(fs)) return -1;

    if (flush_mode == Z_NO_FLUSH) {
        size_t len = fs->xml_pos;
        if (len == 0) return 0;

        /* Lazily start background deflate thread only once a sheet fills >256 KB */
        if (!fs->async_attempted) {
            fs_maybe_start_worker(fs);
        }

        if (fs->async_active) {
            pthread_mutex_lock(&fs->mu);
            while (fs->pending_buf >= 0) {
                pthread_cond_wait(&fs->cv_done, &fs->mu);
            }
            if (fs->io_error) {
                pthread_mutex_unlock(&fs->mu);
                return -1;
            }
            fs->pending_buf = fs->cur_buf;
            fs->pending_len = len;
            fs->cur_buf ^= 1;
            fs->xml_buf = fs->xml_bufs[fs->cur_buf];
            fs->xml_pos = 0;
            pthread_cond_signal(&fs->cv_work);
            pthread_mutex_unlock(&fs->mu);
            return 0;
        }
    }

    if (fs->async_active) {
        if (fs->xml_pos > 0) {
            if (fs_flush_deflate(fs, Z_NO_FLUSH) != 0) {
                fs_stop_worker(fs);
                return -1;
            }
        }
        fs_stop_worker(fs);
        if (fs->io_error) return -1;
        if (fs_deflate_chunk(fs, fs->xml_buf, 0, flush_mode) != 0) {
            fs->io_error = 1;
            return -1;
        }
        return 0;
    }

    {
        size_t len = fs->xml_pos;
        fs->xml_pos = 0;
        if (fs_deflate_chunk(fs, fs->xml_buf, len, flush_mode) != 0) {
            fs->io_error = 1;
            return -1;
        }
        return 0;
    }
}

lxw_fast_stream *
lxw_fast_stream_new(FILE *tmpfile, int compression_level)
{
    lxw_fast_stream *fs;
    int lvl = (compression_level >= 0 && compression_level <= 9)
                  ? compression_level
                  : Z_DEFAULT_COMPRESSION;

    pthread_once(&fs_tables_once, fs_init_tables);

    fs = (lxw_fast_stream *)calloc(1, sizeof(lxw_fast_stream));
    if (!fs) return NULL;

    fs->xml_bufs[0] = (char *)malloc(LXW_FS_XML_BUF_SIZE);
    fs->z_out       = (unsigned char *)malloc(LXW_FS_Z_OUT_SIZE);
    if (!fs->xml_bufs[0] || !fs->z_out) {
        free(fs->xml_bufs[0]);
        free(fs->z_out);
        free(fs);
        return NULL;
    }
    fs->cur_buf = 0;
    fs->xml_buf = fs->xml_bufs[0];

    fs->tmpfile = tmpfile;
#ifndef USE_FMEMOPEN
    if (tmpfile)
        setvbuf(tmpfile, NULL, _IONBF, 0);
#endif
    fs->compression_level = lvl;
    fs->last_row = -1;
    fs->owner_pid = fs_current_pid();
    fs->crc = crc32(0L, Z_NULL, 0);
    fs->pending_buf = -1;

    if (deflateInit2(&fs->zs, lvl, Z_DEFLATED, -MAX_WBITS, 8, Z_DEFAULT_STRATEGY) != Z_OK) {
        free(fs->xml_bufs[0]);
        free(fs->z_out);
        free(fs);
        return NULL;
    }
    fs->z_active = 1;
    return fs;
}

int
lxw_fast_stream_stage_row(lxw_fast_stream *fs, uint32_t row_num,
                          uint32_t count, const uint8_t *types,
                          const double *nums, const char *const *strs,
                          const uint32_t *str_lens, void *const *formats,
                          uint32_t url_count)
{
    uint32_t i;
    size_t need_str = 0;

    if (count > fs->pending_cap) {
        uint32_t new_cap = count < 32 ? 32 : count;
        uint8_t *nt = (uint8_t *)malloc(new_cap * sizeof(uint8_t));
        double *nn = (double *)malloc(new_cap * sizeof(double));
        size_t *no = (size_t *)malloc(new_cap * sizeof(size_t));
        uint32_t *nl = (uint32_t *)malloc(new_cap * sizeof(uint32_t));
        void **nf = (void **)malloc(new_cap * sizeof(void *));
        if (!nt || !nn || !no || !nl || !nf) {
            free(nt); free(nn); free(no); free(nl); free(nf);
            return -1;
        }
        free(fs->p_types);
        free(fs->p_nums);
        free(fs->p_str_offs);
        free(fs->p_str_lens);
        free(fs->p_fmts);
        fs->p_types = nt;
        fs->p_nums = nn;
        fs->p_str_offs = no;
        fs->p_str_lens = nl;
        fs->p_fmts = nf;
        fs->pending_cap = new_cap;
    }

    for (i = 0; i < count; i++) {
        uint8_t t = types[i];
        if (t == LXW_FAST_CELL_STRING || t == LXW_FAST_CELL_URL) {
            const char *s = strs ? strs[i] : NULL;
            uint32_t slen = str_lens ? str_lens[i] : (s ? (uint32_t)strlen(s) : 0);
            need_str += (size_t)slen + 1;
        }
    }

    if (need_str > fs->p_str_cap) {
        size_t new_cap = fs->p_str_cap ? fs->p_str_cap * 2 : 1024;
        char *nb;
        if (new_cap < need_str) new_cap = need_str;
        nb = (char *)malloc(new_cap);
        if (!nb) return -1;
        free(fs->p_str_buf);
        fs->p_str_buf = nb;
        fs->p_str_cap = new_cap;
    }

    fs->p_str_used = 0;
    for (i = 0; i < count; i++) {
        uint8_t t = types[i];
        fs->p_types[i] = t;
        fs->p_fmts[i] = formats ? formats[i] : NULL;
        fs->p_nums[i] = (t == LXW_FAST_CELL_NUMBER && nums) ? nums[i] : 0.0;
        if (t == LXW_FAST_CELL_STRING || t == LXW_FAST_CELL_URL) {
            const char *s = strs ? strs[i] : NULL;
            uint32_t slen = str_lens ? str_lens[i] : (s ? (uint32_t)strlen(s) : 0);
            fs->p_str_offs[i] = fs->p_str_used;
            fs->p_str_lens[i] = slen;
            if (slen > 0 && s) {
                memcpy(fs->p_str_buf + fs->p_str_used, s, (size_t)slen);
            }
            fs->p_str_buf[fs->p_str_used + slen] = '\0';
            fs->p_str_used += (size_t)slen + 1;
        } else {
            fs->p_str_offs[i] = 0;
            fs->p_str_lens[i] = 0;
        }
    }

    fs->has_pending_row = 1;
    fs->pending_row_num = row_num;
    fs->pending_count = count;
    fs->pending_url_count = url_count;
    return 0;
}

int
lxw_fast_stream_is_inherited(const lxw_fast_stream *fs)
{
    return fs != NULL && fs->owner_pid != fs_current_pid();
}

void
lxw_fast_stream_discard_inherited_file(FILE *fp)
{
    if (!fp) return;
#ifndef _WIN32
    {
        /* Do NOT call fclose(fp) in an inherited child: if the parent's
         * background deflate worker held glibc's per-FILE lock inside fwrite()
         * at fork() time, fclose(fp) deadlocks indefinitely. Closing the raw
         * descriptor releases the fd without flushing stdio buffers or locking. */
        int fd = fileno(fp);
        if (fd >= 0) {
            (void)close(fd);
        }
    }
#else
    fclose(fp);
#endif
}

void
lxw_fast_stream_free(lxw_fast_stream *fs)
{
    if (!fs) return;
    fs_stop_worker(fs);
    if (fs->z_active) {
        deflateEnd(&fs->zs);
        fs->z_active = 0;
    }
    free(fs->xml_bufs[0]);
    free(fs->xml_bufs[1]);
    free(fs->z_out);
    free(fs->p_types);
    free(fs->p_nums);
    free(fs->p_str_offs);
    free(fs->p_str_lens);
    free(fs->p_fmts);
    free(fs->p_str_buf);
    free(fs);
}

int
lxw_fast_stream_write(lxw_fast_stream *fs, const char *data, size_t len)
{
    if (lxw_fast_stream_has_io_error(fs)) return -1;
    if (len == 0) return 0;

    if (fs->xml_pos + len <= LXW_FS_XML_BUF_SIZE) {
        memcpy(fs->xml_buf + fs->xml_pos, data, len);
        fs->xml_pos += len;
        return 0;
    }

    if (fs->xml_pos > 0) {
        if (fs_flush_deflate(fs, Z_NO_FLUSH) != 0) return -1;
    }

    while (len > LXW_FS_XML_BUF_SIZE) {
        memcpy(fs->xml_buf, data, LXW_FS_XML_BUF_SIZE);
        fs->xml_pos = LXW_FS_XML_BUF_SIZE;
        if (fs_flush_deflate(fs, Z_NO_FLUSH) != 0) return -1;
        data += LXW_FS_XML_BUF_SIZE;
        len  -= LXW_FS_XML_BUF_SIZE;
    }

    if (len > 0) {
        memcpy(fs->xml_buf, data, len);
        fs->xml_pos = len;
    }
    return 0;
}

int
lxw_fast_stream_finish_body(lxw_fast_stream *fs)
{
    if (!fs) return 0;
    if (fs->owner_pid != fs_current_pid()) {
        fs->async_active = 0;
        fs->io_error = 1;
        return -1;
    }
    if (fs->finished)
        return fs->io_error ? -1 : 0;

    if (fs_flush_deflate(fs, Z_SYNC_FLUSH) != 0) {
        fs_stop_worker(fs);
        fs->finished = 1;
        return -1;
    }
    fs_stop_worker(fs);
    if (fs->io_error) {
        fs->finished = 1;
        return -1;
    }
    if (fflush(fs->tmpfile) != 0 || ferror(fs->tmpfile)) {
        fs->io_error = 1;
        fs->finished = 1;
        return -1;
    }
    fs->finished = 1;
    return 0;
}

static void
fs_ensure(lxw_fast_stream *fs, size_t need)
{
    if (fs->xml_pos + need > LXW_FS_XML_BUF_SIZE) {
        fs_flush_deflate(fs, Z_NO_FLUSH);
    }
}

void
lxw_fast_stream_row_open(lxw_fast_stream *fs, const char *row_str, int row_len)
{
    char *p;
    fs_ensure(fs, 32);
    if (lxw_fast_stream_has_io_error(fs)) return;
    p = fs->xml_buf + fs->xml_pos;
    memcpy(p, "<row r=\"", 8); p += 8;
    memcpy(p, row_str, (size_t)row_len); p += row_len;
    *p++ = '"'; *p++ = '>';
    fs->xml_pos = (size_t)(p - fs->xml_buf);
}

void
lxw_fast_stream_row_close(lxw_fast_stream *fs)
{
    char *p;
    fs_ensure(fs, 8);
    if (lxw_fast_stream_has_io_error(fs)) return;
    p = fs->xml_buf + fs->xml_pos;
    memcpy(p, "</row>", 6);
    fs->xml_pos += 6;
}

void
lxw_fast_stream_num_cell(lxw_fast_stream *fs, uint16_t col,
                         const char *row_str, int row_len,
                         int32_t style_index, double val)
{
    char *p;
    uint8_t clen = FS_COL_LENS[col];
    fs_ensure(fs, 96);
    if (lxw_fast_stream_has_io_error(fs)) return;

    p = fs->xml_buf + fs->xml_pos;
    memcpy(p, "<c r=\"", 6); p += 6;
    memcpy(p, FS_COL_NAMES[col], clen); p += clen;
    memcpy(p, row_str, (size_t)row_len); p += row_len;

    if (style_index) {
        memcpy(p, "\" s=\"", 5); p += 5;
        p += fs_u64_to_digits(p, (uint64_t)(uint32_t)style_index);
    }

    memcpy(p, "\"><v>", 5); p += 5;
    p += lxw_fast_fmt_g16(p, val);
    memcpy(p, "</v></c>", 8); p += 8;

    fs->xml_pos = (size_t)(p - fs->xml_buf);
}

void
lxw_fast_stream_blank_cell(lxw_fast_stream *fs, uint16_t col,
                           const char *row_str, int row_len,
                           int32_t style_index)
{
    char *p;
    uint8_t clen = FS_COL_LENS[col];
    if (!style_index) return;

    fs_ensure(fs, 48);
    if (lxw_fast_stream_has_io_error(fs)) return;

    p = fs->xml_buf + fs->xml_pos;
    memcpy(p, "<c r=\"", 6); p += 6;
    memcpy(p, FS_COL_NAMES[col], clen); p += clen;
    memcpy(p, row_str, (size_t)row_len); p += row_len;
    memcpy(p, "\" s=\"", 5); p += 5;
    p += fs_u64_to_digits(p, (uint64_t)(uint32_t)style_index);
    memcpy(p, "\"/>", 3); p += 3;

    fs->xml_pos = (size_t)(p - fs->xml_buf);
}

void
lxw_fast_stream_bool_cell(lxw_fast_stream *fs, uint16_t col,
                          const char *row_str, int row_len,
                          int32_t style_index, int truthy)
{
    char *p;
    uint8_t clen = FS_COL_LENS[col];

    fs_ensure(fs, 64);
    if (lxw_fast_stream_has_io_error(fs)) return;

    p = fs->xml_buf + fs->xml_pos;
    memcpy(p, "<c r=\"", 6); p += 6;
    memcpy(p, FS_COL_NAMES[col], clen); p += clen;
    memcpy(p, row_str, (size_t)row_len); p += row_len;
    if (style_index) {
        memcpy(p, "\" s=\"", 5); p += 5;
        p += fs_u64_to_digits(p, (uint64_t)(uint32_t)style_index);
    }
    memcpy(p, "\" t=\"b\"><v>", 11); p += 11;
    *p++ = truthy ? '1' : '0';
    memcpy(p, "</v></c>", 8); p += 8;

    fs->xml_pos = (size_t)(p - fs->xml_buf);
}

void
lxw_fast_stream_str_cell(lxw_fast_stream *fs, uint16_t col,
                         const char *row_str, int row_len,
                         int32_t style_index, const char *str,
                         size_t str_len, int already_ctrl_escaped)
{
    size_t i;
    int needs_xml_escape = 0;
    int needs_ctrl_escape = 0;
    const char *src = str;
    char *ctrl_copy = NULL;
    char *p;
    uint8_t clen = FS_COL_LENS[col];
    int preserve_ws;

    if (!src || str_len == 0) {
        if (style_index) {
            lxw_fast_stream_blank_cell(fs, col, row_str, row_len, style_index);
        }
        return;
    }

    /* Single pass scan for XML special chars, control chars, or literal _xHHHH_ escapes */
    for (i = 0; i < str_len; i++) {
        unsigned char ch = (unsigned char)src[i];
        if (ch == '&' || ch == '<' || ch == '>') {
            needs_xml_escape = 1;
        } else if (!already_ctrl_escaped && ch < 0x20 && ch != 0x0A && ch != 0x09) {
            needs_ctrl_escape = 1;
        } else if (!already_ctrl_escaped && ch == '_' && i + 6 < str_len &&
                   src[i + 1] == 'x') {
            unsigned char c6 = (unsigned char)src[i + 6];
            if (c6 == '_' || (c6 < 0x20 && c6 != 0x0A && c6 != 0x09)) {
                size_t k;
                int all_hex = 1;
                for (k = 2; k <= 5; k++) {
                    unsigned char hc = (unsigned char)src[i + k];
                    if (!((hc >= '0' && hc <= '9') ||
                          (hc >= 'A' && hc <= 'F') ||
                          (hc >= 'a' && hc <= 'f'))) {
                        all_hex = 0;
                        break;
                    }
                }
                if (all_hex) needs_ctrl_escape = 1;
            }
        }
    }

    if (needs_ctrl_escape) {
        static const char HEX[] = "0123456789ABCDEF";
        size_t out_len = 0;
        if (str_len > (((size_t)-1) - 1) / 7) {
            lxw_fast_stream_set_io_error(fs);
            return;
        }
        ctrl_copy = (char *)malloc(str_len * 7 + 1);
        if (!ctrl_copy) {
            lxw_fast_stream_set_io_error(fs);
            return;
        }
        for (i = 0; i < str_len; i++) {
            unsigned char ch = (unsigned char)src[i];
            if (ch < 0x20 && ch != 0x0A && ch != 0x09) {
                ctrl_copy[out_len++] = '_';
                ctrl_copy[out_len++] = 'x';
                ctrl_copy[out_len++] = '0';
                ctrl_copy[out_len++] = '0';
                ctrl_copy[out_len++] = HEX[(ch >> 4) & 0x0F];
                ctrl_copy[out_len++] = HEX[ch & 0x0F];
                ctrl_copy[out_len++] = '_';
            } else if (ch == '_' && i + 6 < str_len &&
                       src[i + 1] == 'x') {
                unsigned char c6 = (unsigned char)src[i + 6];
                if (c6 == '_' || (c6 < 0x20 && c6 != 0x0A && c6 != 0x09)) {
                    size_t k;
                    int all_hex = 1;
                    for (k = 2; k <= 5; k++) {
                        unsigned char hc = (unsigned char)src[i + k];
                        if (!((hc >= '0' && hc <= '9') ||
                              (hc >= 'A' && hc <= 'F') ||
                              (hc >= 'a' && hc <= 'f'))) {
                            all_hex = 0;
                            break;
                        }
                    }
                    if (all_hex) {
                        memcpy(ctrl_copy + out_len, "_x005F_", 7);
                        out_len += 7;
                    } else {
                        ctrl_copy[out_len++] = src[i];
                    }
                } else {
                    ctrl_copy[out_len++] = src[i];
                }
            } else {
                ctrl_copy[out_len++] = src[i];
            }
        }
        ctrl_copy[out_len] = '\0';
        src = ctrl_copy;
        str_len = out_len;
    }

    preserve_ws = (isspace((unsigned char)src[0]) || isspace((unsigned char)src[str_len - 1]));

    /* Prefix: <c r="COL+ROW"[ s="XF"] t="inlineStr"><is><t[ xml:space="preserve"]> */
    fs_ensure(fs, 128);
    if (lxw_fast_stream_has_io_error(fs)) { free(ctrl_copy); return; }

    p = fs->xml_buf + fs->xml_pos;
    memcpy(p, "<c r=\"", 6); p += 6;
    memcpy(p, FS_COL_NAMES[col], clen); p += clen;
    memcpy(p, row_str, (size_t)row_len); p += row_len;
    if (style_index) {
        memcpy(p, "\" s=\"", 5); p += 5;
        p += fs_u64_to_digits(p, (uint64_t)(uint32_t)style_index);
    }
    if (preserve_ws) {
        memcpy(p, "\" t=\"inlineStr\"><is><t xml:space=\"preserve\">", 44);
        p += 44;
    } else {
        memcpy(p, "\" t=\"inlineStr\"><is><t>", 23);
        p += 23;
    }
    fs->xml_pos = (size_t)(p - fs->xml_buf);

    /* Body */
    if (!needs_xml_escape) {
        lxw_fast_stream_write(fs, src, str_len);
    } else {
        for (i = 0; i < str_len; i++) {
            char c = src[i];
            if (c == '&')      lxw_fast_stream_write(fs, "&amp;", 5);
            else if (c == '<') lxw_fast_stream_write(fs, "&lt;", 4);
            else if (c == '>') lxw_fast_stream_write(fs, "&gt;", 4);
            else               lxw_fast_stream_write(fs, &c, 1);
        }
    }

    /* Suffix: </t></is></c> */
    fs_ensure(fs, 16);
    if (!lxw_fast_stream_has_io_error(fs)) {
        p = fs->xml_buf + fs->xml_pos;
        memcpy(p, "</t></is></c>", 13);
        fs->xml_pos += 13;
    }

    free(ctrl_copy);
}
