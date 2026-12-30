"""Reproducible 32-bit market draws shared by Excel and the comparison engine.

The xoshiro128** 1.1 transition follows Blackman and Vigna's public-domain
reference. Trial seeds use the public-domain MurmurHash3 finalizer on distinct
counter values. The Excel implementation keeps its integers below 2**53.
"""
from math import cos, log, pi, sin, sqrt

MASK = 2**32 - 1
MODULUS = 2**32
SEED_STEP = 0x9E3779B9
MIX_A = 0x85EBCA6B
MIX_B = 0xC2B2AE35


def _rotl(value, bits):
    return ((value << bits) | (value >> (32 - bits))) & MASK


def _mix(value):
    value ^= value >> 16
    value = value * MIX_A & MASK
    value ^= value >> 13
    value = value * MIX_B & MASK
    return value ^ (value >> 16)


def seed_state(seed, trial):
    if type(seed) is not int or not 0 <= seed <= MASK:
        raise ValueError('Seed must be a whole number from 0 to 4,294,967,295.')
    if type(trial) is not int or not 1 <= trial <= 1000:
        raise ValueError('Trial must be a whole number from 1 to 1,000.')
    return tuple(_mix((seed + (4 * (trial - 1) + word) * SEED_STEP) & MASK)
                 for word in range(1, 5))


def next_word(state):
    a, b, c, d = state
    result = _rotl(b * 5 & MASK, 7) * 9 & MASK
    shifted = b << 9 & MASK
    c ^= a
    d ^= b
    b ^= c
    a ^= d
    c ^= shifted
    d = _rotl(d, 11)
    return result, (a, b, c, d)


def normal_draws(seed, trial, years):
    """Yield six independent normal shocks per year, in stable column order."""
    if type(years) is not int or not 0 <= years <= 125:
        raise ValueError('Years must be a whole number from 0 to 125.')
    state = seed_state(seed, trial)
    for _ in range(years):
        normals = []
        for _ in range(3):
            first, state = next_word(state)
            second, state = next_word(state)
            radius = sqrt(-2 * log((first + .5) / MODULUS))
            angle = 2 * pi * (second + .5) / MODULUS
            normals.extend((radius * cos(angle), radius * sin(angle)))
        yield tuple(normals)
