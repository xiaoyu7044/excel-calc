/*
 * EventToken.h — 兼容 mingw 的 EventRegistrationToken 定义
 * 与 Windows SDK 10.0.xxxxx.0 um/EventToken.h 等价
 */
#ifndef __EVENTTOKEN_H__
#define __EVENTTOKEN_H__

#ifdef __cplusplus
extern "C" {
#endif

#if defined(_WIN64)
typedef struct __tagEventRegistrationToken {
    __int64 value;
} EventRegistrationToken;
#else
typedef struct __tagEventRegistrationToken {
    __int64 value;
} EventRegistrationToken;
#endif

#ifdef __cplusplus
}
#endif

#endif /* __EVENTTOKEN_H__ */
