// ocr_lines.m —— 发票打印助手 macOS 版内置的 OCR 小工具
//
// 调用 macOS 自带的 Vision 框架做文字识别(就是系统「实况文本」用的那套引擎):
// 离线、无需联网、不依赖任何第三方库。Windows 版用 Windows.Media.Ocr, 这里输出
// 与之相同的结构, Python 侧的购买方识别逻辑(extract_buyer_from_lines 等)两边通用。
//
// 打包时在 macOS 上编译(macOS 13+ 才支持中文识别, 更老的系统由退出码 5 报告):
//   xcrun clang -fobjc-arc -O2 -mmacosx-version-min=10.15 -o ocr_lines ocr_lines.m \
//     -framework Foundation -framework Vision -framework ImageIO -framework CoreGraphics
//
// 用法:  ocr_lines <图片路径>
// 标准输出: JSON 数组 [{"t":"文本","x":左,"y":上,"w":宽,"h":高}]
//          坐标单位为图像素, 原点在左上角(与 Windows OCR 一致), 按阅读顺序排列
// 退出码: 0 成功  2 参数错误  3 图片读不出  4 识别失败  5 系统不支持中文识别

#import <Foundation/Foundation.h>
#import <CoreGraphics/CoreGraphics.h>
#import <ImageIO/ImageIO.h>
#import <Vision/Vision.h>
#import <objc/message.h>

static int fail(const char *tag, NSError *err) {
    fprintf(stderr, "%s: %s\n", tag,
            err ? err.localizedDescription.UTF8String : "-");
    return 4;
}

int main(int argc, const char *argv[]) {
    @autoreleasepool {
        if (argc < 2) {
            fprintf(stderr, "usage: ocr_lines <image>\n");
            return 2;
        }
        NSString *path = [NSString stringWithUTF8String:argv[1]];
        NSURL *url = [NSURL fileURLWithPath:path];

        // 图片像素尺寸: Vision 给的是 0~1 的归一化坐标, 换算成像素
        CGImageSourceRef src = CGImageSourceCreateWithURL(
            (__bridge CFURLRef)url, NULL);
        if (!src) {
            fprintf(stderr, "image-error: cannot open %s\n", argv[1]);
            return 3;
        }
        CGFloat W = 0, H = 0;
        CFDictionaryRef props = CGImageSourceCopyPropertiesAtIndex(src, 0, NULL);
        if (props) {
            CFNumberRef w = (CFNumberRef)CFDictionaryGetValue(
                props, kCGImagePropertyPixelWidth);
            CFNumberRef h = (CFNumberRef)CFDictionaryGetValue(
                props, kCGImagePropertyPixelHeight);
            if (w) CFNumberGetValue(w, kCFNumberCGFloatType, &W);
            if (h) CFNumberGetValue(h, kCFNumberCGFloatType, &H);
            CFRelease(props);
        }
        CFRelease(src);
        if (W <= 0 || H <= 0) {
            fprintf(stderr, "image-error: no pixel size\n");
            return 3;
        }

        VNRecognizeTextRequest *req = [[VNRecognizeTextRequest alloc] init];
        req.recognitionLevel = VNRequestTextRecognitionLevelAccurate;   // 精确模式才支持中文
        req.usesLanguageCorrection = NO;    // 公司名称不能被“纠错”改字

        // 系统支持的识别语言: 新 SDK 是属性 supportedRecognitionLanguages,
        // 旧 SDK 是方法 supportedRecognitionLanguagesAndReturnError:, 两种写法都兼容
        NSArray<NSString *> *langs = nil;
        if (@available(macOS 12.0, *)) {
            SEL s1 = NSSelectorFromString(@"supportedRecognitionLanguages");
            SEL s2 = NSSelectorFromString(@"supportedRecognitionLanguagesAndReturnError:");
            if ([req respondsToSelector:s1]) {
                langs = ((id (*)(id, SEL))objc_msgSend)(req, s1);
            } else if ([req respondsToSelector:s2]) {
                langs = ((id (*)(id, SEL, NSError **))objc_msgSend)(req, s2, NULL);
            }
        }
        BOOL zh = NO;
        for (NSString *l in langs) {
            if ([l isEqualToString:@"zh-Hans"]) { zh = YES; break; }
        }
        if (!zh) {
            fprintf(stderr, "lang-error: zh-Hans not supported on this macOS\n");
            return 5;
        }
        req.recognitionLanguages = @[@"zh-Hans", @"en-US"];

        VNImageRequestHandler *handler =
            [[VNImageRequestHandler alloc] initWithURL:url options:@{}];
        NSError *err = nil;
        if (![handler performRequests:@[req] error:&err]) {
            return fail("vision-error", err);
        }

        NSMutableArray *out = [NSMutableArray array];
        for (VNRecognizedTextObservation *obs in req.results) {
            NSArray<VNRecognizedText *> *top = [obs topCandidates:1];
            if (top.count == 0) continue;
            NSString *t = top[0].string;
            t = [t stringByTrimmingCharactersInSet:
                 [NSCharacterSet whitespaceAndNewlineCharacterSet]];
            if (t.length == 0) continue;
            CGRect bb = obs.boundingBox;       // 归一化坐标, 原点在左下
            [out addObject:@{
                @"t": t,
                @"x": @((int)llround(bb.origin.x * W)),
                @"y": @((int)llround((1.0 - CGRectGetMaxY(bb)) * H)),
                @"w": @((int)llround(bb.size.width * W)),
                @"h": @((int)llround(bb.size.height * H)),
            }];
        }
        // 阅读顺序: 先按行(上→下), 同一行再按列(左→右)
        [out sortUsingComparator:^NSComparisonResult(
            NSDictionary *a, NSDictionary *b) {
            int ay = [a[@"y"] intValue], by = [b[@"y"] intValue];
            if (ay != by) return ay < by ? NSOrderedAscending : NSOrderedDescending;
            int ax = [a[@"x"] intValue], bx = [b[@"x"] intValue];
            if (ax != bx) return ax < bx ? NSOrderedAscending : NSOrderedDescending;
            return NSOrderedSame;
        }];

        NSData *json = [NSJSONSerialization dataWithJSONObject:out
                                                       options:0 error:&err];
        if (!json) return fail("json-error", err);
        fwrite(json.bytes, 1, json.length, stdout);
        return 0;
    }
}
