// TableOpener — крошечное приложение-обработчик «Открыть с помощью Table».
// Получает файл от LaunchServices и передаёт его работающему Table по HTTP,
// либо запускает Table с этим файлом.
#import <Cocoa/Cocoa.h>

static NSString *StateDir(void) {
    return [NSHomeDirectory() stringByAppendingPathComponent:@"Library/Application Support/wbtable"];
}

static NSString *TableAppPath(void) {
    // TableOpener.app лежит рядом с Table.app
    NSString *bundlePath = [[NSBundle mainBundle] bundlePath];
    NSString *parent = [bundlePath stringByDeletingLastPathComponent];
    return [parent stringByAppendingPathComponent:@"Table.app"];
}

static NSString *JSONEscape(NSString *s) {
    NSMutableString *out = [NSMutableString stringWithString:s];
    [out replaceOccurrencesOfString:@"\\" withString:@"\\\\" options:0 range:NSMakeRange(0, out.length)];
    [out replaceOccurrencesOfString:@"\"" withString:@"\\\"" options:0 range:NSMakeRange(0, out.length)];
    return out;
}

@interface Opener : NSObject <NSApplicationDelegate>
@property(nonatomic) BOOL handled;
@end

@implementation Opener

- (void)forward:(NSString *)path {
    NSString *portFile = [StateDir() stringByAppendingPathComponent:@"port"];
    NSString *port = [NSString stringWithContentsOfFile:portFile encoding:NSUTF8StringEncoding error:nil];
    port = [port stringByTrimmingCharactersInSet:[NSCharacterSet whitespaceAndNewlineCharacterSet]];
    if (port.length > 0) {
        NSURL *url = [NSURL URLWithString:[NSString stringWithFormat:@"http://127.0.0.1:%@/api/open", port]];
        NSMutableURLRequest *req = [NSMutableURLRequest requestWithURL:url];
        req.HTTPMethod = @"POST";
        req.timeoutInterval = 3;
        [req setValue:@"application/json" forHTTPHeaderField:@"Content-Type"];
        NSString *body = [NSString stringWithFormat:@"{\"path\":\"%@\"}", JSONEscape(path)];
        req.HTTPBody = [body dataUsingEncoding:NSUTF8StringEncoding];
        NSURLSessionDataTask *task = [[NSURLSession sharedSession]
            dataTaskWithRequest:req
              completionHandler:^(NSData *data, NSURLResponse *resp, NSError *err) {
                NSInteger code = [(NSHTTPURLResponse *)resp statusCode];
                if (!err && code == 200) {
                    NSLog(@"opened via running app: %@", path);
                } else {
                    [self launchWithPath:path];
                }
                dispatch_async(dispatch_get_main_queue(), ^{ [NSApp terminate:nil]; });
              }];
        [task resume];
        return;
    }
    [self launchWithPath:path];
    dispatch_after(dispatch_time(DISPATCH_TIME_NOW, (int64_t)(1.0 * NSEC_PER_SEC)),
                   dispatch_get_main_queue(), ^{ [NSApp terminate:nil]; });
}

- (void)launchWithPath:(NSString *)path {
    NSTask *task = [[NSTask alloc] init];
    task.launchPath = @"/usr/bin/open";
    task.arguments = @[ @"-a", TableAppPath(), @"--args", path ];
    @try {
        [task launch];
    } @catch (NSException *e) {
        NSLog(@"не удалось запустить Table: %@", e);
    }
}

- (void)application:(NSApplication *)app openFiles:(NSArray<NSString *> *)files {
    for (NSString *f in files) {
        [self forward:f];
    }
    [app replyToOpenOrPrint:NSApplicationDelegateReplySuccess];
}

- (void)applicationDidFinishLaunching:(NSNotification *)note {
    // если событие с файлом не пришло за 4 секунды — просто выходим
    dispatch_after(dispatch_time(DISPATCH_TIME_NOW, (int64_t)(4.0 * NSEC_PER_SEC)),
                   dispatch_get_main_queue(), ^{ [NSApp terminate:nil]; });
}

@end

int main(int argc, const char *argv[]) {
    @autoreleasepool {
        [NSApplication sharedApplication];
        Opener *o = [Opener new];
        [NSApp setDelegate:o];
        [NSApp setActivationPolicy:NSApplicationActivationPolicyAccessory];
        [NSApp run];
    }
    return 0;
}
