import UIKit

@main
class AppDelegate: UIResponder, UIApplicationDelegate {
    var window: UIWindow?
    let controller = WebViewController()

    func application(_ application: UIApplication,
                     didFinishLaunchingWithOptions launchOptions: [UIApplication.LaunchOptionsKey: Any]?) -> Bool {
        let w = UIWindow(frame: UIScreen.main.bounds)
        w.rootViewController = controller
        w.makeKeyAndVisible()
        window = w
        if let url = launchOptions?[.url] as? URL { controller.openFile(url) }
        return true
    }

    // mở file từ ứng dụng khác (Tệp, Zalo, Mail… → "Mở bằng Sửa Văn Bản")
    func application(_ app: UIApplication, open url: URL, options: [UIApplication.OpenURLOptionsKey: Any] = [:]) -> Bool {
        controller.openFile(url)
        return true
    }
}
