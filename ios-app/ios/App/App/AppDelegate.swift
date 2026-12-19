import UIKit
import Capacitor

@UIApplicationMain
class AppDelegate: UIResponder, UIApplicationDelegate {

    var window: UIWindow?

    func application(_ application: UIApplication, didFinishLaunchingWithOptions launchOptions: [UIApplication.LaunchOptionsKey: Any]?) -> Bool {
        // Override point for customization after application launch.
        return true
    }

    func applicationWillResignActive(_ application: UIApplication) {
        // Sent when the application is about to move from active to inactive state. This can occur for certain types of temporary interruptions (such as an incoming phone call or SMS message) or when the user quits the application and it begins the transition to the background state.
        // Use this method to pause ongoing tasks, disable timers, and invalidate graphics rendering callbacks. Games should use this method to pause the game.
    }

    func applicationDidEnterBackground(_ application: UIApplication) {
        // Use this method to release shared resources, save user data, invalidate timers, and store enough application state information to restore your application to its current state in case it is terminated later.
        // If your application supports background execution, this method is called instead of applicationWillTerminate: when the user quits.
    }

    func applicationWillEnterForeground(_ application: UIApplication) {
        // Called as part of the transition from the background to the active state; here you can undo many of the changes made on entering the background.
    }

    func applicationDidBecomeActive(_ application: UIApplication) {
        // Restart any tasks that were paused (or not yet started) while the application was inactive. If the application was previously in the background, optionally refresh the user interface.
    }

    func applicationWillTerminate(_ application: UIApplication) {
        // Called when the application is about to terminate. Save data if appropriate. See also applicationDidEnterBackground:.
    }

    func application(_ app: UIApplication, open url: URL, options: [UIApplication.OpenURLOptionsKey: Any] = [:]) -> Bool {
        // Called when the app was launched with a url. Feel free to add additional processing here,
        // but if you want the App API to support tracking app url opens, make sure to keep this call
        return ApplicationDelegateProxy.shared.application(app, open: url, options: options)
    }

    func application(_ application: UIApplication, continue userActivity: NSUserActivity, restorationHandler: @escaping ([UIUserActivityRestoring]?) -> Void) -> Bool {
        // Called when the app was launched with an activity, including Universal Links.
        // Feel free to add additional processing here, but if you want the App API to support
        // tracking app url opens, make sure to keep this call
        return ApplicationDelegateProxy.shared.application(application, continue: userActivity, restorationHandler: restorationHandler)
    }

}

// MARK: - MASSA: окно приложения с нативными плагинами
import HealthKit

class MassaViewController: CAPBridgeViewController {
    override open func capacitorDidLoad() {
        bridge?.registerPluginInstance(MassaHealthPlugin())
    }
}

// MARK: - MASSA: шаги, дистанция и сон из «Здоровья» (только чтение)
@objc(MassaHealthPlugin)
public class MassaHealthPlugin: CAPPlugin, CAPBridgedPlugin {
    public let identifier = "MassaHealthPlugin"
    public let jsName = "MassaHealth"
    public let pluginMethods: [CAPPluginMethod] = [
        CAPPluginMethod(name: "requestAuthorization", returnType: CAPPluginReturnPromise),
        CAPPluginMethod(name: "read", returnType: CAPPluginReturnPromise)
    ]
    private let store = HKHealthStore()

    private var readTypes: Set<HKObjectType> {
        var s = Set<HKObjectType>()
        if let t = HKObjectType.quantityType(forIdentifier: .stepCount) { s.insert(t) }
        if let t = HKObjectType.quantityType(forIdentifier: .distanceWalkingRunning) { s.insert(t) }
        if let t = HKObjectType.categoryType(forIdentifier: .sleepAnalysis) { s.insert(t) }
        return s
    }

    @objc func requestAuthorization(_ call: CAPPluginCall) {
        guard HKHealthStore.isHealthDataAvailable() else { call.resolve(["available": false]); return }
        store.requestAuthorization(toShare: nil, read: readTypes) { ok, _ in call.resolve(["available": true, "granted": ok]) }
    }

    @objc func read(_ call: CAPPluginCall) {
        guard HKHealthStore.isHealthDataAvailable() else { call.resolve(["available": false]); return }
        let cal = Calendar.current, now = Date(), start = cal.startOfDay(for: now)
        let group = DispatchGroup()
        var steps = 0.0, meters = 0.0
        var sleep: [String: Any] = [:]

        func sum(_ id: HKQuantityTypeIdentifier, _ unit: HKUnit, _ done: @escaping (Double) -> Void) {
            guard let type = HKQuantityType.quantityType(forIdentifier: id) else { done(0); return }
            group.enter()
            let pred = HKQuery.predicateForSamples(withStart: start, end: now, options: .strictStartDate)
            let q = HKStatisticsQuery(quantityType: type, quantitySamplePredicate: pred, options: .cumulativeSum) { _, res, _ in
                done(res?.sumQuantity()?.doubleValue(for: unit) ?? 0); group.leave()
            }
            store.execute(q)
        }
        sum(.stepCount, .count()) { steps = $0 }
        sum(.distanceWalkingRunning, .meter()) { meters = $0 }

        if let st = HKObjectType.categoryType(forIdentifier: .sleepAnalysis) {
            group.enter()
            let from = cal.date(byAdding: .hour, value: -20, to: now) ?? now
            let pred = HKQuery.predicateForSamples(withStart: from, end: now, options: [])
            let q = HKSampleQuery(sampleType: st, predicate: pred, limit: HKObjectQueryNoLimit, sortDescriptors: [NSSortDescriptor(key: HKSampleSortIdentifierStartDate, ascending: true)]) { _, samples, _ in
                let asleep = (samples as? [HKCategorySample] ?? []).filter { s in
                    if #available(iOS 16.0, *) {
                        return [HKCategoryValueSleepAnalysis.asleepCore.rawValue, HKCategoryValueSleepAnalysis.asleepDeep.rawValue, HKCategoryValueSleepAnalysis.asleepREM.rawValue, HKCategoryValueSleepAnalysis.asleepUnspecified.rawValue].contains(s.value)
                    }
                    return s.value == HKCategoryValueSleepAnalysis.asleep.rawValue
                }
                if let first = asleep.first, let last = asleep.last {
                    let secs = asleep.reduce(0.0) { $0 + $1.endDate.timeIntervalSince($1.startDate) }
                    let f = DateFormatter(); f.dateFormat = "HH:mm"
                    sleep = ["bed": f.string(from: first.startDate), "wake": f.string(from: last.endDate), "h": (secs / 360).rounded() / 10]
                }
                group.leave()
            }
            store.execute(q)
        }
        group.notify(queue: .main) {
            call.resolve(["available": true, "steps": Int(steps.rounded()), "km": (meters / 10).rounded() / 100, "sleep": sleep])
        }
    }
}
