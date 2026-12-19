// Мост MASSA ↔ iOS (работает только внутри приложения из App Store)
(function(){
  function cap(){return window.Capacitor&&window.Capacitor.isNativePlatform&&window.Capacitor.isNativePlatform()}
  function P(n){return cap()&&window.Capacitor.Plugins?window.Capacitor.Plugins[n]:null}
  window.MASSA_NATIVE={
    on:function(){return !!cap()},
    // шаги, км и сон прошлой ночи из «Здоровья»
    health:async function(){var h=P('MassaHealth');if(!h)return null;try{await h.requestAuthorization();return await h.read()}catch(e){return null}},
    // ежедневные напоминания: утро, день, вечер
    reminders:async function(list){var n=P('LocalNotifications');if(!n)return false;try{var p=await n.requestPermissions();if(p.display!=='granted')return false;
      await n.cancel({notifications:[{id:101},{id:102},{id:103}]}).catch(function(){});
      await n.schedule({notifications:(list||[]).map(function(r,i){return{id:101+i,title:'MASSA',body:r.text,schedule:{on:{hour:r.h,minute:r.m},allowWhileIdle:true}}})});return true}catch(e){return false}},
    haptic:function(){var h=P('Haptics');if(h)h.impact({style:'LIGHT'}).catch(function(){})},
    share:async function(o){var s=P('Share');if(!s)return false;try{await s.share(o);return true}catch(e){return false}}
  };
})();
