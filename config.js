// 公開用の設定（窓口のアドレスと、ログインの戻り先）。鍵・ID は置かない（ログインの Client ID は窓口の bootstrap から受け取る）。
window.APP_CONFIG = Object.freeze({ gasUrl: 'https://script.google.com/macros/s/AKfycbzQuEF94REKWk8dKH6Z9Kk2UbX0QD9BMNyMyoVaxeabWRcs1TCjT3WEXt-fzJv0_jg3/exec', oauthRedirectUri: 'https://acoop-ai.github.io/bumon-release/', clientId: '', dev: false });
