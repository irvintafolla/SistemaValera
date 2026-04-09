document.getElementById("upload1").onsubmit = function (event) {
    showLoading();
}

document.getElementById("buttonFechas").onsubmit = function (event) {
    showLoading();
}

document.getElementById("buttonExcel").onsubmit = function (event) {
    showLoading();
}


document.getElementById("DescargaExistentes").addEventListener("submit", function (event) {
    showLoading();
    cookie('#cookieValue');
});


document.getElementById("DescargaNoexistentes").addEventListener("submit", function (event) {
    showLoading();
    cookie('#cookieValue2')
});


function cookie(id) {
    $(id).val(Date.now().toString());

    // Comenzar a verificar la cookie
    let _tmr = window.setInterval(function () {
        let _str = 'dlc=' + $(id).val();
        if (document.cookie.indexOf(_str) !== -1) {
            // Si la cookie se encuentra, detener el temporizador y ocultar la animación
            $('body').removeClass("loading");
            window.clearInterval(_tmr);
            HideLoading();
        }
    }, 200);
}

$(document).ready(function () {
    $('[data-toggle="tooltip"]').tooltip();
});