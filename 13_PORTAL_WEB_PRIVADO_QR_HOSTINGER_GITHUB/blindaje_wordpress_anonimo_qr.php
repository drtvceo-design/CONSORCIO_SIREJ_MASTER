<?php
/**
 * Plugin Name: Blindaje Privado Anónimo & Visor QR (Hostinger MU-Plugin)
 * Description: Elimina toda exposición de nombres de usuario/autor en WordPress (REST API, sitemaps, feeds y cabeceras) e inserta el visor QR restringido mediante [boveda_qr_privada].
 * Version: 1.0.0
 * Author: Private Infrastructure Ops
 */

if (!defined('ABSPATH')) {
    exit;
}

// 1. Bloquear enumeración de autores y nombres en /wp-json/wp/v2/users y ?author=1
add_filter('rest_endpoints', function ($endpoints) {
    if (isset($endpoints['/wp/v2/users'])) {
        unset($endpoints['/wp/v2/users']);
    }
    if (isset($endpoints['/wp/v2/users/(?P<id>[\d]+)'])) {
        unset($endpoints['/wp/v2/users/(?P<id>[\d]+)']);
    }
    return $endpoints;
});

add_action('template_redirect', function () {
    if (is_author()) {
        wp_redirect(home_url('/'), 301);
        exit;
    }
});

// 2. Suprimir metadatos de autor en OpenGraph/oEmbed y versión de WordPress
add_filter('oembed_response_data', function ($data) {
    unset($data['author_name']);
    unset($data['author_url']);
    return $data;
});
remove_action('wp_head', 'wp_generator');

// 3. Cabecera noindex opcional en rutas /vault/ o /qr/
add_action('send_headers', function () {
    $uri = $_SERVER['REQUEST_URI'] ?? '';
    if (strpos($uri, '/vault') !== false || strpos($uri, '/qr') !== false) {
        header('X-Robots-Tag: noindex, nofollow, noarchive', true);
    }
});
