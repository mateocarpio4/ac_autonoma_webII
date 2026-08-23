import { Routes } from '@angular/router';
import { authGuard } from './guard/auth-guard';
export const routes: Routes = [
  {
    path: 'home',
    title: 'Inicio | Arcade84',
    loadComponent: () => import('./home/home').then((m) => m.Home),
  },
  {
    path: 'nosotros',
    title: 'Nosotros | Arcade84',
    loadComponent: () => import('./nosotros/nosotros').then((m) => m.Nosotros),
  },
  {
    path: 'contacto',
    title: 'Contacto | Arcade84',
    loadComponent: () => import('./contacto/contacto').then((m) => m.Contacto),
  },
  {
    path: 'login',
    title: 'Iniciar sesión | Arcade84',
    loadComponent: () => import('./login/login').then((m) => m.Login),
  },
  {
    path: 'galeria',
    title: 'Juegos clásicos | Arcade84',
    canActivate: [authGuard],
    loadComponent: () => import('./galeria/galeria').then((m) => m.Galeria),
  },
  { path: '', pathMatch: 'full', redirectTo: 'home' },
  { path: '**', redirectTo: 'home' },
];
