import { Injectable, signal } from '@angular/core';

@Injectable({ providedIn: 'root' })
export class Auth {
  private readonly storageKey = 'lumen_session';
  readonly isAuthenticated = signal(this.hasSession());

  entrar(usuario: string, contrasena: string): boolean {
    const valid = usuario === 'admin' && contrasena === 'arcade84';
    if (valid && typeof localStorage !== 'undefined') {
      localStorage.setItem(this.storageKey, usuario);
      this.isAuthenticated.set(true);
    }
    return valid;
  }

  salir(): void {
    if (typeof localStorage !== 'undefined') localStorage.removeItem(this.storageKey);
    this.isAuthenticated.set(false);
  }

  estaLogueado(): boolean {
    return this.hasSession();
  }

  private hasSession(): boolean {
    return typeof localStorage !== 'undefined' && localStorage.getItem(this.storageKey) !== null;
  }
}
