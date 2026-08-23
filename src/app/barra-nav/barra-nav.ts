import { Component, inject } from '@angular/core';
import { Router, RouterLink, RouterLinkActive } from '@angular/router';
import { Auth } from '../service/auth';

@Component({
  selector: 'app-barra-nav',
  imports: [RouterLink, RouterLinkActive],
  templateUrl: './barra-nav.html',
  styleUrl: './barra-nav.css',
})
export class BarraNav {
  readonly auth = inject(Auth);
  private readonly router = inject(Router);
  cerrarSesion(): void {
    this.auth.salir();
    this.router.navigate(['/home']);
  }
}
