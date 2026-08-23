import { Component, inject, signal } from '@angular/core';
import { FormsModule } from '@angular/forms';
import { Juego, Juegos } from '../servicio/juegos';
@Component({
  selector: 'app-galeria',
  imports: [FormsModule],
  templateUrl: './galeria.html',
  styleUrl: './galeria.css',
})
export class Galeria {
  private readonly juegosService = inject(Juegos);
  readonly games = signal<Juego[]>([]);
  readonly loading = signal(true);
  readonly error = signal(false);
  query = '';
  constructor() {
    this.loadGames();
  }
  search(): void {
    this.loadGames(this.query.trim());
  }
  retry(): void {
    this.loadGames(this.query.trim());
  }
  private loadGames(query = ''): void {
    this.loading.set(true);
    this.error.set(false);
    this.juegosService.obtenerJuegos(query).subscribe({
      next: (items) => {
        this.games.set(items);
        this.loading.set(false);
      },
      error: () => {
        this.error.set(true);
        this.loading.set(false);
      },
    });
  }
}
