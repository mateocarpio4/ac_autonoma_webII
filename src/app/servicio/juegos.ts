import { HttpClient, HttpParams } from '@angular/common/http';
import { inject, Injectable } from '@angular/core';
import { map, Observable } from 'rxjs';

export interface Juego {
  id: string;
  title: string;
  price: string;
  score: number;
  year: string;
  imageUrl: string;
}
interface RespuestaJuego {
  dealID: string;
  title: string;
  salePrice: string;
  metacriticScore: string;
  releaseDate: number;
  thumb: string;
}

@Injectable({ providedIn: 'root' })
export class Juegos {
  private readonly http = inject(HttpClient);
  private readonly endpoint = 'https://www.cheapshark.com/api/1.0/deals';

  obtenerJuegos(busqueda = ''): Observable<Juego[]> {
    let params = new HttpParams()
      .set('pageSize', '60')
      .set('sortBy', busqueda ? 'Title' : 'Release')
      .set('desc', busqueda ? '0' : '1');
    if (busqueda) params = params.set('title', busqueda);
    return this.http.get<RespuestaJuego[]>(this.endpoint, { params }).pipe(
      map((respuesta) => {
        const unicos = [
          ...new Map(
            respuesta
              .filter((item) => Boolean(item.thumb))
              .map((item) => [item.title.toLowerCase(), item]),
          ).values(),
        ];
        return unicos.slice(0, 12).map((item) => ({
          id: item.dealID,
          title: item.title,
          price: `$${item.salePrice}`,
          score: Number(item.metacriticScore) || 0,
          year: item.releaseDate
            ? new Date(item.releaseDate * 1000).getFullYear().toString()
            : 'CLÁSICO',
          imageUrl: item.thumb,
        }));
      }),
    );
  }
}
