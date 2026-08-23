import { Component, inject, signal } from '@angular/core';
import { FormBuilder, ReactiveFormsModule, Validators } from '@angular/forms';
import { ActivatedRoute, Router } from '@angular/router';
import { Auth } from '../service/auth';
@Component({
  selector: 'app-login',
  imports: [ReactiveFormsModule],
  templateUrl: './login.html',
  styleUrl: './login.css',
})
export class Login {
  private readonly fb = inject(FormBuilder);
  private readonly auth = inject(Auth);
  private readonly router = inject(Router);
  private readonly route = inject(ActivatedRoute);
  readonly invalidCredentials = signal(false);
  readonly form = this.fb.nonNullable.group({
    user: ['', Validators.required],
    password: ['', Validators.required],
  });
  submit(): void {
    this.form.markAllAsTouched();
    if (this.form.invalid) return;
    const { user, password } = this.form.getRawValue();
    if (this.auth.entrar(user, password))
      this.router.navigateByUrl(this.route.snapshot.queryParamMap.get('returnUrl') || '/galeria');
    else this.invalidCredentials.set(true);
  }
}
