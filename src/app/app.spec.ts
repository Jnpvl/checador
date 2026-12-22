import { TestBed } from '@angular/core/testing';
import { App } from './app';

describe('App', () => {
  beforeEach(async () => {
    await TestBed.configureTestingModule({
      imports: [App],
    }).compileComponents();
  });

  it('should create the app', () => {
    const fixture = TestBed.createComponent(App);
    expect(fixture.componentInstance).toBeTruthy();
  });

  it('should render brand title', () => {
    const fixture = TestBed.createComponent(App);
    fixture.detectChanges();
    const compiled = fixture.nativeElement as HTMLElement;
    expect(compiled.textContent).toContain('Checador → ERP');
    expect(compiled.textContent).toContain('Guaymas Protein Company');
  });

  it('should show GPC mark in header', () => {
    const fixture = TestBed.createComponent(App);
    fixture.detectChanges();
    const logo = (fixture.nativeElement as HTMLElement).querySelector(
      'header img',
    ) as HTMLImageElement | null;
    expect(logo).toBeTruthy();
    expect(logo?.getAttribute('src')).toContain('gpc-mark.png');
  });

  it('should hide High Link and Checador viejo tabs and open Tarjeta', () => {
    const fixture = TestBed.createComponent(App);
    fixture.detectChanges();
    const compiled = fixture.nativeElement as HTMLElement;
    const tabs = [...compiled.querySelectorAll('[role="tab"]')].map((tab) =>
      (tab.textContent ?? '').trim(),
    );
    expect(tabs).toEqual(['Tarjeta de registro de tiempo total', 'Claves de incidencias']);
    expect(compiled.querySelector('app-tarjeta')?.hasAttribute('hidden')).toBeFalse();
    expect(compiled.querySelector('app-high-link')?.hasAttribute('hidden')).toBeTrue();
    expect(compiled.querySelector('app-checador-viejo')?.hasAttribute('hidden')).toBeTrue();
    expect(compiled.textContent).toContain('cargar la tarjeta');
  });
});
