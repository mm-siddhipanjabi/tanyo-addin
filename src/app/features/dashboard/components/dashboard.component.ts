import { ChangeDetectionStrategy, Component, EventEmitter, Input, Output } from '@angular/core';
import { StoredSession } from '../../login/models/login.model';

@Component({
  selector: 'app-dashboard',
  standalone: true,
  templateUrl: './dashboard.component.html',
  styleUrl: './dashboard.component.css',
  changeDetection: ChangeDetectionStrategy.OnPush,
})
export class DashboardComponent {
  @Input({ required: true }) session!: StoredSession;
  @Output() createInquiry = new EventEmitter<void>();
  @Output() logout = new EventEmitter<void>();

  onCreateInquiry(): void {
    this.createInquiry.emit();
  }

  onLogout(): void {
    this.logout.emit();
  }
}
