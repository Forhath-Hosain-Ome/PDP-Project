# Product Description Page (PDP) Project

A responsive product description page built with Django and Bootstrap, containerized with Docker.

## Features

- Responsive design using Bootstrap 5
- Product image carousel
- Product details with key features
- Accordion for description and specifications
- Django admin panel for content management
- PostgreSQL database
- Docker containerization
- Nginx reverse proxy

## Prerequisites

- Docker
- Docker Compose

## Setup Instructions

### 1. Clone and Navigate

```bash
cd pdp_project
```

### 2. Build and Run with Docker

```bash
docker-compose up --build
```

### 3. Create Superuser

In a new terminal:

```bash
docker-compose exec web python manage.py createsuperuser
```

### 4. Access the Application

- **Frontend**: http://localhost
- **Admin Panel**: http://localhost/admin

## Project Structure

```
pdp_project/
├── pdp_site/           # Django project settings
├── products/           # Products app
│   ├── models.py       # Database models
│   ├── views.py        # Views
│   ├── urls.py         # URL routing
│   ├── admin.py        # Admin configuration
│   ├── templates/      # HTML templates
│   └── static/         # CSS, JS, images
├── Dockerfile          # Docker configuration
├── docker-compose.yml  # Docker Compose configuration
├── nginx.conf          # Nginx configuration
├── requirements.txt    # Python dependencies
└── manage.py          # Django management script
```

## Database Schema

### Product
- name (CharField)
- tagline (CharField)
- price (DecimalField)
- description (TextField)
- created_at (DateTimeField)
- updated_at (DateTimeField)

### ProductImage
- product (ForeignKey)
- image (ImageField)
- alt_text (CharField)
- display_order (IntegerField)

### ProductFeature
- product (ForeignKey)
- feature_text (CharField)
- display_order (IntegerField)

### TechnicalSpecification
- product (ForeignKey)
- spec_name (CharField)
- spec_value (CharField)
- display_order (IntegerField)

## Docker Commands

### Start services
```bash
docker-compose up
```

### Stop services
```bash
docker-compose down
```

### Rebuild containers
```bash
docker-compose up --build
```

### View logs
```bash
docker-compose logs -f
```

### Run migrations
```bash
docker-compose exec web python manage.py migrate
```

### Create superuser
```bash
docker-compose exec web python manage.py createsuperuser
```

## Environment Variables

Copy `.env.example` to `.env` and configure:

```
SECRET_KEY=your-secret-key
DEBUG=True
ALLOWED_HOSTS=localhost,127.0.0.1
DB_NAME=pdp_db
DB_USER=pdp_user
DB_PASSWORD=pdp_password
DB_HOST=db
DB_PORT=5432
```

## Admin Panel

1. Access: http://localhost/admin
2. Login with superuser credentials
3. Add products with images, features, and specifications

## Technology Stack

- **Backend**: Django 4.2
- **Frontend**: Bootstrap 5, HTML5, CSS3
- **Database**: PostgreSQL 15
- **Web Server**: Gunicorn + Nginx
- **Containerization**: Docker & Docker Compose

## License

MIT License
