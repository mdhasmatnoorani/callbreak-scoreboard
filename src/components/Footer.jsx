export default function Footer() {
  return (
    <footer className="bg-dark text-light py-3 mt-auto">
      <div className="container text-center">
        <small>
          © {new Date().getFullYear()} ScoreMyGame.com. All rights reserved.
        </small>
      </div>
    </footer>
  );
}
