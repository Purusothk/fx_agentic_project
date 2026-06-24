
@RestController
@RequestMapping("/fx")
public class FxController {

    @PostMapping("/trade")
    public String createTrade() {
        return "FX Trade Created";
    }
}
