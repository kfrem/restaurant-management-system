<?php
header('Content-Type: application/json; charset=utf-8');
header('Access-Control-Allow-Origin: *');
header('Access-Control-Allow-Methods: GET, POST, OPTIONS');
header('Access-Control-Allow-Headers: Content-Type');
if ($_SERVER['REQUEST_METHOD'] === 'OPTIONS') { exit(0); }

$DATA           = __DIR__ . '/data/';
if (!is_dir($DATA)) mkdir($DATA, 0755, true);
$ORDERS_FILE    = $DATA . 'orders.json';
$SETTINGS_FILE  = $DATA . 'settings.json';
$MENU_FILE      = $DATA . 'menu.json';

$DEFAULT_SETTINGS = [
    'name'              => 'Restaurant Pro',
    'tagline'           => 'Great food, great service',
    'address'           => '123 High Street, London',
    'phone'             => '+44 20 1234 5678',
    'email'             => 'info@restaurant.com',
    'currency'          => '£',
    'taxRate'           => 10,
    'tables'            => 5,
    'pin'               => '1234',
    'openingHours'      => 'Mon-Fri: 11am-10pm | Sat-Sun: 10am-11pm',
    'heroEmoji'         => '🍽️',
    'collectionEnabled' => true,
    'deliveryEnabled'   => true,
    'dineInEnabled'     => true,
    'deliveryZones'     => [
        ['name'=>'Local (0-2 miles)',   'minOrder'=>15,  'charge'=>0],
        ['name'=>'Zone 2 (2-5 miles)',  'minOrder'=>20,  'charge'=>2.50],
        ['name'=>'Zone 3 (5-10 miles)', 'minOrder'=>25,  'charge'=>4.00],
    ],
];

$DEFAULT_MENU = [
    ['id'=>1, 'name'=>'Classic Burger',      'price'=>10.99,'category'=>'Mains',    'emoji'=>'🍔','desc'=>'Beef patty, lettuce, tomato, pickles'],
    ['id'=>2, 'name'=>'Margherita Pizza',    'price'=>12.50,'category'=>'Mains',    'emoji'=>'🍕','desc'=>'Tomato, mozzarella, fresh basil'],
    ['id'=>3, 'name'=>'Grilled Salmon',      'price'=>16.99,'category'=>'Mains',    'emoji'=>'🐟','desc'=>'Seasonal veg & lemon butter'],
    ['id'=>4, 'name'=>'Chicken Curry',       'price'=>13.99,'category'=>'Mains',    'emoji'=>'🍛','desc'=>'Rich curry sauce with basmati rice'],
    ['id'=>5, 'name'=>'Caesar Salad',        'price'=>9.50, 'category'=>'Starters', 'emoji'=>'🥗','desc'=>'Romaine, croutons, anchovy dressing'],
    ['id'=>6, 'name'=>'Soup of the Day',     'price'=>6.50, 'category'=>'Starters', 'emoji'=>'🍲','desc'=>'Ask your server for today\'s selection'],
    ['id'=>7, 'name'=>'Garlic Bread',        'price'=>4.50, 'category'=>'Starters', 'emoji'=>'🥖','desc'=>'Toasted ciabatta with garlic butter'],
    ['id'=>8, 'name'=>'Chocolate Lava Cake', 'price'=>7.50, 'category'=>'Desserts', 'emoji'=>'🍫','desc'=>'Warm cake with vanilla ice cream'],
    ['id'=>9, 'name'=>'Cheesecake',          'price'=>6.99, 'category'=>'Desserts', 'emoji'=>'🍰','desc'=>'NY style with berry coulis'],
    ['id'=>10,'name'=>'Soft Drink',          'price'=>3.00, 'category'=>'Drinks',   'emoji'=>'🥤','desc'=>'Cola, lemonade, orange'],
    ['id'=>11,'name'=>'Coffee',              'price'=>3.50, 'category'=>'Drinks',   'emoji'=>'☕','desc'=>'Espresso, latte, cappuccino'],
    ['id'=>12,'name'=>'Sparkling Water',     'price'=>2.50, 'category'=>'Drinks',   'emoji'=>'💧','desc'=>'500ml bottle'],
    ['id'=>13,'name'=>'Chips / Fries',       'price'=>4.00, 'category'=>'Sides',    'emoji'=>'🍟','desc'=>'Crispy golden fries'],
    ['id'=>14,'name'=>'Side Salad',          'price'=>4.00, 'category'=>'Sides',    'emoji'=>'🥬','desc'=>'Mixed leaves with house dressing'],
];

function read_json($file, $default) {
    if (!file_exists($file)) return $default;
    $d = json_decode(file_get_contents($file), true);
    return ($d !== null) ? $d : $default;
}
function write_json($file, $data) {
    file_put_contents($file, json_encode($data, JSON_PRETTY_PRINT|JSON_UNESCAPED_UNICODE), LOCK_EX);
}
function ok($data=[])  { echo json_encode(array_merge(['success'=>true], $data)); exit; }
function err($msg)     { http_response_code(400); echo json_encode(['success'=>false,'error'=>$msg]); exit; }
function get_input()   { return json_decode(file_get_contents('php://input'), true) ?: []; }

$action = $_GET['action'] ?? '';
switch ($action) {

    case 'get_orders':
        $orders = read_json($ORDERS_FILE, []);
        usort($orders, fn($a,$b)=>strcmp($b['timestamp']??'',$a['timestamp']??''));
        ok(['orders'=>$orders]);

    case 'save_order':
        $order = get_input();
        if (empty($order['id'])) err('Missing order ID');
        $orders = read_json($ORDERS_FILE, []);
        foreach ($orders as $o) { if ($o['id']===$order['id']) err('Duplicate order ID'); }
        $order['server_timestamp'] = date('Y-m-d H:i:s');
        $orders[] = $order;
        write_json($ORDERS_FILE, $orders);
        ok(['id'=>$order['id']]);

    case 'update_order':
        $input = get_input();
        if (empty($input['id'])) err('Missing order ID');
        $orders = read_json($ORDERS_FILE, []);
        $found = false;
        foreach ($orders as &$order) {
            if ($order['id']===$input['id']) {
                foreach ($input as $k=>$v) $order[$k]=$v;
                $order['updated_at']=date('Y-m-d H:i:s');
                $found=true; break;
            }
        }
        if (!$found) err('Order not found');
        write_json($ORDERS_FILE, $orders);
        ok();

    case 'delete_order':
        $input = get_input();
        if (empty($input['id'])) err('Missing order ID');
        $orders = read_json($ORDERS_FILE, []);
        $orders = array_values(array_filter($orders, fn($o)=>$o['id']!==$input['id']));
        write_json($ORDERS_FILE, $orders);
        ok();

    case 'get_settings':
        ok(['settings'=>read_json($SETTINGS_FILE, $DEFAULT_SETTINGS)]);

    case 'save_settings':
        $input = get_input();
        if (empty($input)) err('No settings provided');
        $current = read_json($SETTINGS_FILE, $DEFAULT_SETTINGS);
        $merged  = array_merge($current, $input);
        write_json($SETTINGS_FILE, $merged);
        ok();

    case 'verify_pin':
        $input    = get_input();
        $settings = read_json($SETTINGS_FILE, $DEFAULT_SETTINGS);
        ok(['valid'=>(($input['pin']??'')===($settings['pin']??'1234'))]);

    case 'get_menu':
        ok(['menu'=>read_json($MENU_FILE, $DEFAULT_MENU)]);

    case 'save_menu':
        $input = get_input();
        if (empty($input)) err('No menu data');
        write_json($MENU_FILE, $input);
        ok();

    case 'get_stats':
        $orders   = read_json($ORDERS_FILE, []);
        $settings = read_json($SETTINGS_FILE, $DEFAULT_SETTINGS);
        $today    = date('Y-m-d');
        $tod      = array_filter($orders, fn($o)=>($o['date']??'')===$today);
        $tod_rev  = array_sum(array_column(array_values($tod),'total'));
        $pending  = count(array_filter($orders, fn($o)=>($o['status']??'')==='Pending'));
        $weekly   = [];
        for ($i=6;$i>=0;$i--) {
            $d=$date=date('Y-m-d',strtotime("-$i days"));
            $dy=array_filter($orders,fn($o)=>($o['date']??'')===$d);
            $weekly[$date]=array_sum(array_column(array_values($dy),'total'));
        }
        $statuses=['Pending','Confirmed','Preparing','Ready','Delivered','Cancelled'];
        $sc=[];
        foreach($statuses as $s) $sc[$s]=count(array_filter($orders,fn($o)=>($o['status']??'')===$s));
        $im=[];
        foreach($orders as $o) foreach($o['itemsDetail']??[] as $it){
            $n=$it['name']??'';
            if(!isset($im[$n])) $im[$n]=['count'=>0,'revenue'=>0];
            $im[$n]['count']  +=$it['qty']??0;
            $im[$n]['revenue']+=$it['total']??0;
        }
        arsort($im);
        ok([
            'today_orders' =>count($tod),
            'today_revenue'=>round($tod_rev,2),
            'pending'      =>$pending,
            'total_orders' =>count($orders),
            'all_revenue'  =>round(array_sum(array_column($orders,'total')),2),
            'weekly'       =>$weekly,
            'status_counts'=>$sc,
            'top_items'    =>array_slice($im,0,8,true),
            'currency'     =>$settings['currency']??'£',
        ]);

    case 'export_csv':
        $orders = read_json($ORDERS_FILE, []);
        header('Content-Type: text/csv; charset=utf-8');
        header('Content-Disposition: attachment; filename="orders_'.date('Y-m-d').'.csv"');
        $out = fopen('php://output','w');
        fputcsv($out,['Order ID','Date','Customer','Order Type','Table','Phone','Address','Items','Subtotal','Tax','Delivery Charge','Grand Total','Status','Payment','Notes','Timestamp']);
        foreach($orders as $o) fputcsv($out,[
            $o['id']??'',$o['date']??'',$o['customer']??'',$o['orderType']??'',
            $o['table']??'',$o['phone']??'',$o['deliveryAddress']??'',$o['items']??'',
            $o['subtotal']??0,$o['tax']??0,$o['deliveryCharge']??0,$o['total']??0,
            $o['status']??'',$o['payment']??'',$o['notes']??'',$o['timestamp']??''
        ]);
        fclose($out); exit;

    case 'ping':
        ok(['message'=>'API running','time'=>date('Y-m-d H:i:s')]);

    default:
        err('Unknown action: '.htmlspecialchars($action));
}
?>
